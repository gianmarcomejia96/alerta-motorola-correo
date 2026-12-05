"""MANTENIMIENTO DE CORREOS (pedido 31/10/2026): los correos que rebotan salen solos de la lista hasta que alguien traiga el
correo correcto, y siempre hay una lista unica de lo que falta.

1. Lee los rebotes de Outlook (alerta/rebotes.py) y los cruza con el ultimo calculo (promotores) y con correos.xlsx (equipos).
2. En C:/dev/fuentes/correos.xlsx deja al rebotado con correo vacio (= no enviar) y nota "REBOTE dd/mm motivo (correo viejo)".
   Si alguien ya le puso un correo corregido distinto al que reboto, no lo toca.
3. Escribe SIEMPRE el mismo archivo C:/dev/salida_alerta/Pendientes_correo.xlsx: todos los promotores con cuota y los
   responsables que hoy no reciben (sin correo en el DW, rebotado, pausado) y por que. Es la lista para el mantenimiento:
   cuando llegue el correo validado se pone en correos.xlsx (columna correo) y sale solo de la lista.

    python mantenimiento_correos.py            # registra rebotes de las ultimas 12 h y regenera la lista
    python mantenimiento_correos.py --solo-lista   # no toca correos.xlsx, solo regenera la lista
resumen_envio.py lo llama al final de cada corrida, asi que el proceso es automatico.
"""
import argparse
import re
import os
import sys
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
load_dotenv(RAIZ / ".env")
from alerta import rutas

LISTA = rutas.SALIDA / "Pendientes_correo.xlsx"
COLS = ["tipo", "id_promotor", "nombre", "correo", "pausa_hasta", "nota"]


def leer_correos():
    from alerta import correo
    if not correo.CORREOS_CORREGIDOS.exists():
        return pd.DataFrame(columns=COLS)
    d = pd.read_excel(correo.CORREOS_CORREGIDOS, dtype=str).fillna("")
    for c in COLS:
        if c not in d.columns:
            d[c] = ""
    d["id_promotor"] = d["id_promotor"].str.strip().str.split(".").str[0]
    return d[COLS]


def guardar_correos(d):
    from alerta import correo
    ruta = correo.CORREOS_CORREGIDOS
    tmp = ruta.with_suffix(".tmp.xlsx")
    d[COLS].to_excel(tmp, index=False)
    os.replace(tmp, ruta)


def registrar_rebotes(reb, r, d):
    """Marca en correos.xlsx (DataFrame d) los rebotes: promotores por correo del calculo r; responsables por correo en d."""
    cambios = []
    hoy = datetime.now().strftime("%d/%m/%Y")
    if not len(reb):
        return d, cambios
    rb = reb.drop_duplicates("correo")
    rb = rb[rb["correo"].astype(str).str.contains("@")]
    # promotores
    c = r.assign(c=r["correo"].astype(str).str.lower())
    for _, b in rb.iterrows():
        for _, f in c[c["c"] == b["correo"]].iterrows():
            idp = str(f["id_promotor"]).split(".")[0]
            fila = d[(d["tipo"].str.lower() == "promotor") & (d["id_promotor"] == idp)]
            nota = f"REBOTE {hoy} {b['motivo']} ({b['correo']})"
            if len(fila):
                i = fila.index[0]
                if d.at[i, "correo"].strip().lower() not in ("", b["correo"]):
                    continue  # ya tiene un correo corregido distinto: no se toca
                m_ok = re.search(r"CORREGIDO (\d{2}/\d{2}/\d{4} \d{2}:\d{2})", str(d.at[i, "nota"]))
                if m_ok and pd.to_datetime(b["hora"]) <= datetime.strptime(m_ok.group(1), "%d/%m/%Y %H:%M"):
                    continue  # 23/11/2026: soporte rehabilito el MISMO correo; el rebote es anterior a la correccion
                if "REBOTE" in d.at[i, "nota"]:
                    base, _, resto = d.at[i, "nota"].partition(" | ")  # 23/11: lo que va despues de " | " (p. ej. "pendiente alta") se conserva
                    if base != nota:  # 18/11/2026: se refresca la fecha; REBOTADO = reboto en los ultimos DIAS_REBOTE dias
                        d.at[i, "nota"] = nota + (" | " + resto if resto else "")
                        cambios.append(("promotor", f["nombre"], b["correo"], b["motivo"] + " (sigue rebotando)"))
                    continue
                d.at[i, "correo"], d.at[i, "nota"] = "", nota
            else:
                d = pd.concat([d, pd.DataFrame([{"tipo": "promotor", "id_promotor": idp, "nombre": f["nombre"], "correo": "",
                                                 "pausa_hasta": "", "nota": nota}])], ignore_index=True)
            cambios.append(("promotor", f["nombre"], b["correo"], b["motivo"]))
    # responsables (supervisores / coordinadores) que estan en correos.xlsx con ese correo
    for _, b in rb.iterrows():
        m = d[(d["tipo"].str.lower() == "responsable") & (d["correo"].str.lower() == b["correo"])]
        for i in m.index:
            d.at[i, "correo"], d.at[i, "nota"] = "", f"REBOTE {hoy} {b['motivo']} ({b['correo']})"
            cambios.append(("responsable", d.at[i, "nombre"], b["correo"], b["motivo"]))
    return d, cambios


DIAS_REBOTE = 7


def rebote_viejo(nota, hoy):
    """18/11/2026 (caso Fabian Rosales): un REBOTE de hace mas de DIAS_REBOTE dias ya no cuenta. La nube sigue enviando al correo del
    DW y cada rebote nuevo refresca la fecha, asi que si en una semana no volvio a rebotar es que el correo ya funciona."""
    import re
    m = re.search(r"REBOTE (\d{2}/\d{2}/\d{4})", str(nota))
    return bool(m) and pd.Timestamp(datetime.strptime(m.group(1), "%d/%m/%Y")) < hoy - pd.Timedelta(days=DIAS_REBOTE)


LISTA_MES = rutas.FUENTES / "promotores_mes.xlsx"  # lista oficial de promotores del mes (id_promotor, dni, nombre, nota)
COLUMNAS = ["tipo", "id_promotor", "dni", "nombre", "pdv", "supervisor", "correo_dw", "estado", "motivo", "que_hacer", "quien", "nota"]
CASOS = {  # estado -> (que hacer, quien)
    "REBOTADO": ("Crear o activar su correo corporativo (hoy rebota)", "Soporte"),
    "SIN CORREO": ("Pasar su correo corporativo", "Avisar a RRHH"),
    "TIENDA SIN CUOTA": ("Cargar la cuota de su tienda o confirmar en que tienda trabaja", "Peter"),
    "NO MARCA EN MOTOTALK": ("Que marque sus ventas en Mototalk (si es nuevo: capacitarlo)", "Su supervisor (avisarle)"),
    "NO ESTA EN LA LISTA": ("Confirmar si es promotor; si lo es, agregarlo a la lista del mes", "Geraldine"),
    "CORREO REPETIDO": ("Corregir el correo (lo comparte con otro promotor)", "Avisar a RRHH"),
}


def pendientes_lista(r, d, lista, baja):
    """18/11/2026 (usuario): la lista de pendientes es TODO lo que hay que sanear para que la alerta llegue a los promotores
    de la lista oficial del mes: solo la diferencia (los que no reciben), un caso en simple por persona, que hacer y quien.
    Los RESELLER (nota) y los de baja.xlsx no reciben a proposito: no son pendientes."""
    from alerta import correo
    from alerta.fuente_maqueta import _clave
    hoy = pd.Timestamp.now().normalize()
    corr = d[d["tipo"].str.lower() == "promotor"].drop_duplicates("id_promotor").set_index("id_promotor")
    r = r.assign(_id=r["id_promotor"].astype(str).str.split(".").str[0])
    sin_marca = [i for i in lista["id_promotor"] if i and i not in set(r["_id"])]
    dw = correo.correos_dw(pd.Series([int(i) for i in sin_marca])) if sin_marca else {}
    from alerta import bases_rrhh
    tal = bases_rrhh.talent()  # 23/11/2026: base viva de Talent (Geraldine): nombre y correo por DNI si Mototalk no los tiene
    filas = []

    def fila(idp, dni, nombre, pdv, sup, mail, estado, motivo, nota=""):
        que, quien = CASOS[estado]
        filas.append(dict(tipo="promotor", id_promotor=idp, dni=dni, nombre=nombre, pdv=pdv, supervisor=sup, correo_dw=mail or "",
                          estado=estado, motivo=motivo, que_hacer=que, quien=quien, nota=nota))

    for _, p in lista.iterrows():
        idp, nota = p["id_promotor"], p["nota"]
        # 26/11/2026 (usuario): "los que por A o B aun no les llega, para mi son pendientes": los RESELLER activos tambien (deben marcar)
        if _clave(p["nombre"]) in baja or (idp and idp in baja):
            continue
        f = r[r["_id"] == idp] if idp else r.iloc[0:0]
        pdv = ", ".join(sorted(set(f["pdv"].dropna().astype(str)))) if len(f) else ""
        sup = str(f["supervisor"].iloc[0]) if len(f) and "supervisor" in f and pd.notna(f["supervisor"].iloc[0]) else ""
        mail = (f["correo"].iloc[0] if len(f) else dw.get(int(idp)) if idp else None)
        mail = None if mail is None or pd.isna(mail) else str(mail)
        c = corr.loc[idp] if idp in corr.index else None
        if c is not None and str(c["correo"]).strip() not in ("", "nan"):
            mail = str(c["correo"]).strip()
        t = tal.get(bases_rrhh._dni(p["dni"]), {})
        mail = mail or t.get("correo") or None
        base = (idp, p["dni"], p["nombre"] or t.get("nombre") or f"DNI {p['dni']}", pdv, sup or t.get("supervisor", ""), mail)
        if c is not None and not str(c["correo"]).strip() and "REBOTE" in str(c["nota"]) and not rebote_viejo(c["nota"], hoy):
            fila(*base, "REBOTADO", f"Su correo rebota: {c['nota']}", nota)
        elif not mail:
            fila(*base, "SIN CORREO", "No tiene correo en Mototalk ni en nuestra base", nota)
        elif len(f) and f.get("correo_repetido", pd.Series([False])).any():
            fila(*base, "CORREO REPETIDO", f"{mail} lo tiene tambien otro promotor", nota)
        if not len(f):
            fila(*base, "NO MARCA EN MOTOTALK", "No tiene ventas marcadas en Mototalk este mes", nota)
        elif pd.to_numeric(f["cuota_pdv"], errors="coerce").fillna(0).sum() <= 0:
            fila(*base, "TIENDA SIN CUOTA", f"Su tienda ({pdv}) no tiene cuota este mes", nota)
    en_lista = set(lista["id_promotor"]) | {_clave(n) for n in lista["nombre"]}
    fuera = r[~r["cobertura"].astype(str).str.startswith("FUERA DE ALCANCE")].drop_duplicates("_id")
    for _, f in fuera.iterrows():
        if f["_id"] in en_lista or _clave(f["nombre"]) in en_lista or f["_id"] in baja or _clave(f["nombre"]) in baja:
            continue
        fila(f["_id"], "", f["nombre"], f["pdv"], f.get("supervisor", ""), f["correo"] if pd.notna(f["correo"]) else "",
             "NO ESTA EN LA LISTA", "Marca en Mototalk pero no esta en la lista de promotores del mes")
    # 26/11/2026 (usuario): promotores ACTIVOS en HC TOTAL (CARGO MARCO = PROMOTORES) que no estan en la lista ni en el calculo
    # (ingresos nuevos que aun no marcan): a ellos tampoco les llega -> pendiente
    import difflib
    ya = en_lista | set(r["_id"]) | {_clave(n) for n in r["nombre"]} | baja
    nombres_calc = sorted({_clave(n) for n in r["nombre"]} | {_clave(n) for n in lista["nombre"] if n})
    for t_ in tal.values():
        k = _clave(t_["nombre"])
        if t_["estado"].upper().startswith("ACTIVO") and t_.get("cargo_marco", "").upper() == "PROMOTORES" and k not in ya                 and not difflib.get_close_matches(k, nombres_calc, n=1, cutoff=0.9):  # tolera errores de tipeo (Briggite/Brigitte)
            ing = str(t_.get("inicio", ""))[:10]
            fila("", "", t_["nombre"], "", t_.get("supervisor", ""), t_.get("correo", ""), "NO MARCA EN MOTOTALK",
                 "No tiene ventas marcadas en Mototalk este mes", f"Ingreso {ing} segun HC TOTAL; no esta en la lista del mes")
            ya.add(k)
    # 25/11/2026 (usuario): "la idea de HC TOTAL es que no mandes alertas de cosas que tenemos pendientes": lo que la base de Talent ya
    # resuelve no es pendiente: CESADO (ya no trabaja) y "no esta en la lista" pero ACTIVO en Talent (es promotor vigente)
    por_nombre = {" ".join(bases_rrhh._norm(t["nombre"]).split()): t for t in tal.values()}

    def talent_de(f):
        return tal.get(bases_rrhh._dni(f["dni"])) or por_nombre.get(" ".join(bases_rrhh._norm(f["nombre"]).split()), {})
    otros = bases_rrhh.no_promotores()  # 26/11: ACTIVO con CARGO MARCO = OTROS no es promotor (Moto Xpert, Xperts...)
    filas = [f for f in filas if not (talent_de(f).get("estado", "").upper() == "CESADO" or _clave(f["nombre"]) in otros
                                      or (f["estado"] == "NO ESTA EN LA LISTA" and talent_de(f).get("estado", "").upper().startswith("ACTIVO")))]
    # Una fila por persona (usuario 18/11/2026: que no se traslapen los casos): si tiene 2 casos van juntos en la misma fila
    if not filas:
        return filas
    t = pd.DataFrame(filas)
    une = lambda s: " + ".join(dict.fromkeys(x for x in s if x))
    t = t.groupby(["tipo", "id_promotor", "dni", "nombre"], sort=False, as_index=False).agg(
        {"pdv": "first", "supervisor": "first", "correo_dw": "first", "estado": une, "motivo": une, "que_hacer": une, "quien": une, "nota": "first"})
    return t.to_dict("records")


def lista_pendientes(r, d):
    """Promotores (con o sin cuota) que hoy no reciben + responsables sin correo, con el motivo."""
    from alerta import correo
    hoy = pd.Timestamp.now().normalize()
    filas = []
    if LISTA_MES.exists():
        from alerta.fuente_maqueta import _clave
        lista = pd.read_excel(LISTA_MES, dtype=str).fillna("")
        b = pd.read_excel(rutas.BAJA, dtype=str) if Path(rutas.BAJA).exists() else pd.DataFrame()
        baja = {_clave(v) for c in ("nombre", "id_promotor") if c in b for v in b[c].dropna()}
        filas = pendientes_lista(r, d, lista, baja)
        r = r.iloc[0:0]  # los promotores ya salieron de la lista oficial
        d = d[d["tipo"].str.lower() != "responsable"]  # solo los promotores de la lista (usuario 18/11: supervisores no entran)
    corr = d[d["tipo"].str.lower() == "promotor"].set_index("id_promotor")
    # 18/11/2026: tambien los que hoy no tienen cuota (tienda sin cuota): igual necesitan correo; la lista cruza tal cual con la
    # de promotores del mes. Solo quedan fuera los RESELLER (fuera de alcance).
    con_cuota = r[~r["cobertura"].astype(str).str.startswith("FUERA DE ALCANCE")] if "cobertura" in r.columns else r
    if Path(rutas.BAJA).exists():  # los de baja.xlsx (cesados, no promotores) no reciben a proposito: no son pendientes
        from alerta.fuente_maqueta import _clave
        b = pd.read_excel(rutas.BAJA, dtype=str)
        claves = {_clave(v) for c in ("nombre", "id_promotor") if c in b for v in b[c].dropna()}
        con_cuota = con_cuota[~con_cuota["nombre"].map(_clave).isin(claves) & ~con_cuota["id_promotor"].astype(str).str.split(".").str[0].map(_clave).isin(claves)]
    for _, f in con_cuota.iterrows():
        idp = str(f["id_promotor"]).split(".")[0]
        fila = corr.loc[idp] if idp in corr.index else None
        if fila is not None and isinstance(fila, pd.DataFrame):
            fila = fila.iloc[0]
        estado, motivo = "", ""
        if fila is not None:
            pausa = pd.to_datetime(fila["pausa_hasta"], errors="coerce")
            if pd.notna(pausa) and pausa > hoy:
                estado, motivo = "PAUSADO", f"hasta {pausa:%d/%m/%Y} · {fila['nota']}"
            elif not fila["correo"].strip() and not rebote_viejo(fila["nota"], hoy):
                estado, motivo = "REBOTADO" if "REBOTE" in fila["nota"] else "SIN CORREO", fila["nota"]
        if not estado and (f["correo"] is None or pd.isna(f["correo"])):
            estado, motivo = "SIN CORREO EN EL DW", ""
        if not estado and f.get("correo_repetido", False):
            estado, motivo = "CORREO REPETIDO", str(f["correo"])
        if estado:
            filas.append({"tipo": "promotor", "id_promotor": idp, "nombre": f["nombre"], "pdv": f["pdv"], "supervisor": f.get("supervisor", ""),
                          "correo_dw": "" if f["correo"] is None or pd.isna(f["correo"]) else f["correo"], "estado": estado, "motivo": motivo})
    for _, f in d[(d["tipo"].str.lower() == "responsable") & (d["correo"].str.strip() == "")].iterrows():
        pausa = pd.to_datetime(f["pausa_hasta"], errors="coerce")
        estado = "PAUSADO" if pd.notna(pausa) and pausa > hoy else ("REBOTADO" if "REBOTE" in f["nota"] else "SIN CORREO")
        filas.append({"tipo": "responsable", "id_promotor": "", "nombre": f["nombre"], "pdv": "", "supervisor": "", "correo_dw": "",
                      "estado": estado, "motivo": f["nota"] + (f" (hasta {pausa:%d/%m/%Y})" if estado == "PAUSADO" else "")})
    p = pd.DataFrame(filas, columns=COLUMNAS).fillna("")
    return p.sort_values(["tipo", "estado", "nombre"]).reset_index(drop=True)


def escribir_lista(p):
    cab = [("Actualizado", datetime.now().strftime("%d/%m/%Y %H:%M")),
           ("Que es", "Solo la diferencia: promotores de la lista del mes a los que hoy NO les llega la alerta, un caso por fila, que hacer y quien"),
           ("Personas", p.loc[p["tipo"] == "promotor", "nombre"].nunique()), ("Casos", len(p)),
           ("Como sale de la lista", "Solo: cuando se corrige (correo en C:/dev/fuentes/correos.xlsx, cuota, marca en Mototalk) desaparece en la siguiente corrida")]
    cab += [(e, int((p["estado"] == e).sum())) for e in sorted(p["estado"].unique())]
    cab = pd.DataFrame(cab, columns=["Campo", "Valor"])
    tmp = LISTA.with_suffix(".tmp.xlsx")
    with pd.ExcelWriter(tmp, engine="openpyxl") as w:
        p.to_excel(w, sheet_name="PENDIENTES", index=False)
        cab.to_excel(w, sheet_name="RESUMEN", index=False)
        for name, ws in w.sheets.items():
            ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col[:300]) + 2, 70)
    try:
        os.replace(tmp, LISTA)
        return LISTA
    except PermissionError:
        alt = LISTA.with_name(f"Pendientes_correo_{datetime.now():%H%M%S}.xlsx")
        os.replace(tmp, alt)
        return alt


def procesar(r, reb=None, solo_lista=False, horas=12):
    """Para resumen_envio.py: registra rebotes, guarda correos.xlsx, regenera la lista. Devuelve (lista, cambios, ruta)."""
    from alerta import rebotes
    d = leer_correos()
    cambios = []
    if not solo_lista:
        if reb is None:
            reb = rebotes.leer(desde=datetime.now() - timedelta(hours=horas))
        d, cambios = registrar_rebotes(reb, r, d)
        if cambios:
            guardar_correos(d)
    p = lista_pendientes(r, d)
    ruta = escribir_lista(p)
    return p, cambios, ruta


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--salida", default=str(rutas.SALIDA))
    ap.add_argument("--calculo")
    ap.add_argument("--solo-lista", action="store_true")
    ap.add_argument("--horas", type=int, default=12, help="rebotes de las ultimas N horas")
    a = ap.parse_args()
    from alerta import correo
    ruta = Path(a.calculo) if a.calculo else sorted(Path(a.salida).glob("Alerta_calculo_*.xlsx"), key=os.path.getmtime)[-1]
    calc = pd.read_excel(ruta, sheet_name="CALCULOS")
    r = correo.agregar_correos(calc)
    p, cambios, out = procesar(r, solo_lista=a.solo_lista, horas=a.horas)
    for t, n, c, m in cambios:
        print(f"  SACADO de la lista: {t} {n} | {c} | {m}")
    print(f"Rebotes registrados: {len(cambios)} | Pendientes de mantenimiento: {len(p)} -> {out}")
    print(p.groupby(["tipo", "estado"]).size().to_string())


if __name__ == "__main__":
    main()
