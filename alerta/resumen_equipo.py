"""Resumen diario por EQUIPO para supervisores y coordinadores (plantilla pegada por el usuario el 29/10/2026; texto tal
cual). Con copia (CC) a la direccion CORREO_CC_RESUMEN del .env (Evelyn, Motorola), dada por el usuario el 30/10/2026.

Regla de ritmo (usuario 30/10/2026, "en simple"):
  - YA CUMPLIERON: vendidos >= cuota.
  - EN RITMO: con su promedio de venta por dia del mes, al cierre llega al menos al 70% de la cuota (el minimo que
    paga comision; RITMO_MIN = UMBRAL):  vendidos + (vendidos / dias transcurridos) x dias restantes >= 70% x cuota
  - BAJO RITMO: con ese promedio no llega al 70% (necesitan apoyo hoy).
  "faltan N por dia" = ratio_proy_gen del calculo (lo que falta de cuota entre los dias que quedan, redondeado arriba).
Equipo = promotores con cuota > 0 (fuera de alcance no entra). Un supervisor que tambien es coordinador recibe un solo
correo si su equipo como coordinador es el mismo que como supervisor.
"""
import os
import re

import pandas as pd

from alerta.fuente_maqueta import UMBRAL

RITMO_MIN = UMBRAL  # 70%: minimo que paga comision
FIRMA = "Equipo Marco"


def _ultra(t):
    """(cuota, vendidos) ultra premium del equipo; 0 si el calculo es anterior a la columna."""
    if "cuota_ultra" not in t.columns:
        return 0, 0
    return int(pd.to_numeric(t["cuota_ultra"], errors="coerce").fillna(0).sum()), int(pd.to_numeric(t["vendido_ultra"], errors="coerce").fillna(0).sum())


def _frac(v, q):
    v, q = int(v or 0), int(q or 0)
    return f"{q} / {v} ({int(round(100 * v / q))}%)" if q else f"0 / {v}"  # 03/12: cuota / vendido


def nombre_propio(s):
    return " ".join(p.capitalize() for p in str(s or "").split())


def apellido(s):
    return nombre_propio(str(s or "").split()[0] if str(s or "").split() else "")


def _linea(f, con_faltan):
    pct = int(round(100 * f["vendidos_pdv"] / f["cuota_pdv"])) if f["cuota_pdv"] else 0
    base = f"- {nombre_propio(f['nombre'])} | {f['pdv']}: {int(f['vendidos_pdv'])} de {int(f['cuota_pdv'])} ({pct}%)"
    if con_faltan:
        base += f" – faltan {int(f['ratio_proy_gen'])} por día"
    return base


def proyeccion(t):
    """Proyeccion simple al cierre del mes (usuario 30/10/2026): vendidos + promedio diario del mes x dias que faltan.
    promedio diario = vendidos / dias transcurridos (dias del mes - dias restantes)."""
    dias_mes = pd.to_numeric(t["dias_mes"], errors="coerce").fillna(30)
    dias_rest = pd.to_numeric(t["dias_restantes"], errors="coerce").fillna(0)
    transcurridos = (dias_mes - dias_rest).clip(lower=1)
    return t["vendidos_pdv"] + t["vendidos_pdv"] / transcurridos * dias_rest


def clasificar(t):
    """Serie con BAJO / RITMO / CUMPLIO por promotor del equipo.
    CUMPLIO: vendidos >= cuota. RITMO: la proyeccion al cierre (promedio diario del mes x dias que faltan) llega al
    menos al 70% de la cuota (RITMO_MIN = UMBRAL, el minimo que paga comision). BAJO: no llega -> necesita apoyo hoy."""
    out = pd.Series("BAJO", index=t.index)
    out[proyeccion(t) >= RITMO_MIN * t["cuota_pdv"]] = "RITMO"
    out[t["vendidos_pdv"] >= t["cuota_pdv"]] = "CUMPLIO"
    return out


def texto(responsable, t, fc):
    """(asunto, cuerpo) para un responsable y su equipo t (filas del calculo)."""
    t = t.copy()
    t["clase"] = clasificar(t)
    t = t.sort_values(["clase", "vendidos_pdv"])
    bajo, ritmo, cumplio = (t[t["clase"] == k] for k in ("BAJO", "RITMO", "CUMPLIO"))
    q, v = int(t["cuota_pdv"].sum()), int(t["vendidos_pdv"].sum())
    qp, vp = int(t["cuota_premium"].sum()), int(t["vendido_premium"].sum())
    pct = int(round(100 * v / q)) if q else 0
    n = len(bajo)
    asunto = f"Avance equipo {apellido(responsable)} al {fc:%d/%m} – {pct}% de cuota | {n} promotor{'es' if n != 1 else ''} bajo ritmo"
    lineas = ["BAJO RITMO (necesitan apoyo hoy)"]
    lineas += [_linea(f, True) for _, f in bajo.iterrows()] or ["- Ninguno."]
    lineas += ["", "EN RITMO"]
    lineas += [_linea(f, False) for _, f in ritmo.iterrows()] or ["- Ninguno."]
    lineas += ["", "YA CUMPLIERON"]
    lineas += [_linea(f, False) for _, f in cumplio.sort_values("vendidos_pdv", ascending=False).iterrows()] or ["- No hay promotores que hayan cumplido aún."]
    qu, vu = _ultra(t)
    lineas += ["", f"Total equipo: {v} de {q} equipos · Premium {vp} de {qp} · Ultra Premium {vu} de {qu}", FIRMA]
    return asunto, "\n".join(lineas)


def equipos(calc):
    """Lista de (rol, responsable, DataFrame del equipo). Un responsable con el mismo equipo en ambos roles sale una vez."""
    c = calc[(pd.to_numeric(calc["cuota_pdv"], errors="coerce").fillna(0) > 0)].copy()
    for col in ("supervisor", "coordinador"):
        c[col] = c[col].fillna("").astype(str).str.strip()
    vistos = {}
    out = []
    for rol in ("supervisor", "coordinador"):
        for nombre, t in c[c[col := rol] != ""].groupby(rol):
            ids = frozenset(t["id_promotor"].astype(str))
            if vistos.get(nombre) == ids:
                continue
            vistos[nombre] = ids
            out.append((rol, nombre, t))
    return out


def correos_responsables(nombres):
    """nombre (como viene en jerarquia) -> correo, desde employee.name/email del DW. Sin match -> None."""
    from alerta import fuente_dw
    with fuente_dw.conexion() as cn:
        cur = cn.cursor()
        cur.execute(f"SELECT name, email FROM {fuente_dw.ESQUEMA}.employee WHERE email IS NOT NULL AND email <> ''")
        filas = cur.fetchall()
    norm = lambda s: " ".join(str(s or "").upper().split())
    mapa = {}
    for n, e in filas:
        mapa.setdefault(norm(n), str(e).strip().lower())
    from alerta.correo import correos_corregidos
    corr = correos_corregidos("responsable")  # C:/dev/fuentes/correos.xlsx manda sobre el DW
    return {n: (corr[norm(n)] or None) if norm(n) in corr else mapa.get(norm(n)) for n in nombres}  # corregido manda; "" = pausado, no se envia


def copia():
    return os.getenv("CORREO_CC_RESUMEN", "").strip()


def armar(calc, fc):
    """Tabla con una fila por correo a enviar: rol, responsable, correo, cc, asunto, cuerpo, promotores, bajo_ritmo."""
    eq = equipos(calc)
    correos = correos_responsables(sorted({n for _, n, _ in eq}))
    filas = []
    for rol, nombre, t in eq:
        asunto, cuerpo = texto(nombre, t, fc)
        filas.append({"rol": rol, "responsable": nombre, "correo": correos.get(nombre), "asunto": asunto,
                      "cc": "" if rol == "supervisor" else copia(),  # 18/11/2026: Evelyn ya no va en copia de los resumenes de supervisores
                      "cuerpo": cuerpo, "html": cuerpo_html(t, fc, cuerpo), "promotores": len(t), "bajo_ritmo": int((clasificar(t) == "BAJO").sum()),
                      "cumplieron": int((clasificar(t) == "CUMPLIO").sum())})
    return pd.DataFrame(filas)


# ---- Tabla minimalista por persona (pedida por el usuario el 30/10/2026): va arriba del texto aprobado ----
COLOR = {"CUMPLIO": "#2E7D32", "RITMO": "#546E7A", "BAJO": "#C62828"}
FUENTE = "font-family:'Segoe UI',Arial,sans-serif;font-size:10pt;color:#222222"


def tabla_html(t, fc):
    """Lo esencial por persona ("menos es mas", usuario 30/10/2026): promotor, % de cuota (color segun ritmo),
    vendidos / cuota y equipos por dia para lograr la meta (mismo dato que ve el promotor). Tienda y premium ya van en el
    texto aprobado de abajo. Marcado para Outlook (motor de Word): anchos, align y nowrap como ATRIBUTOS, cellpadding
    en la tabla, sin CSS que Word ignora (padding en td, white-space, letter-spacing)."""
    import html as _h
    t = t.copy()
    t["clase"] = clasificar(t)
    t["pct"] = (100 * t["vendidos_pdv"] / t["cuota_pdv"].where(t["cuota_pdv"] > 0, 1)).round(0).astype(int)
    t = t.sort_values("pct", ascending=False)
    W = (260, 70, 110, 130, 130)  # promotor, % de cuota, vendidos / cuota, premium, ultra premium (usuario 30/10)
    borde = "border:1px solid #D9D9D9"  # cuadricula (usuario 30/10): nada se desalinea
    f_cel = f"font-family:'Segoe UI',Arial,sans-serif;font-size:10pt;color:#222222;{borde}"
    f_gris = f_cel.replace("#222222", "#777777")
    f_enc = f"font-family:'Segoe UI',Arial,sans-serif;font-size:8pt;color:#666666;background:#F3F3F3;{borde}"
    f_tot = f"font-family:'Segoe UI',Arial,sans-serif;font-size:10pt;color:#222222;font-weight:bold;background:#F3F3F3;{borde}"

    def td(txt, w, estilo, align="left"):
        bg = " bgcolor='#F3F3F3'" if "background:#F3F3F3" in estilo else ""
        return f"<td width='{w}' align='{align}' nowrap valign='middle'{bg} style='{estilo}'>{txt}</td>"

    filas = []
    for _, f in t.iterrows():
        color = COLOR[f["clase"]]
        filas.append("<tr>" + td(_h.escape(nombre_propio(f["nombre"])), W[0], f_cel)
                     + td(f"<b>{f['pct']}%</b>", W[1], f_cel.replace("#222222", color), "right")
                     + td(f"{int(f['cuota_pdv'])} / {int(f['vendidos_pdv'])}", W[2], f_gris, "right")
                     + td((f"{int(f['cuota_premium'])} / {int(f['vendido_premium'])} ({int(round(100 * f['vendido_premium'] / f['cuota_premium']))}%)"
                          if f["cuota_premium"] else f"0 / {int(f['vendido_premium'])}"), W[3], f_gris, "right")
                     + td(_frac(f.get("vendido_ultra", 0), f.get("cuota_ultra", 0)), W[4], f_gris, "right") + "</tr>")
    q, v = int(t["cuota_pdv"].sum()), int(t["vendidos_pdv"].sum())
    pct = int(round(100 * v / q)) if q else 0
    cab = ("<tr>" + td("PROMOTOR", W[0], f_enc) + td("AVANCE", W[1], f_enc, "right") + td("CUOTA / VENDIDO", W[2], f_enc, "right")
           + td("PREMIUM", W[3], f_enc, "right") + td("ULTRA PREMIUM", W[4], f_enc, "right") + "</tr>")
    total = ""  # el total del equipo va arriba, en la primera linea del correo (usuario 30/10)
    titulo = (f"<p style=\"font-family:'Segoe UI',Arial,sans-serif;font-size:12pt;font-weight:bold;color:#222222;margin:0 0 8px 0\">"
              f"Avance al {fc:%d/%m}</p>")
    return (titulo + f"<table width='{sum(W)}' cellpadding='5' cellspacing='0' border='1' bordercolor='#D9D9D9' style='border-collapse:collapse;border:1px solid #D9D9D9'>"
            + cab + "".join(filas) + total + "</table>")


def cuerpo_html(t, fc, texto_aprobado):
    """Correo final (usuario 30/10/2026, "menos es mas"): 1) "Total equipo: V de Q equipos (%) · Premium vp de qp",
    2) cuadro de avance por persona, 3) firma. Las listas BAJO RITMO / EN RITMO / YA CUMPLIERON se quitaron del correo
    (siguen en Resumen_equipos_<fecha>.txt y en la hoja DETALLE para auditoria)."""
    import html as _h
    from alerta import correo
    lineas = texto_aprobado.splitlines()
    total = next((l for l in lineas if l.startswith("Total equipo:")), "")
    q, v = int(t["cuota_pdv"].sum()), int(t["vendidos_pdv"].sum())
    qp, vp = int(t["cuota_premium"].sum()), int(t["vendido_premium"].sum())
    if total and q:
        total = total.replace(" equipos ·", f" equipos ({int(round(100 * v / q))}%) ·", 1)
    qu, vu = _ultra(t)
    if total and qp:
        total = total.replace(f"Premium {vp} de {qp}", f"Premium {vp} de {qp} ({int(round(100 * vp / qp))}%)", 1)
    if total and qu:
        total = total.replace(f"Ultra Premium {vu} de {qu}", f"Ultra Premium {vu} de {qu} ({int(round(100 * vu / qu))}%)", 1)
    base = correo.cuerpo_html(FIRMA)
    cab = (f"<p style=\"font-family:'Segoe UI',Arial,sans-serif;font-size:12pt;font-weight:bold;color:#222222;margin:0 0 10px 0\">"
           f"{_h.escape(total)}</p>")
    return base.replace("<body style=\"margin:0;padding:12px 0 0 0\">",
                        "<body style=\"margin:0;padding:12px 0 0 0\">" + cab + tabla_html(t, fc)
                        + "<div style='height:14px;font-size:1px'>&nbsp;</div>", 1)


def detalle(calc):
    """Tabla plana para cruzar con Peter: una fila por responsable x promotor, con la clase de ritmo y lo que ve la tabla."""
    filas = []
    for rol, nombre, t in equipos(calc):
        cl = clasificar(t)
        for i, f in t.iterrows():
            pct = round(100 * f["vendidos_pdv"] / f["cuota_pdv"], 1) if f["cuota_pdv"] else 0
            filas.append({"rol": rol, "responsable": nombre, "id_promotor": f["id_promotor"], "promotor": f["nombre"],
                          "cobertura": f["cobertura"], "tienda": f["pdv"], "cuota": int(f["cuota_pdv"]), "vendidos": int(f["vendidos_pdv"]),
                          "pct_cuota": pct, "cuota_premium": int(f["cuota_premium"]), "vendidos_premium": int(f["vendido_premium"]),
                          "cuota_ultra": int(f.get("cuota_ultra", 0)), "vendidos_ultra": int(f.get("vendido_ultra", 0)),
                          "por_dia": int(f["ratio_proy_gen"]), "dias_restantes": int(f["dias_restantes"]), "proyeccion_cierre": int(round(proyeccion(t)[i])),
                          "ritmo": {"BAJO": "BAJO RITMO", "RITMO": "EN RITMO", "CUMPLIO": "YA CUMPLIO"}[cl[i]],
                          "comision_acum": f["comision_acum"]})
    return pd.DataFrame(filas)
