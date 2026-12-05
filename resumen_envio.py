"""RESUMEN DEL ENVIO al usuario (pedido 30/10/2026: "que me llegue un resumen de cuantos se enviaron y cuantos faltaron
por temas de correo, en simple"). Se corre al final de avance_envio_correo.bat y manda un correo a CORREO_PRUEBA con:
  - promotores: enviados, con error, sin correo en el DW, correo repetido, sin cuota/excluidos (y la lista de los que no salieron)
  - equipos (supervisores/coordinadores): enviados, con error, sin correo

    python resumen_envio.py [--calculo Alerta_calculo_<fecha>.xlsx] [--a yo@x.com] [--solo-texto]
"""
import argparse
import os
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
load_dotenv(RAIZ / ".env")
from alerta import rutas

DATA = rutas.DATA


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--salida", default=str(rutas.SALIDA))
    ap.add_argument("--calculo")
    ap.add_argument("--a", default=os.getenv("CORREO_PRUEBA", ""), help="destinatario del resumen (por defecto CORREO_PRUEBA)")
    ap.add_argument("--solo-texto", action="store_true")
    a = ap.parse_args()
    from alerta import correo

    ruta = Path(a.calculo) if a.calculo else sorted(Path(a.salida).glob("Alerta_calculo_*.xlsx"), key=os.path.getmtime)[-1]
    calc = pd.read_excel(ruta, sheet_name="CALCULOS")
    fc = pd.Timestamp(calc["fecha_corte"].iloc[0])
    # universo del canal correo: mismas reglas que main.py --canal correo
    r = correo.agregar_correos(calc)
    if "motivo_exclusion" not in r.columns:
        r["motivo_exclusion"] = ""
        r.loc[pd.to_numeric(r["cuota_pdv"], errors="coerce").fillna(0) <= 0, "motivo_exclusion"] = "sin cuota"
        if "cobertura" in r.columns:
            r.loc[r["cobertura"].astype(str).str.startswith("FUERA"), "motivo_exclusion"] = "fuera de alcance"
    r["motivo_exclusion"] = r["motivo_exclusion"].fillna("").astype(str)
    completos = correo.completos(r)
    sin_correo = r["correo"].isna()
    repetido = r["correo"].notna() & r["correo_repetido"]
    excluido = (r["motivo_exclusion"] != "") & ~sin_correo
    # registro de envios reales del dia
    reg = None
    for carp in sorted((DATA / "gold" / "envios_correo").glob(f"fecha={fc:%Y-%m-%d}")) + sorted(DATA.glob(f"**/envios_correo/fecha={fc:%Y-%m-%d}")):
        f = carp / "envios.csv"
        if f.exists():
            reg = pd.read_csv(f, dtype=str)
            break
    ok_ids, err = set(), pd.DataFrame()
    if reg is not None and len(reg):
        ok_ids = set(reg[reg["estado"].isin(["OK", "DUDOSO"])]["id_promotor"].astype(str))
        err = reg[~reg["estado"].isin(["OK", "DUDOSO"])]
    ids = r["id_promotor"].astype(str)
    enviados = int((completos & ids.isin(ok_ids)).sum())
    pendientes = r[completos & ~ids.isin(ok_ids)]
    # equipos
    reg_eq = DATA / "logs" / f"envios_resumen_{fc:%Y-%m-%d}.csv"
    eq = pd.read_csv(reg_eq, dtype=str) if reg_eq.exists() else pd.DataFrame(columns=["responsable", "estado", "correo", "detalle"])
    eq = eq.drop_duplicates(["rol", "responsable"], keep="last") if "rol" in eq.columns else eq.drop_duplicates("responsable", keep="last")  # vale el ultimo intento
    eq_ok = int((eq["estado"] == "OK").sum()) if len(eq) else 0
    eq_err = eq[eq["estado"] != "OK"] if len(eq) else eq

    # rebotes (Outlook avisa minutos despues): promotores y equipos cuyo correo no existe o esta lleno
    from alerta import rebotes
    reb = rebotes.leer()
    reb_prom = rebotes.cruzar(reb[reb["asunto"].str.contains("avance acumulado", case=False, na=False)], r)
    reb_eq = reb[reb["asunto"].str.contains("Avance equipo", case=False, na=False)].drop_duplicates("correo")
    if len(reb):
        reb.to_csv(DATA / "logs" / f"rebotes_{datetime.now():%Y-%m-%d}.csv", index=False, encoding="utf-8")
    # mantenimiento (31/10/2026): el que rebota sale solo de la lista (correos.xlsx) y la lista unica de pendientes se regenera
    try:
        import mantenimiento_correos
        pend, cambios, ruta_pend = mantenimiento_correos.procesar(r, reb)
    except Exception as e:
        pend, cambios, ruta_pend = pd.DataFrame(), [], f"(no se pudo: {e})"
    nombre = lambda f_: " ".join(str(f_["nombre"]).title().split())
    lineas = [f"Marcha blanca - corte {fc:%d/%m/%Y} - {datetime.now():%d/%m %H:%M}", "",
              f"PROMOTORES ({len(r)} en el calculo)",
              f"- Enviados: {enviados}",
              f"- Rebotados (correo no existe o buzon lleno): {len(reb_prom)}",
              f"- Con error de envio: {len(err)}",
              f"- Sin correo en el DW: {int(sin_correo.sum())}",
              f"- Correo repetido con otro promotor: {int(repetido.sum())}",
              f"- Sin cuota / fuera de alcance: {int(excluido.sum())}",
              f"- Listos pero aun no enviados: {len(pendientes)}", "",
              f"EQUIPOS (supervisores y coordinadores)",
              f"- Enviados: {eq_ok}",
              f"- Rebotados: {len(reb_eq)}",
              f"- Con error o sin correo: {len(eq_err)}", ""]
    if len(reb_prom):
        lineas += ["Rebotados (promotores):"] + [f"- {nombre(f_)} | {f_['correo']} | {f_['motivo']}" for _, f_ in reb_prom.iterrows()] + [""]
    if len(reb_eq):
        lineas += ["Rebotados (equipos):"] + [f"- {e['asunto'][:50]} | {e['correo']} | {e['motivo']}" for _, e in reb_eq.iterrows()] + [""]
    if int(sin_correo.sum()):
        lineas += ["Sin correo en el DW:"] + [f"- {nombre(f_)} | {f_['pdv']}" for _, f_ in r[sin_correo].iterrows()] + [""]
    if int(repetido.sum()):
        lineas += ["Correo repetido:"] + [f"- {nombre(f_)} | {f_['correo']}" for _, f_ in r[repetido].iterrows()] + [""]
    if len(err):
        lineas += ["Con error de envio:"] + [f"- {e['id_promotor']} | {str(e.get('detalle', ''))[:80]}" for _, e in err.iterrows()] + [""]
    if len(pendientes):
        lineas += ["Listos pero aun no enviados:"] + [f"- {nombre(f_)}" for _, f_ in pendientes.iterrows()] + [""]
    if len(eq_err):
        lineas += ["Equipos con error:"] + [f"- {e['responsable']} | {str(e.get('detalle', ''))[:80]}" for _, e in eq_err.iterrows()] + [""]
    lineas += [f"CORREOS PENDIENTES DE MANTENIMIENTO: {len(pend)} (lista fija: {ruta_pend})"]
    if cambios:
        lineas += [f"- Hoy salieron de la lista por rebote: {len(cambios)}"] + [f"  . {t} {n} | {c} | {m}" for t, n, c, m in cambios]
    if len(pend):
        lineas += [f"- {k[0]} {k[1]}: {v}" for k, v in pend.groupby(["tipo", "estado"]).size().items()]
    lineas += ["", "Equipo Marco"]
    txt = "\n".join(lineas)
    print(txt)
    out = Path(a.salida) / f"Resumen_envio_{fc:%Y-%m-%d}.txt"
    out.write_text(txt, encoding="utf-8")
    if a.solo_texto or not a.a:
        return
    try:  # Control de calidad (31/10/2026): un solo Excel diario con variacion, ventas raras, correos e insights; va adjunto al usuario
        import control_calidad
        adjunto = control_calidad.generar()
    except Exception as e:
        print(f"Control de calidad: no se pudo generar ({e})"); adjunto = None
    est, _, det = correo.enviar(a.a, f"Resumen del envio - corte {fc:%d/%m} - {enviados} promotores, {eq_ok} equipos", correo.cuerpo_html(txt), adjunto=adjunto)
    print(f"\nResumen enviado a {a.a}: {est} {det}")


if __name__ == "__main__":
    main()
