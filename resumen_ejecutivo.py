"""RESUMEN EJECUTIVO (pedido 30/10/2026): un solo correo con el total de avance de cuota (alineado con lo que reciben
promotores, supervisores y coordinadores) y la comision acumulada del mes al corte. Destinatarios en .env:
CORREO_EJECUTIVO_PARA y CORREO_EJECUTIVO_CC (separados por ;). No esta en el .bat diario: se manda a pedido.

    python resumen_ejecutivo.py --a-correo yo@x.com      # prueba, solo a esa direccion
    python resumen_ejecutivo.py --enviar                  # real, a CORREO_EJECUTIVO_PARA con CC
"""
import argparse
import os
import sys
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
load_dotenv(RAIZ / ".env")
from alerta import rutas  # noqa: E402


def miles(x):
    return f"{int(round(float(x))):,}"


def pct(a, b):
    return f"{100 * a / b:.0f}%" if b else "-"


def armar(calc):
    """(fc, asunto, texto, html) a partir de la hoja CALCULOS. Totales sobre promotores con cuota, igual que los resumenes de equipo."""
    from alerta import correo, resumen_equipo
    fc = pd.Timestamp(calc["fecha_corte"].iloc[0])
    c = calc[pd.to_numeric(calc["cuota_pdv"], errors="coerce").fillna(0) > 0].copy()
    for k in ("cuota_ultra", "vendido_ultra"):
        if k not in c.columns:
            c[k] = 0
    q, v = c["cuota_pdv"].sum(), c["vendidos_pdv"].sum()
    qp, vp = c["cuota_premium"].sum(), c["vendido_premium"].sum()
    qu, vu = c["cuota_ultra"].sum(), c["vendido_ultra"].sum()
    com = calc["comision_acum"].sum()
    filas = [("Total equipos", f"{miles(v)} de {miles(q)}", pct(v, q)),
             ("Premium", f"{miles(vp)} de {miles(qp)}", pct(vp, qp)),
             ("Ultra Premium", f"{miles(vu)} de {miles(qu)}", pct(vu, qu))]
    linea_com = f"Comisión acumulada de octubre al {fc:%d/%m}: S/ {miles(com)}"
    texto = "\n".join([f"Avance Motorola al {fc:%d/%m}"] + [f"{a}: {b} ({p})" for a, b, p in filas] + [linea_com, f"{len(c)} promotores con cuota.", "", resumen_equipo.FIRMA])
    td = "style='padding:8px 14px;font-family:Calibri,Arial,sans-serif;font-size:17pt;color:#222'"
    cuerpo = (f"<p style='font-family:Calibri,Arial,sans-serif;font-size:20pt;color:#222;margin:0 0 12px 0'><b>Avance Motorola al {fc:%d/%m}</b></p>"
              f"<table border='0' cellpadding='0' cellspacing='0' style='border-collapse:collapse'>"
              + "".join(f"<tr><td {td}><b>{a}</b></td><td {td} align='right'><b>{b}</b></td><td {td} align='right'><b>{p}</b></td></tr>" for a, b, p in filas)
              + "</table>"
              f"<p style='font-family:Calibri,Arial,sans-serif;font-size:15pt;color:#222;margin:14px 0 6px 0'><b>{linea_com}</b></p>"
              f"<p style='font-family:Calibri,Arial,sans-serif;font-size:12pt;color:#546E7A;margin:0 0 16px 0'>{len(c)} promotores con cuota · mismas cifras que los avances enviados a promotores, supervisores y coordinadores.</p>")
    html = cuerpo + correo.cuerpo_html(resumen_equipo.FIRMA)
    return fc, f"Avance Motorola al {fc:%d/%m} – {pct(v, q)} de cuota", texto, html


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--salida", default=str(rutas.SALIDA))
    ap.add_argument("--calculo")
    ap.add_argument("--a-correo", default="", help="PRUEBA: solo a esta direccion, sin CC")
    ap.add_argument("--enviar", action="store_true", help="real: CORREO_EJECUTIVO_PARA con CC CORREO_EJECUTIVO_CC")
    a = ap.parse_args()
    from alerta import correo
    ruta = Path(a.calculo) if a.calculo else sorted(Path(a.salida).glob("Alerta_calculo_*.xlsx"), key=os.path.getmtime)[-1]
    calc = pd.read_excel(ruta, sheet_name="CALCULOS")
    fc, asunto, texto, html = armar(calc)
    print(texto)
    (Path(a.salida) / f"Resumen_ejecutivo_{fc:%Y-%m-%d}.html").write_text(html, encoding="utf-8")
    (Path(a.salida) / f"Resumen_ejecutivo_{fc:%Y-%m-%d}.txt").write_text(texto, encoding="utf-8")
    if a.a_correo:
        est, _, det = correo.enviar(a.a_correo, "[PRUEBA] " + asunto, html)
        print(f"Prueba a {a.a_correo}: {est} {det}")
    elif a.enviar:
        para, cc = os.getenv("CORREO_EJECUTIVO_PARA", "").strip(), os.getenv("CORREO_EJECUTIVO_CC", "").strip()
        if not para:
            sys.exit("Falta CORREO_EJECUTIVO_PARA en .env")
        est, _, det = correo.enviar(para, asunto, html, cc=cc)
        print(f"Enviado a {para} (cc {cc}): {est} {det}")
        pd.DataFrame([{"hora": pd.Timestamp.now().strftime("%Y-%m-%d %H:%M"), "para": para, "cc": cc, "estado": est, "detalle": det}]).to_csv(
            rutas.LOGS / f"envios_ejecutivo_{fc:%Y-%m-%d}.csv", mode="a", index=False, header=True, encoding="utf-8")


if __name__ == "__main__":
    main()
