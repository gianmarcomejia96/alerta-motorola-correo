"""RESUMEN POR COORDINADOR para Claudio con copia a Evelyn (pedido 31/10/2026): cuota y vendido, Premium y
Ultra Premium por cada coordinador y cada supervisor, con el corte del dia. Sin ticket promedio (no tenemos precios).
Se manda a pedido (el lunes con el corte nuevo), no esta en el .bat diario.

    python resumen_coordinador_supervisor.py --a-correo yo@x.com     # prueba, solo a esa direccion
    python resumen_coordinador_supervisor.py --enviar                 # real: CORREO_RESUMEN_CS_PARA con CC CORREO_RESUMEN_CS_CC
"""
import argparse
import html
import os
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
load_dotenv(RAIZ / ".env")
from alerta import rutas  # noqa: E402
PARA = os.getenv("CORREO_RESUMEN_CS_PARA", "").strip() or "claudioct@heymarco.com"  # 02/11: en la nube un secreto inexistente llega vacio
CC = os.getenv("CORREO_RESUMEN_CS_CC", "").strip() or "EBARZOLA@motorola.com; petercue@heymarco.com; geraldinem@heymarco.com"  # Peter en copia: el aviso del ticket promedio lo menciona; 03/12/2026 (usuario): + Geraldine


def consolidar(det, rol):
    d = det[det["rol"] == rol]
    g = d.groupby("responsable").agg(Promotores=("id_promotor", "nunique"), Cuota=("cuota", "sum"), Vendido=("vendidos", "sum"),
                                     **{"Cuota Premium": ("cuota_premium", "sum"), "Vendido Premium": ("vendidos_premium", "sum"),
                                        "Cuota Ultra Premium": ("cuota_ultra", "sum"), "Vendido Ultra Premium": ("vendidos_ultra", "sum")}).reset_index()
    g = g.sort_values("Vendido", ascending=False)
    tot = g.drop(columns="responsable").sum(numeric_only=True)
    tot["responsable"] = "TOTAL"
    g = pd.concat([g, pd.DataFrame([tot])], ignore_index=True)
    for a, b, n in (("Vendido", "Cuota", "Avance"), ("Vendido Premium", "Cuota Premium", "Avance Premium"), ("Vendido Ultra Premium", "Cuota Ultra Premium", "Avance Ultra")):
        g[n] = [f"{v / q:.0%}" if q else "-" for v, q in zip(g[a], g[b])]
    g = g.rename(columns={"responsable": rol.capitalize()})
    g[rol.capitalize()] = g[rol.capitalize()].str.title().replace("Total", "TOTAL")
    return g[[rol.capitalize(), "Promotores", "Cuota", "Vendido", "Avance", "Cuota Premium", "Vendido Premium", "Avance Premium",
              "Cuota Ultra Premium", "Vendido Ultra Premium", "Avance Ultra"]]


MESES = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre")


def tabla(g, nombre_col):
    """Alto impacto en simple: una fila por coordinador, cifras grandes, formato 'cuota / vendido' (03/12) y %, de mayor a menor avance."""
    g = g.copy()
    g["_pct"] = [v / q if q else 0 for v, q in zip(g["Vendido"], g["Cuota"])]
    tot = g[g[nombre_col] == "TOTAL"]
    g = pd.concat([g[g[nombre_col] != "TOTAL"].sort_values("_pct", ascending=False), tot])
    # nombre corto (primer nombre + primer apellido) para que la columna no desalinee la tabla; celdas sin salto de linea
    def corto(n):
        p = str(n).split()
        return n if n == "TOTAL" or len(p) < 3 else f"{p[2]} {p[0]}"
    est = "padding:6px 12px;border-bottom:1px solid #ddd;font-family:Calibri,Arial;font-size:12pt;color:#222;white-space:nowrap"
    cab = ["Coordinador", "Equipos (cuota / vendido)", "Avance", "Premium (cuota / vendido)", "Avance", "Ultra Premium (cuota / vendido)", "Avance"]
    th = "".join(f"<th style='{est};font-size:10pt;color:#546E7A;text-align:{'left' if i == 0 else 'right'};font-weight:normal'>{c}</th>" for i, c in enumerate(cab))
    filas = []
    for _, r in g.iterrows():
        b = "font-weight:bold;background:#ECEFF1;" if r[nombre_col] == "TOTAL" else ""
        celdas = [corto(r[nombre_col]), f"{r['Cuota']:,.0f} / {r['Vendido']:,.0f}", r["Avance"], f"{r['Cuota Premium']:,.0f} / {r['Vendido Premium']:,.0f}",
                  r["Avance Premium"], f"{r['Cuota Ultra Premium']:,.0f} / {r['Vendido Ultra Premium']:,.0f}", r["Avance Ultra"]]
        tds = "".join(f"<td style='{est};{b}text-align:{'left' if i == 0 else 'right'}{';font-weight:bold' if i in (2, 4, 6) else ''}'>{html.escape(str(v))}</td>"
                      for i, v in enumerate(celdas))
        filas.append(f"<tr>{tds}</tr>")
    return f"<table cellpadding='0' cellspacing='0' style='border-collapse:collapse;margin:8px 0 18px 0'><tr>{th}</tr>{''.join(filas)}</table>"


def armar(calc):
    from alerta import resumen_equipo
    fc = pd.Timestamp(calc["fecha_corte"].iloc[0])
    det = resumen_equipo.detalle(calc)
    coord, sup = consolidar(det, "coordinador"), consolidar(det, "supervisor")
    est = "font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#222"
    cuerpo = (f"<html><body style='{est}'>"
              f"<p style='font-size:18pt;margin:0 0 4px 0'><b>Resumen por Coordinador</b></p>"
              f"<p style='font-size:11pt;color:#546E7A;margin:0 0 12px 0'>Motorola · {MESES[fc.month - 1]} al {fc:%d/%m} · cuota / vendido</p>"
              f"{tabla(coord, 'Coordinador')}"
              f"<p style='font-size:9pt;color:#546E7A'>Mismas cifras que los avances enviados a promotores, supervisores y coordinadores. "
              f"Venta cerrada del operador por tienda hasta su última fecha reportada; Mototalk para lo demás.</p>"
              f"<p>Saludos,<br>Gianmarco · {resumen_equipo.FIRMA}</p></body></html>")
    texto = f"Resumen por Coordinador al {fc:%d/%m}" + chr(10) + chr(10) + coord.to_string(index=False)
    return fc, f"Resumen por Coordinador – Motorola al {fc:%d/%m}", texto, cuerpo, coord, sup


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--salida", default=str(rutas.SALIDA))
    ap.add_argument("--calculo")
    ap.add_argument("--a-correo", default="", help="PRUEBA: solo a esta direccion, sin CC")
    ap.add_argument("--enviar", action="store_true")
    a = ap.parse_args()
    from alerta import correo
    ruta = Path(a.calculo) if a.calculo else sorted(Path(a.salida).glob("Alerta_calculo_*.xlsx"), key=os.path.getmtime)[-1]
    calc = pd.read_excel(ruta, sheet_name="CALCULOS")
    fc, asunto, texto, cuerpo, coord, sup = armar(calc)
    print(texto)
    (Path(a.salida) / f"Resumen_coord_sup_{fc:%Y-%m-%d}.html").write_text(cuerpo, encoding="utf-8")
    with pd.ExcelWriter(Path(a.salida) / f"Resumen_coord_sup_{fc:%Y-%m-%d}.xlsx", engine="openpyxl") as w:
        coord.to_excel(w, sheet_name="COORDINADORES", index=False)
        sup.to_excel(w, sheet_name="SUPERVISORES", index=False)
    if a.a_correo:
        est, _, det = correo.enviar(a.a_correo, "[PRUEBA] " + asunto, cuerpo)
        print(f"Prueba a {a.a_correo}: {est} {det}")
    elif a.enviar:
        cc = "; ".join(x for x in (CC, os.getenv("CORREO_PRUEBA", "")) if x)
        est, _, det = correo.enviar(PARA, asunto, cuerpo, cc=cc)
        print(f"Enviado a {PARA} (cc {cc}): {est} {det}")
        log = rutas.LOGS / f"envios_varios_{datetime.now():%Y-%m-%d}.csv"
        log.parent.mkdir(parents=True, exist_ok=True)
        pd.DataFrame([{"hora": datetime.now().strftime("%Y-%m-%d %H:%M"), "para": PARA, "cc": cc, "asunto": asunto, "adjunto": "", "estado": est}]).to_csv(
            log, mode="a", index=False, header=not log.exists(), encoding="utf-8")


if __name__ == "__main__":
    main()
