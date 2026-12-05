"""Resumen por equipo a supervisores y coordinadores por correo (alerta/resumen_equipo.py), con copia a CORREO_CC_RESUMEN.

    python enviar_resumen_equipo.py                       -> solo escribe los textos en salida/Resumen_equipos_<fecha>.txt y el Excel (no envia)
    python enviar_resumen_equipo.py --a-correo yo@x.com   -> PRUEBA: manda los resumenes a esa direccion (sin CC), --max N / --quien X para limitar
    python enviar_resumen_equipo.py --enviar              -> envio real a cada responsable con CC; no repite a quien ya recibio esa fecha
                                                             (registro en ALERTA_DATA/logs/envios_resumen_<fecha>.csv)
Lee el ultimo Alerta_calculo_<fecha>.xlsx de --salida (el mismo que audita el usuario), o --calculo.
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


def escribir_excel(xl, fc, ruta, tabla, det, resumen_equipo):
    """Resumen_equipos_<fecha>.xlsx para cruzar con Peter: PARAMETROS, RESUMEN por responsable, DETALLE por promotor."""
    res = tabla.drop(columns=["cuerpo", "html"]).copy()
    agg = det.groupby(["rol", "responsable"]).agg(cuota=("cuota", "sum"), vendidos=("vendidos", "sum")).reset_index()
    res = res.merge(agg, on=["rol", "responsable"], how="left")
    res["pct_cuota"] = (100 * res["vendidos"] / res["cuota"].where(res["cuota"] > 0, 1)).round(1)
    res = res[["rol", "responsable", "correo", "cc", "promotores", "cuota", "vendidos", "pct_cuota", "bajo_ritmo", "cumplieron", "asunto"]]
    with pd.ExcelWriter(xl, engine="openpyxl") as w:
        pd.DataFrame([("Corte", f"{fc:%d/%m/%Y}"), ("Calculo", ruta.name), ("Generado", datetime.now().strftime("%d/%m/%Y %H:%M")),
                      ("Regla de ritmo", f"EN RITMO si vendidos + (vendidos / dias transcurridos) x dias restantes >= {resumen_equipo.RITMO_MIN:.0%} de la cuota (minimo que paga comision); BAJO si no llega; YA CUMPLIO si vendidos >= cuota"),
                      ("Por dia", "equipos que debe vender cada dia para lograr la meta (ratio_proy_gen del calculo)"),
                      ("Ultra Premium", "modelos con SEGMENTO_NIVEL = ULTRA PREMIUM en la hoja SEGMENTOS (Razr 70, Razr 70 Ultra, Signature)")],
                     columns=["Campo", "Valor"]).to_excel(w, sheet_name="PARAMETROS", index=False)
        res.to_excel(w, sheet_name="RESUMEN", index=False)
        det.to_excel(w, sheet_name="DETALLE", index=False)
        for name, ws in w.sheets.items():
            ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col[:300]) + 2, 60)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--salida", default=str(rutas.SALIDA))
    ap.add_argument("--calculo", help="Alerta_calculo_*.xlsx (por defecto el mas reciente de --salida)")
    ap.add_argument("--a-correo", default="", help="PRUEBA: todos los resumenes a esta direccion, sin CC")
    ap.add_argument("--max", type=int, default=0, help="tope de correos en esta corrida (0 = todos)")
    ap.add_argument("--rol", choices=["supervisor", "coordinador", "ambos"], default="ambos")
    ap.add_argument("--enviar", action="store_true", help="envio real a los responsables (con CC)")
    ap.add_argument("--quien", default="", help="solo responsables cuyo nombre contenga este texto (pruebas)")
    a = ap.parse_args()
    from alerta import correo, resumen_equipo

    ruta = Path(a.calculo) if a.calculo else sorted(Path(a.salida).glob("Alerta_calculo_*.xlsx"))[-1]
    calc = pd.read_excel(ruta, sheet_name="CALCULOS")
    fc = pd.Timestamp(calc["fecha_corte"].iloc[0])
    tabla = resumen_equipo.armar(calc, fc)
    det = resumen_equipo.detalle(calc)
    if a.rol != "ambos":
        tabla = tabla[tabla["rol"] == a.rol]
        det = det[det["rol"] == a.rol]
    if a.quien:
        tabla = tabla[tabla["responsable"].str.contains(a.quien, case=False, regex=False)]
        det = det[det["responsable"].str.contains(a.quien, case=False, regex=False)]
    txt = Path(a.salida) / f"Resumen_equipos_{fc:%Y-%m-%d}.txt"
    with open(txt, "w", encoding="utf-8") as f:
        for _, r in tabla.iterrows():
            f.write(f"=== {r['rol'].upper()}: {r['responsable']} -> {r['correo'] or 'SIN CORREO'} | cc: {r['cc'] or '-'}\n")
            f.write(f"Asunto: {r['asunto']}\n\n{r['cuerpo']}\n\n")
    print(f"Calculo: {ruta.name} | corte {fc:%d/%m/%Y} | resumenes: {len(tabla)} "
          f"({(tabla['rol'] == 'supervisor').sum()} supervisores, {(tabla['rol'] == 'coordinador').sum()} coordinadores) "
          f"| sin correo: {int(tabla['correo'].isna().sum())} | CC: {resumen_equipo.copia() or '-'}")
    print(f"Textos: {txt}")
    xl = Path(a.salida) / f"Resumen_equipos_{fc:%Y-%m-%d}.xlsx"
    try:
        escribir_excel(xl, fc, ruta, tabla, det, resumen_equipo)
        print(f"Excel: {xl}")
    except PermissionError:
        print(f"Excel NO regenerado (esta abierto en Excel): {xl}")
    if not a.a_correo and not a.enviar:
        return
    if a.a_correo and "@" not in a.a_correo:
        sys.exit("--a-correo necesita una direccion valida")
    registro = DATA / "logs" / f"envios_resumen_{fc:%Y-%m-%d}.csv"
    hechos = set()
    if a.enviar and registro.exists():
        reg = pd.read_csv(registro)  # solo cuenta como hecho el que salio OK; los ERROR se reintentan en la siguiente corrida
        hechos = set(reg[reg["estado"].astype(str) == "OK"]["responsable"].astype(str))
        print(f"Reanudando: {len(hechos)} ya recibieron el resumen del {fc:%d/%m}; se omiten")
    problemas = correo.verificar()
    if problemas:
        sys.exit("Outlook no esta listo: " + "; ".join(problemas))
    n, filas = 0, []
    for _, r in tabla.iterrows():
        if a.max and n >= a.max:
            break
        if a.enviar and r["responsable"] in hechos:
            continue
        destino, cc = (a.a_correo, "") if a.a_correo else (r["correo"], r["cc"])
        if not destino or pd.isna(destino):  # sin correo o pausado (correos.xlsx): no es un error de envio
            print(f"  SIN CORREO  {r['rol']} {r['responsable']}")
            continue
        asunto = r["asunto"] if not a.a_correo else f"[PRUEBA {r['rol']} {r['responsable']}] {r['asunto']}"
        est, _, det_env = correo.enviar(destino, asunto, r["html"], cc=cc)
        print(f"  {est}  {r['rol']} {r['responsable']} -> {destino}" + (f" cc {cc}" if cc else "") + (f" | {det_env}" if det_env else ""))
        filas.append({"hora": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "rol": r["rol"], "responsable": r["responsable"],
                      "correo": destino, "cc": cc, "estado": est, "detalle": det_env, "asunto": asunto})
        n += 1
        correo.pausa()
    if a.enviar and filas:
        registro.parent.mkdir(parents=True, exist_ok=True)
        pd.DataFrame(filas).to_csv(registro, mode="a", index=False, header=not registro.exists(), encoding="utf-8")
        print(f"Registro: {registro}")
    print(f"Enviados: {sum(f['estado'] == 'OK' for f in filas)} de {len(filas)}")


if __name__ == "__main__":
    main()
