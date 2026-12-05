"""correo_mototalk_vs_operador.py (31/10/2026). Correo simple a Peter y Claudio: diferencia Mototalk vs operador (solo tiendas con promotor), semanas y personas que mas
cambian. Adjunta el Excel con formulas. --a <correo> = prueba solo a esa direccion."""
import sys, os, html
from datetime import datetime
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
from alerta import correo, rutas  # noqa: E402  (rutas carga el .env)

XL = (Path(sys.argv[sys.argv.index("--archivo") + 1]) if "--archivo" in sys.argv
      else sorted(rutas.SALIDA.glob("Mototalk_vs_operador_????-??-??.xlsx"), key=os.path.getmtime)[-1])  # el ultimo reporte
CORTE = pd.Timestamp(XL.stem.replace("Mototalk_vs_operador_", ""))
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
MES = MESES[CORTE.month - 1]
PARA = "petercue@heymarco.com; claudioct@heymarco.com"
CC = os.getenv("CORREO_PRUEBA", "")
prueba = sys.argv[sys.argv.index("--a") + 1] if "--a" in sys.argv else ""
interno = "--interno" in sys.argv  # 31/10/2026: la limpieza va al usuario; el decide como pasarla a Peter

d = pd.read_excel(XL, sheet_name="DATOS")
c = d[(d["con_promotor"] == "SI") & (d["comparable"] == "SI")].copy()
op, mt = c[c["fuente"] == "OPERADOR"], c[c["fuente"] == "MOTOTALK"]

# 1) por operador
t1 = pd.DataFrame({"Tiendas": op.groupby("operador")["tienda"].nunique(), "Operador (A)": op.groupby("operador")["unidades"].sum(),
                   "Mototalk (B)": mt.groupby("operador")["unidades"].sum()}).fillna(0)
t1.loc["TOTAL"] = t1.sum()
t1["Diferencia B-A"] = t1["Mototalk (B)"] - t1["Operador (A)"]
t1["Dif %"] = (t1["Diferencia B-A"] / t1["Operador (A)"] * 100).round(1)
t1 = t1.reset_index().rename(columns={"operador": "Operador"})

# 2) por semana (el operador reporta por semana, con fecha del domingo)
c["fecha"] = pd.to_datetime(c["fecha"])
c["semana"] = c["fecha"].dt.to_period("W-SUN").apply(lambda p: f"{p.start_time:%d/%m} a {p.end_time:%d/%m}")
op, mt = c[c["fuente"] == "OPERADOR"], c[c["fuente"] == "MOTOTALK"]
t2 = pd.DataFrame({"Operador (A)": op.groupby("semana")["unidades"].sum(), "Mototalk (B)": mt.groupby("semana")["unidades"].sum()}).fillna(0)
t2["Diferencia B-A"] = t2["Mototalk (B)"] - t2["Operador (A)"]
t2["Dif %"] = (t2["Diferencia B-A"] / t2["Operador (A)"].replace(0, float("nan")) * 100).round(1)
t2 = t2.reset_index().rename(columns={"semana": "Semana"})
t2 = t2.iloc[t2["Semana"].str[:5].map(lambda s: int(s[3:5]) * 100 + int(s[:2])).argsort()]

# 3) personas: promotor x tienda vs total de la tienda del operador
opt = op.groupby(["operador", "tienda"])["unidades"].sum()
pp = mt.groupby(["promotor", "operador", "tienda"])["unidades"].sum().reset_index()
pp["Operador tienda (A)"] = [opt.get((o, t), 0) for o, t in zip(pp["operador"], pp["tienda"])]
comp = mt.groupby(["operador", "tienda"])["promotor"].nunique()
pp["comparte"] = [comp.get((o, t), 1) > 1 for o, t in zip(pp["operador"], pp["tienda"])]
pp["Diferencia B-A"] = pp["unidades"] - pp["Operador tienda (A)"]
# personas: solo tiendas con UN promotor (en las compartidas la comparacion justa es por tienda, cuadro 4)
p1 = pp[~pp["comparte"]].sort_values("Diferencia B-A", key=abs, ascending=False).head(12)
t3 = pd.DataFrame({"Promotor": p1["promotor"].str.title(), "Operador": p1["operador"], "Tienda": p1["tienda"],
                   "Operador tienda (A)": p1["Operador tienda (A)"].astype(int), "Mototalk del promotor (B)": p1["unidades"].astype(int),
                   "Diferencia B-A": p1["Diferencia B-A"].astype(int)})
st = mt.groupby(["operador", "tienda"]).agg(mototalk=("unidades", "sum"), promotores=("promotor", lambda s_: ", ".join(sorted({x.title() for x in s_})))).reset_index()
st["Operador (A)"] = [opt.get((o, t), 0) for o, t in zip(st["operador"], st["tienda"])]
st = st[[comp.get((o, t), 1) > 1 for o, t in zip(st["operador"], st["tienda"])]]
st["Diferencia B-A"] = st["mototalk"] - st["Operador (A)"]
st = st.sort_values("Diferencia B-A", key=abs, ascending=False).head(8)
t4 = pd.DataFrame({"Operador": st["operador"], "Tienda": st["tienda"], "Promotores": st["promotores"],
                   "Operador (A)": st["Operador (A)"].astype(int), "Mototalk todos (B)": st["mototalk"].astype(int), "Diferencia B-A": st["Diferencia B-A"].astype(int)})

def tabla(df):
    th = "".join(f"<th style='padding:4px 8px;border:1px solid #ccc;background:#ECEFF1;text-align:left'>{html.escape(str(c))}</th>" for c in df.columns)
    filas = []
    for _, r in df.iterrows():
        tds = []
        for col, v in r.items():
            txt = f"{v:,.0f}" if isinstance(v, (int, float)) and "%" not in col and pd.notna(v) else (f"{v:.1f}%" if "%" in col and pd.notna(v) else html.escape(str(v)))
            al = "right" if isinstance(v, (int, float)) else "left"
            tds.append(f"<td style='padding:4px 8px;border:1px solid #ccc;text-align:{al}'>{txt}</td>")
        filas.append("<tr>" + "".join(tds) + "</tr>")
    return f"<table style='border-collapse:collapse;font-family:Calibri,Arial;font-size:11pt;margin:6px 0 14px 0'><tr>{th}</tr>{''.join(filas)}</table>"

# preguntas segun lo que diga la data de este corte (31/10/2026: antes estaban escritas a mano para el corte del 30/10)
_ops = t1[t1["Operador"] != "TOTAL"]
_abajo, _arriba = _ops[_ops["Dif %"] < 0], _ops[_ops["Dif %"] > 0]
_nombres = lambda d: ", ".join(d["Operador"].astype(str).str.title())
_rango = lambda d: f"{d['Dif %'].min():+.0f}% a {d['Dif %'].max():+.0f}%" if len(d) > 1 else f"{d['Dif %'].iloc[0]:+.0f}%"
pregunta_abajo = (f"<li>{_nombres(_abajo)}: Mototalk esta por debajo del operador ({_rango(_abajo)}). ¿Los promotores no reportan toda la venta "
                  f"en Mototalk porque saben que el operador ya la recopila?</li>") if len(_abajo) else ""
pregunta_arriba = (f"<li>{_nombres(_arriba)}: es al reves, Mototalk esta por encima ({_rango(_arriba)}). ¿El retail reporta incompleto o "
                   f"con rezago, o los promotores registran en Mototalk venta de otra tienda?</li>") if len(_arriba) else ""
est = "font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#222"
cuerpo = (f"<html><body style='{est}'>"
          f"<p><b>ALERTA para el lunes: la venta reportada en Mototalk no cuadra con la que reporta el operador.</b></p>"
          f"<p>{MES.capitalize()}, corte {CORTE:%d/%m}. Solo tiendas con promotor, y por tienda solo hasta la ultima fecha que reporto cada operador "
          f"(misma regla del calculo de comisiones). A = operador, B = Mototalk.</p>"
          f"<p><b>1. Por operador</b></p>{tabla(t1)}"
          f"<p><b>2. Semanas con mas diferencia</b> (el operador reporta por semana)</p>{tabla(t2)}"
          f"<p><b>3. Personas con mas diferencia</b> (tiendas con un solo promotor: su Mototalk vs lo que reporta el operador de su tienda)</p>{tabla(t3)}"
          f"<p><b>4. Tiendas compartidas con mas diferencia</b> (2 o mas promotores: se compara la tienda completa)</p>{tabla(t4)}"
          f"<p><b>Preguntas simples para el lunes</b> (la referencia es la venta del operador, que es la data mas confiable):</p>"
          f"<ul>{pregunta_abajo}{pregunta_arriba}"
          f"<li>Las personas del cuadro 3: ¿la diferencia es de registro o de venta real?</li></ul>"
          f"<p>El Excel adjunto tiene el detalle por operador, tienda y persona con formulas sobre la hoja DATOS.</p>"
          f"<p>Saludos,<br>Gianmarco · Equipo Marco</p></body></html>")

(rutas.SALIDA / f"Correo_mototalk_vs_operador_{CORTE:%Y-%m-%d}.html").write_text(cuerpo, encoding="utf-8")
print(t1.to_string(index=False)); print(); print(t2.to_string(index=False)); print(); print(t3.to_string(index=False)); print(); print(t4.to_string(index=False))
if "--solo-html" in sys.argv:
    sys.exit(0)

para_ = CC if interno else (prueba or PARA)
if interno and os.getenv("CORREO_UNIDADES_CC", "").strip():  # 31/10/2026: diferencia en unidades al usuario con copia a Jean y Geraldine
    cc_ = os.getenv("CORREO_UNIDADES_CC").strip()
elif not prueba and not interno and CC:
    cc_ = CC
else:
    cc_ = ""
asunto_ = ("[PRUEBA] " if prueba else ("[INTERNO] " if interno else "")) + f"ALERTA lunes: diferencia de unidades Mototalk vs operador – {MES} al {CORTE:%d/%m}"
est_, _, det_ = correo.enviar(para_, asunto_, cuerpo, cc=cc_, adjunto=XL)  # Outlook en la laptop, Graph en la nube (CORREO_MOTOR)
if est_ != "OK":
    sys.exit(f"ERROR al enviar: {det_}")
log = rutas.LOGS / f"envios_varios_{datetime.now():%Y-%m-%d}.csv"
log.parent.mkdir(parents=True, exist_ok=True)
pd.DataFrame([{"hora": datetime.now().strftime("%Y-%m-%d %H:%M"), "para": para_, "cc": cc_, "asunto": asunto_, "adjunto": XL.name, "estado": "OK"}]).to_csv(
    log, mode="a", index=False, header=not log.exists(), encoding="utf-8")
print(f"\nENVIADO a {para_} cc {cc_} | log {log}")
