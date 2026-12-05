"""CONTROL DE CALIDAD (pedido 31/10/2026): UN solo Excel diario, siempre el mismo archivo, con lo que importa:
  CONTROL   variacion total entre cortes, ventas raras (alertas), cuantos correos faltan y la celda OK.
  INSIGHTS  Premium y Ultra Premium por tienda (top 3 que mejoraron, top 3 que empeoraron, cuantas se mantienen < 3 puntos).
  CORREOS   solo los nombres que hoy no reciben (y por que).
  TIENDAS   variacion por tienda (soporte de Premium / Ultra y de las alertas).
  SOPORTE   las tablas que van en los correos (resumen ejecutivo, por coordinador, por supervisor), formuladas.
  DATOS     el dataset: una fila por promotor y corte (antes / despues). Las formulas de CONTROL y SOPORTE salen de aqui.

CELDA OK: CONTROL!B4. Si el usuario borra el OK, el envio diario NO sale (avance_envio_correo.bat llama --verificar-ok)
hasta que revise y vuelva a escribir OK. El valor se conserva al regenerar el archivo.

    python control_calidad.py                  # regenera C:/dev/salida_alerta/Control_calidad.xlsx (ultimo calculo vs anterior)
    python control_calidad.py --verificar-ok   # codigo 0 = OK, 2 = detenido (sin OK)
Se corre al final de ALERTA_NOCHE.bat (tras el calculo) y al final de avance_envio_correo.bat (tras el mantenimiento de correos).
"""
import argparse
import os
import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
from alerta import rutas

SALIDA = rutas.SALIDA
ARCHIVO = SALIDA / "Control_calidad.xlsx"
PENDIENTES = SALIDA / "Pendientes_correo.xlsx"
CELDA_OK = "B4"
UMBRAL_MANTIENE = 3.0  # puntos porcentuales

H1 = Font(bold=True, size=14)
H2 = Font(bold=True, size=11, color="FFFFFF")
NEG = Font(bold=True)
FONDO = PatternFill("solid", fgColor="37474F")
AMARILLO = PatternFill("solid", fgColor="FFF59D")
ROJO = PatternFill("solid", fgColor="FFCDD2")
VERDE = PatternFill("solid", fgColor="C8E6C9")
GRIS = PatternFill("solid", fgColor="ECEFF1")


def leer_ok():
    """Valor actual de la celda OK (se conserva al regenerar). Sin archivo = OK."""
    if not ARCHIVO.exists():
        return "OK"
    try:
        wb = load_workbook(ARCHIVO, read_only=True, data_only=True)
        v = wb["CONTROL"][CELDA_OK].value
        wb.close()
        return str(v or "").strip().upper()
    except Exception:
        return "OK"


def calculos():
    """(anterior, actual): los dos ultimos Alerta_calculo_<fecha>.xlsx por fecha de corte (sin copias con hora)."""
    c = sorted(p for p in SALIDA.glob("Alerta_calculo_????-??-??.xlsx"))
    if not c:
        sys.exit("No hay Alerta_calculo_*.xlsx")
    return (c[-2] if len(c) > 1 else None), c[-1]


def datos(ruta_antes, ruta_despues):
    import comparar_calculos as cc
    B = cc.leer(ruta_despues)
    A = cc.leer(ruta_antes) if ruta_antes else None
    if A is None:
        A = B.copy()
        for c in cc.METRICAS:
            A[c] = 0.0
    _, _, por_prom = cc.comparar(A, B)
    dias = max(int(pd.Timestamp(A["fecha_corte"].iloc[0]).day), 1) if "fecha_corte" in A.columns else 1
    pp = por_prom.set_index("id_promotor")
    B = B.copy()
    B["prom_dia"] = (pp["vendidos_pdv_antes"].reindex(B["id_promotor"]).fillna(0).values / dias).round(1)
    B["var_vendidos_pdv"] = pp["var_vendidos_pdv"].reindex(B["id_promotor"]).fillna(0).values
    B["var_comision_acum"] = pp["var_comision_acum"].reindex(B["id_promotor"]).fillna(0).values
    B["por_que"] = pp["por_que"].reindex(B["id_promotor"]).fillna("").values
    B["cobertura_antes"] = pp["cobertura_antes"].reindex(B["id_promotor"]).fillna("").values
    B["cobertura_despues"] = B["cobertura"]
    B["alerta"] = [cc.alerta(f) for _, f in B.iterrows()]
    cols = ["id_promotor", "nombre", "operador", "pdv", "cobertura", "supervisor", "coordinador", "cuota_pdv", "vendidos_pdv",
            "cuota_premium", "vendido_premium", "cuota_ultra", "vendido_ultra", "avance_pdv", "comision_acum", "variable_soles"]
    for c in cols:
        for d in (A, B):
            if c not in d.columns:
                d[c] = "" if c in ("operador", "pdv", "cobertura", "supervisor", "coordinador", "nombre") else 0.0
    a = A[cols].copy(); a.insert(0, "corte", "antes"); a["alerta"] = ""; a["var_unidades"] = 0.0; a["var_comision"] = 0.0; a["por_que"] = ""
    b = B[cols].copy(); b.insert(0, "corte", "despues"); b["alerta"] = B["alerta"]; b["var_unidades"] = B["var_vendidos_pdv"]; b["var_comision"] = B["var_comision_acum"]; b["por_que"] = B["por_que"]
    d = pd.concat([a, b], ignore_index=True)
    d["prom_dia"] = list(a["cuota_pdv"] * 0) + list(B["prom_dia"])
    fa = pd.Timestamp(A["fecha_corte"].iloc[0]) if "fecha_corte" in A.columns and ruta_antes else None
    fb = pd.Timestamp(B["fecha_corte"].iloc[0])
    return d, fa, fb


def tiendas(d):
    """Por tienda (operador + pdv principal; DUAL: una fila): vendidos, avance Premium y Ultra antes/despues y variacion en puntos."""
    def agg(corte):
        x = d[(d["corte"] == corte) & (pd.to_numeric(d["cuota_pdv"], errors="coerce").fillna(0) > 0)]
        x = x.drop_duplicates(["operador", "pdv"])  # DUAL: dos promotores con las mismas cifras de tienda
        return x.set_index(["operador", "pdv"])
    A, B = agg("antes"), agg("despues")
    idx = B.index
    t = pd.DataFrame(index=idx)
    t["promotores"] = d[d["corte"] == "despues"].groupby(["operador", "pdv"])["nombre"].apply(lambda s: ", ".join(sorted({str(n).title() for n in s}))).reindex(idx)
    t["cuota"] = B["cuota_pdv"]
    t["vendidos_antes"] = A["vendidos_pdv"].reindex(idx).fillna(0)
    t["vendidos_despues"] = B["vendidos_pdv"]
    t["var_unidades"] = t["vendidos_despues"] - t["vendidos_antes"]
    for nombre, cq, cv in (("premium", "cuota_premium", "vendido_premium"), ("ultra", "cuota_ultra", "vendido_ultra")):
        q = pd.to_numeric(B[cq], errors="coerce").fillna(0)
        t[f"cuota_{nombre}"] = q
        va = pd.to_numeric(A[cv].reindex(idx), errors="coerce").fillna(0)
        vb = pd.to_numeric(B[cv], errors="coerce").fillna(0)
        t[f"avance_{nombre}_antes"] = [100 * x / y if y else None for x, y in zip(va, q)]
        t[f"avance_{nombre}_despues"] = [100 * x / y if y else None for x, y in zip(vb, q)]
        t[f"var_{nombre}_pp"] = [(b_ - a_) if a_ is not None and b_ is not None else None for a_, b_ in zip(t[f"avance_{nombre}_antes"], t[f"avance_{nombre}_despues"])]
    t["alerta"] = B["alerta"]
    return t.reset_index()


_REGION = None


def region_por_pdv():
    """pdv -> macrorregion (LIMA, NORTE, SUR, CENTRO, ORIENTE) desde la copia cruda del DW (raw/mototalk.parquet)."""
    global _REGION
    if _REGION is None:
        try:
            raw = rutas.MOTOTALK_PARQUET
            m = pd.read_parquet(raw, columns=["Nombre del punto de venta", "Nombre de la macroregión del punto de venta"]).drop_duplicates("Nombre del punto de venta")
            _REGION = dict(zip(m["Nombre del punto de venta"], m["Nombre de la macroregión del punto de venta"].astype(str).str.upper()))
        except Exception:
            _REGION = {}
    return _REGION


def correos_pendientes():
    if not PENDIENTES.exists():
        return pd.DataFrame(columns=["nombre", "tipo", "estado"])
    p = pd.read_excel(PENDIENTES, sheet_name="PENDIENTES", dtype=str).fillna("")
    p["nombre"] = p["nombre"].str.title()
    return p[["nombre", "tipo", "estado"]]


def hoja_tabla(ws, fila, cab, filas, anchos=None):
    for j, c in enumerate(cab, 1):
        x = ws.cell(row=fila, column=j, value=c); x.font, x.fill = H2, FONDO
        x.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, f in enumerate(filas, 1):
        for j, v in enumerate(f, 1):
            ws.cell(row=fila + i, column=j, value=v)
    if anchos:
        for j, a in enumerate(anchos, 1):
            ws.column_dimensions[get_column_letter(j)].width = max(ws.column_dimensions[get_column_letter(j)].width or 0, a)
    return fila + len(filas) + 1


def generar():
    ok_previo = leer_ok()
    ra, rb = calculos()
    d, fa, fb = datos(ra, rb)
    t = tiendas(d)
    cp = correos_pendientes()
    n = len(d) + 1
    D = lambda col: f"DATOS!${col}$2:${col}${n}"
    # columnas DATOS: A corte, B id, C nombre, D operador, E pdv, F cobertura, G supervisor, H coordinador, I cuota, J vendidos,
    # K cuota_premium, L vendido_premium, M cuota_ultra, N vendido_ultra, O avance, P comision, Q variable, R alerta, S var_unidades, T var_comision, U por_que, V prom_dia
    suma = lambda col, corte, extra="": f'SUMIFS({D(col)},{D("A")},"{corte}"{extra})'

    wb = Workbook(); ws = wb.active; ws.title = "CONTROL"
    ws["A1"] = "Control de calidad – Alerta Motorola"; ws["A1"].font = H1
    ws["A2"] = "Corte anterior"; ws["B2"] = f"{fa:%d/%m/%Y}" if fa is not None else "(sin corte anterior)"; ws["C2"] = ra.name if ra else ""
    ws["A3"] = "Corte actual"; ws["B3"] = f"{fb:%d/%m/%Y}"; ws["C3"] = rb.name; ws["D3"] = f"generado {datetime.now():%d/%m/%Y %H:%M}"
    ws["A4"] = "ENVÍO DIARIO"; ws["A4"].font = NEG
    ws[CELDA_OK] = ok_previo if ok_previo == "OK" else ""; ws[CELDA_OK].fill = AMARILLO; ws[CELDA_OK].font = Font(bold=True, size=14)
    ws["C4"] = "Borra el OK de B4 para DETENER el envío diario; vuelve a escribir OK para reanudar. Se conserva al regenerar."
    if ok_previo != "OK":
        ws["A5"] = "ENVÍO DETENIDO: falta OK en B4"; ws["A5"].fill = ROJO; ws["A5"].font = NEG

    f = 7
    ws.cell(row=f, column=1, value="1. VARIACIÓN TOTAL ENTRE CORTES").font = NEG; f += 1
    ind = [("Cuota", "I"), ("Vendidos", "J"), ("Cuota Premium", "K"), ("Vendido Premium", "L"), ("Cuota Ultra Premium", "M"),
           ("Vendido Ultra Premium", "N"), ("Comisión acumulada S/", "P")]
    filas = []
    for i, (nombre, col) in enumerate(ind):
        r = f + 1 + i
        filas.append([nombre, f"={suma(col, 'antes')}", f"={suma(col, 'despues')}", f"=C{r}-B{r}", f'=IF(B{r}=0,"",D{r}/B{r})'])
    f = hoja_tabla(ws, f, ["Indicador", "Antes", "Después", "Variación", "Var %"], filas, [34, 16, 16, 16, 10])
    for r in range(f - len(filas), f):
        ws.cell(row=r, column=5).number_format = "0.0%"
        for c in (2, 3, 4):
            ws.cell(row=r, column=c).number_format = "#,##0.00" if r == f - 1 else "#,##0"
    r = f; ws.cell(row=r, column=1, value="Avance total"); ws.cell(row=r, column=2, value=f"=IF(B{f-7}=0,\"\",B{f-6}/B{f-7})"); ws.cell(row=r, column=3, value=f"=IF(C{f-7}=0,\"\",C{f-6}/C{f-7})")
    ws.cell(row=r, column=2).number_format = ws.cell(row=r, column=3).number_format = "0.0%"
    f += 2

    ws.cell(row=f, column=1, value="2. CONTROL DE CALIDAD – VENTAS RARAS").font = NEG; f += 1
    ws.cell(row=f, column=1, value="Promotores con alerta"); ws.cell(row=f, column=2, value=f'=COUNTIFS({D("A")},"despues",{D("R")},"<>")'); ws.cell(row=f, column=2).font = NEG
    ws.cell(row=f, column=3, value="Regla: más del doble de su ritmo diario, bajan unidades, cambia cobertura, comisión sin unidades"); f += 1
    al = d[(d["corte"] == "despues") & (d["alerta"] != "")].copy()
    al["abs"] = al["var_unidades"].abs(); al = al.sort_values(["abs", "var_comision"], ascending=False).head(15)
    filas = [[str(x["nombre"]).title(), x["pdv"], x["var_unidades"], round(float(x["var_comision"]), 2), x["alerta"]] for _, x in al.iterrows()]
    if not filas:
        filas = [["(sin alertas)", "", "", "", ""]]
    f = hoja_tabla(ws, f, ["Promotor", "Tienda", "Var unidades", "Var comisión S/", "Alerta"], filas, [34, 36, 16, 16, 70])
    for r in range(f - len(filas), f):
        if ws.cell(row=r, column=5).value:
            ws.cell(row=r, column=5).fill = ROJO
    f += 1

    ws.cell(row=f, column=1, value="3. CORREOS QUE AÚN FALTAN").font = NEG; f += 1
    ws.cell(row=f, column=1, value="Pendientes"); ws.cell(row=f, column=2, value="=COUNTA(CORREOS!$A$2:$A$1000)"); ws.cell(row=f, column=2).font = NEG
    ws.cell(row=f, column=3, value="la lista con nombres está en la pestaña CORREOS; se limpia poniendo el correo validado en correos.xlsx"); f += 1
    for est in ("REBOTADO", "SIN CORREO EN EL DW", "PAUSADO", "SIN CORREO"):
        ws.cell(row=f, column=1, value=est.capitalize()); ws.cell(row=f, column=2, value=f'=COUNTIF(CORREOS!$C$2:$C$1000,"{est}")'); f += 1
    f += 1

    ws.freeze_panes = "A6"
    for col, a in zip("ABCDE", [40, 36, 18, 18, 70]):
        ws.column_dimensions[col].width = a

    # INSIGHTS (reglas del usuario 31/10/2026): cuantas mejoraron sobre el total y variacion total; var por region y operador
    # (2 columnas: Premium y Ultra); top 5 que mejoraron; top 3 de las que se mantienen por relevancia de ventas; las que
    # empeoraron solo si las hay (las mas negativas), si no, la alerta no importa. Aqui iran mas cosas.
    wi = wb.create_sheet("INSIGHTS")
    wi["A1"] = f"Insights · corte {fb:%d/%m/%Y} vs {fa:%d/%m/%Y} · avance = vendido / cuota · variación en puntos" if fa is not None else "Insights"; wi["A1"].font = H1
    t["region"] = t["pdv"].map(region_por_pdv()).fillna("SIN REGIÓN")
    f = 3
    # resumen: mejoraron sobre el total y variacion total de avance (sobre promotores con cuota, corte despues vs antes)
    dq = d[pd.to_numeric(d["cuota_pdv"], errors="coerce").fillna(0) > 0]
    def avance_total(corte, cq, cv):
        x = dq[dq["corte"] == corte]
        q, v = pd.to_numeric(x[cq], errors="coerce").fillna(0).sum(), pd.to_numeric(x[cv], errors="coerce").fillna(0).sum()
        return 100 * v / q if q else 0.0
    wi.cell(row=f, column=1, value="RESUMEN").font = NEG; f += 1
    filas = []
    for nombre, etiqueta, cq, cv in (("premium", "Premium", "cuota_premium", "vendido_premium"), ("ultra", "Ultra Premium", "cuota_ultra", "vendido_ultra")):
        tt = t[(t[f"cuota_{nombre}"] > 0) & t[f"var_{nombre}_pp"].notna()]
        n_tot = len(tt); n_mej = int((tt[f"var_{nombre}_pp"] >= UMBRAL_MANTIENE).sum()); n_man = int((tt[f"var_{nombre}_pp"].abs() < UMBRAL_MANTIENE).sum()); n_emp = int((tt[f"var_{nombre}_pp"] <= -UMBRAL_MANTIENE).sum())
        va, vb = avance_total("antes", cq, cv), avance_total("despues", cq, cv)
        filas.append([etiqueta, f"{n_mej} de {n_tot} tiendas ({100 * n_mej / n_tot:.0f}%)" if n_tot else "-", n_man, n_emp, round(va, 1), round(vb, 1), round(vb - va, 1)])
    f = hoja_tabla(wi, f, ["Segmento", "Mejoraron (sobre el total)", "Se mantienen", "Empeoraron", "Avance total antes %", "Avance total después %", "Var total (puntos)"], filas)
    f += 1
    # por region y dentro por operador: 2 columnas
    wi.cell(row=f, column=1, value="VARIACIÓN POR REGIÓN Y OPERADOR (puntos de avance, corte actual vs anterior)").font = NEG; f += 1
    tr = t[(t["cuota_premium"] > 0) | (t["cuota_ultra"] > 0)].copy()
    dq_b, dq_a = dq[dq["corte"] == "despues"].copy(), dq[dq["corte"] == "antes"].copy()
    for x in (dq_b, dq_a):
        x["region"] = x["pdv"].map(region_por_pdv()).fillna("SIN REGIÓN")
    def var_pp(fa_, fb_, cq, cv):
        qa_, va_ = pd.to_numeric(fa_[cq], errors="coerce").fillna(0).sum(), pd.to_numeric(fa_[cv], errors="coerce").fillna(0).sum()
        qb_, vb_ = pd.to_numeric(fb_[cq], errors="coerce").fillna(0).sum(), pd.to_numeric(fb_[cv], errors="coerce").fillna(0).sum()
        if not qb_:
            return None
        return round(100 * vb_ / qb_ - (100 * va_ / qa_ if qa_ else 0), 1)
    filas = []
    for reg in sorted(dq_b["region"].unique()):
        b_r, a_r = dq_b[dq_b["region"] == reg], dq_a[dq_a["region"] == reg]
        filas.append([reg, var_pp(a_r, b_r, "cuota_premium", "vendido_premium"), var_pp(a_r, b_r, "cuota_ultra", "vendido_ultra")])
        for op in sorted(b_r["operador"].astype(str).unique()):
            filas.append([f"    {op}", var_pp(a_r[a_r["operador"] == op], b_r[b_r["operador"] == op], "cuota_premium", "vendido_premium"),
                          var_pp(a_r[a_r["operador"] == op], b_r[b_r["operador"] == op], "cuota_ultra", "vendido_ultra")])
    filas.append(["TOTAL", var_pp(dq_a, dq_b, "cuota_premium", "vendido_premium"), var_pp(dq_a, dq_b, "cuota_ultra", "vendido_ultra")])
    ini_reg = f + 1
    f = hoja_tabla(wi, f, ["Región / Operador", "Var Premium (puntos)", "Var Ultra Premium (puntos)"], filas)
    for r in range(ini_reg, f):
        v = wi.cell(row=r, column=1).value
        if v and not str(v).startswith("    "):
            for c in range(1, 4):
                wi.cell(row=r, column=c).font = NEG; wi.cell(row=r, column=c).fill = GRIS
        for c in (2, 3):
            x = wi.cell(row=r, column=c).value
            if isinstance(x, (int, float)):
                wi.cell(row=r, column=c).fill = VERDE if x >= UMBRAL_MANTIENE else (ROJO if x <= -UMBRAL_MANTIENE else PatternFill())
    f += 1
    for nombre, etiqueta in (("premium", "PREMIUM"), ("ultra", "ULTRA PREMIUM")):
        tt = t[(t[f"cuota_{nombre}"] > 0) & t[f"var_{nombre}_pp"].notna()].copy()
        cab = ["Tienda", "Región", "Promotores", "Vendidos", "Avance antes %", "Avance después %", "Var puntos"]
        fila_de = lambda x: [x["pdv"], x["region"], x["promotores"], x["vendidos_despues"], round(x[f"avance_{nombre}_antes"], 1), round(x[f"avance_{nombre}_despues"], 1), round(x[f"var_{nombre}_pp"], 1)]
        mej = tt[tt[f"var_{nombre}_pp"] >= UMBRAL_MANTIENE].sort_values(f"var_{nombre}_pp", ascending=False).head(5)
        wi.cell(row=f, column=1, value=f"{etiqueta} · Top 5 que más mejoraron").font = NEG; f += 1
        filas = [fila_de(x) for _, x in mej.iterrows()] or [["(ninguna mejoró 3 puntos o más)", "", "", "", "", "", ""]]
        f = hoja_tabla(wi, f, cab, filas)
        for r in range(f - len(filas), f):
            wi.cell(row=r, column=7).fill = VERDE
        man = tt[tt[f"var_{nombre}_pp"].abs() < UMBRAL_MANTIENE].sort_values("vendidos_despues", ascending=False).head(3)
        wi.cell(row=f, column=1, value=f"{etiqueta} · Se mantienen: top 3 por relevancia de ventas").font = NEG; f += 1
        filas = [fila_de(x) for _, x in man.iterrows()] or [["(ninguna)", "", "", "", "", "", ""]]
        f = hoja_tabla(wi, f, cab, filas)
        emp = tt[tt[f"var_{nombre}_pp"] <= -UMBRAL_MANTIENE].sort_values(f"var_{nombre}_pp").head(5)
        if len(emp):
            wi.cell(row=f, column=1, value=f"{etiqueta} · Empeoraron (las más negativas)").font = NEG; f += 1
            filas = [fila_de(x) for _, x in emp.iterrows()]
            f = hoja_tabla(wi, f, cab, filas)
            for r in range(f - len(filas), f):
                wi.cell(row=r, column=7).fill = ROJO
        else:
            wi.cell(row=f, column=1, value=f"{etiqueta} · Ninguna tienda empeoró 3 puntos o más: sin alerta"); f += 1
        f += 1
    for col, a in zip("ABCDEFG", [44, 26, 40, 12, 16, 16, 14]):
        wi.column_dimensions[col].width = a

    # CORREOS: solo nombres
    wc = wb.create_sheet("CORREOS")
    hoja_tabla(wc, 1, ["Nombre", "Tipo", "Estado"], [[x["nombre"], x["tipo"], x["estado"]] for _, x in cp.iterrows()], [40, 14, 24])
    wc.freeze_panes = "A2"

    # TIENDAS
    wt = wb.create_sheet("TIENDAS")
    cab = ["Operador", "Tienda", "Promotores", "Cuota", "Vendidos antes", "Vendidos después", "Var unidades", "Cuota Premium", "Avance Premium antes %",
           "Avance Premium después %", "Var Premium (puntos)", "Cuota Ultra", "Avance Ultra antes %", "Avance Ultra después %", "Var Ultra (puntos)", "Alerta"]
    t2 = t.sort_values("var_unidades", key=lambda s: s.abs(), ascending=False)
    filas = [[x["operador"], x["pdv"], x["promotores"], x["cuota"], x["vendidos_antes"], x["vendidos_despues"], x["var_unidades"], x["cuota_premium"],
              None if pd.isna(x["avance_premium_antes"]) else round(x["avance_premium_antes"], 1), None if pd.isna(x["avance_premium_despues"]) else round(x["avance_premium_despues"], 1),
              None if pd.isna(x["var_premium_pp"]) else round(x["var_premium_pp"], 1), x["cuota_ultra"],
              None if pd.isna(x["avance_ultra_antes"]) else round(x["avance_ultra_antes"], 1), None if pd.isna(x["avance_ultra_despues"]) else round(x["avance_ultra_despues"], 1),
              None if pd.isna(x["var_ultra_pp"]) else round(x["var_ultra_pp"], 1), x["alerta"]] for _, x in t2.iterrows()]
    hoja_tabla(wt, 1, cab, filas, [11, 36, 40, 8, 10, 10, 10, 10, 12, 12, 12, 10, 12, 12, 12, 60])
    wt.freeze_panes = "C2"; wt.auto_filter.ref = wt.dimensions
    for r in range(2, len(filas) + 2):
        if wt.cell(row=r, column=16).value:
            wt.cell(row=r, column=16).fill = ROJO

    # SOPORTE: tablas de los correos, formuladas sobre DATOS (corte despues, promotores con cuota)
    wsop = wb.create_sheet("SOPORTE")
    wsop["A1"] = f"Tablas que van en los correos · corte {fb:%d/%m/%Y} · fórmulas sobre DATOS (corte = despues)"; wsop["A1"].font = NEG
    f = 3
    wsop.cell(row=f, column=1, value="RESUMEN EJECUTIVO (Nico, Claudio)").font = NEG; f += 1
    conq = f',{D("I")},">0"'
    filas = [["Total equipos", f"={suma('J', 'despues', conq)}", f"={suma('I', 'despues', conq)}", f"=IF(C{f+1}=0,\"\",B{f+1}/C{f+1})"],
             ["Premium", f"={suma('L', 'despues', conq)}", f"={suma('K', 'despues', conq)}", f"=IF(C{f+2}=0,\"\",B{f+2}/C{f+2})"],
             ["Ultra Premium", f"={suma('N', 'despues', conq)}", f"={suma('M', 'despues', conq)}", f"=IF(C{f+3}=0,\"\",B{f+3}/C{f+3})"],
             ["Comisión acumulada S/", f"={suma('P', 'despues')}", "", ""],
             ["Promotores con cuota", f'=COUNTIFS({D("A")},"despues",{D("I")},">0")', "", ""]]
    f = hoja_tabla(wsop, f, ["Indicador", "Vendido", "Cuota", "Avance"], filas, [40, 14, 14, 10])
    for r in range(f - 5, f):
        wsop.cell(row=r, column=4).number_format = "0%"; wsop.cell(row=r, column=2).number_format = "#,##0"; wsop.cell(row=r, column=3).number_format = "#,##0"
    f += 1
    for clave, col, titulo in (("coordinador", "H", "POR COORDINADOR (Claudio, cc Evelyn)"), ("supervisor", "G", "POR SUPERVISOR (soporte)")):
        wsop.cell(row=f, column=1, value=titulo).font = NEG; f += 1
        nombres = sorted({str(x) for x in d[(d["corte"] == "despues") & (pd.to_numeric(d["cuota_pdv"], errors="coerce").fillna(0) > 0)][clave] if str(x).strip() and str(x) != "nan"})
        filas = []
        for i, nmb in enumerate(nombres):
            r = f + 1 + i
            k = f',{D(col)},A{r}{conq}'
            filas.append([nmb, f'=COUNTIFS({D("A")},"despues",{D(col)},A{r}{conq})', f"={suma('J', 'despues', k)}", f"={suma('I', 'despues', k)}", f"=IF(D{r}=0,\"\",C{r}/D{r})",
                          f"={suma('L', 'despues', k)}", f"={suma('K', 'despues', k)}", f"=IF(G{r}=0,\"\",F{r}/G{r})",
                          f"={suma('N', 'despues', k)}", f"={suma('M', 'despues', k)}", f"=IF(J{r}=0,\"\",I{r}/J{r})", f"={suma('P', 'despues', k)}"])
        r = f + 1 + len(nombres)
        filas.append(["TOTAL", f"=SUM(B{f+1}:B{r-1})", f"=SUM(C{f+1}:C{r-1})", f"=SUM(D{f+1}:D{r-1})", f"=IF(D{r}=0,\"\",C{r}/D{r})", f"=SUM(F{f+1}:F{r-1})", f"=SUM(G{f+1}:G{r-1})",
                      f"=IF(G{r}=0,\"\",F{r}/G{r})", f"=SUM(I{f+1}:I{r-1})", f"=SUM(J{f+1}:J{r-1})", f"=IF(J{r}=0,\"\",I{r}/J{r})", f"=SUM(L{f+1}:L{r-1})"])
        f = hoja_tabla(wsop, f, [clave.capitalize(), "Promotores", "Vendido", "Cuota", "Avance", "Vendido Premium", "Cuota Premium", "Avance Premium",
                                 "Vendido Ultra", "Cuota Ultra", "Avance Ultra", "Comisión S/"], filas, [40, 11, 10, 10, 9, 12, 12, 12, 12, 12, 12, 14])
        for rr in range(f - len(filas), f):
            for c in (5, 8, 11):
                wsop.cell(row=rr, column=c).number_format = "0%"
            wsop.cell(row=rr, column=12).number_format = "#,##0.00"
        for c in wsop[f - 1]:
            c.font = NEG
        f += 1

    # DATOS
    wd = wb.create_sheet("DATOS")
    cab = ["corte", "id_promotor", "nombre", "operador", "pdv", "cobertura", "supervisor", "coordinador", "cuota", "vendidos", "cuota_premium", "vendido_premium",
           "cuota_ultra", "vendido_ultra", "avance", "comision", "variable", "alerta", "var_unidades", "var_comision", "por_que", "prom_dia"]
    dd = d[["corte", "id_promotor", "nombre", "operador", "pdv", "cobertura", "supervisor", "coordinador", "cuota_pdv", "vendidos_pdv", "cuota_premium", "vendido_premium",
            "cuota_ultra", "vendido_ultra", "avance_pdv", "comision_acum", "variable_soles", "alerta", "var_unidades", "var_comision", "por_que", "prom_dia"]]
    hoja_tabla(wd, 1, cab, [[None if (isinstance(v, float) and pd.isna(v)) else v for v in x] for x in dd.itertuples(index=False)],
               [9, 10, 34, 10, 34, 24, 30, 30, 8, 9, 9, 9, 9, 9, 8, 11, 9, 50, 10, 11, 60, 9])
    wd.freeze_panes = "D2"; wd.auto_filter.ref = wd.dimensions

    tmp = ARCHIVO.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    try:
        os.replace(tmp, ARCHIVO)
        out = ARCHIVO
    except PermissionError:  # abierto en Excel: copia con hora (el OK se sigue leyendo del archivo fijo)
        out = ARCHIVO.with_name(f"Control_calidad_{datetime.now():%H%M%S}.xlsx")
        os.replace(tmp, out)
    print(f"Control de calidad: {out} | corte {fb:%d/%m} vs {fa:%d/%m} | alertas {len(d[(d['corte'] == 'despues') & (d['alerta'] != '')])} | "
          f"correos pendientes {len(cp)} | OK={ok_previo or '(vacío: ENVÍO DETENIDO)'}" if fa is not None else f"Control de calidad: {out} (primer corte)")
    return out


def verificar_ok():
    v = leer_ok()
    if v == "OK":
        print("Control de calidad: OK -> el envío sale")
        return 0
    print(f"Control de calidad: celda {CELDA_OK} sin OK -> ENVÍO DETENIDO hasta que el usuario revise y vuelva a escribir OK en {ARCHIVO}")
    try:
        from dotenv import load_dotenv
        load_dotenv(RAIZ / ".env")
        from alerta import correo
        a_ = os.getenv("CORREO_PRUEBA", "")
        if a_:
            correo.enviar(a_, "ENVÍO DETENIDO – falta OK en Control_calidad.xlsx",
                          correo.cuerpo_html(f"El envío diario no salió porque la celda {CELDA_OK} de {ARCHIVO} no dice OK." + chr(10)
                                             + "Revisa y vuelve a escribir OK; la siguiente corrida sale sola."))
    except Exception as e:
        print(f"(no se pudo avisar por correo: {e})")
    return 2


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--verificar-ok", action="store_true")
    a = ap.parse_args()
    if a.verificar_ok:
        sys.exit(verificar_ok())
    generar()


if __name__ == "__main__":
    main()
