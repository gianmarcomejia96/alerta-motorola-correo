"""Contraste entre dos corridas del calculo (p. ej. linea base sin VENTA_OPERADOR vs calculo con VENTA_OPERADOR, o ayer
vs hoy): cuanto cambia el saldo total, por tipo de cobertura y quienes son las personas que mas varian.

    python comparar_calculos.py --antes <Alerta_calculo_A.xlsx> --despues <Alerta_calculo_B.xlsx> [--abrir]
    (sin argumentos: antes = salida_alerta/baseline_sin_venta_operador/*.xlsx, despues = ultimo Alerta_calculo_*.xlsx)

Escribe salida_alerta/Variacion_<fecha>_<hora>.xlsx con dos hojas (pedido 31/10/2026): VARIACION_TOTAL y POR_PDV (las
variaciones mas representativas por punto de venta, con la columna "Por que"). Pedido original 29/10/2026.
"""
import argparse
import os
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

from alerta import rutas

SALIDA = rutas.SALIDA
METRICAS = ["cuota_pdv", "vendidos_pdv", "cuota_premium", "vendido_premium", "cuota_ultra", "vendido_ultra", "comision_acum"]
# Columnas que explican POR QUE cambia la comision entre cortes (pedido 31/10/2026: "es un monton de diferencia, hace sentido?"):
# la escala por rango de venta (variable_soles), el umbral del 70% (avance_pdv), la cobertura y los grupos que empiezan a pagar.
EXPLICAN = ["avance_pdv", "variable_soles", "origen_variable", "cobertura", "pdvs"]
UMBRAL = 0.70


def alerta(f):
    """Texto de alerta cuando la variacion no hace sentido: mas del doble del promedio diario del promotor, unidades que
    bajan, o comision que cambia sin unidades (cobertura, escala). Vacio = normal."""
    du, dc, pd_ = float(f.get("var_vendidos_pdv", 0) or 0), float(f.get("var_comision_acum", 0) or 0), float(f.get("prom_dia", 0) or 0)
    m = []
    if du < 0:
        m.append(f"BAJAN unidades ({du:+.0f})")
    if du >= 5 and pd_ > 0 and du > 2 * pd_:
        m.append(f"MAS DEL DOBLE de su ritmo: {du:+.0f} unidades en un dia vs {pd_:.1f} por dia")
    if du >= 5 and pd_ == 0:
        m.append(f"{du:+.0f} unidades sin venta previa en el mes")
    if str(f.get("cobertura_antes", "")) != str(f.get("cobertura_despues", "")) and str(f.get("cobertura_despues", "")) not in ("", "nan"):
        m.append("CAMBIA la cobertura (tiendas asignadas)")
    if abs(dc) > 0.005 and du == 0:
        m.append(f"comision cambia S/ {dc:+,.2f} sin unidades nuevas")
    return " | ".join(m)


def grupos_que_pagan(det):
    """DETALLE -> {id_promotor: 'G47, EDGE 70+'} con los grupos cuya comision proyectada es > 0."""
    if det is None or not len(det) or "comision_proyectada" not in det.columns:
        return {}
    d = det[pd.to_numeric(det["comision_proyectada"], errors="coerce").fillna(0) > 0.005]
    return d.groupby(d["id_promotor"].astype(str))["grupo"].apply(lambda g: ", ".join(sorted(set(map(str, g))))).to_dict()


def por_que(f):
    """Texto corto con las causas del cambio de comision de un promotor (fila del cruce antes/despues)."""
    m = []
    if str(f.get("cobertura_antes", "")) != str(f.get("cobertura_despues", "")) and str(f.get("cobertura_despues", "")) not in ("", "nan"):
        m.append(f"cobertura: {f.get('cobertura_antes', '')} -> {f.get('cobertura_despues', '')} ({f.get('pdvs_despues', '')})")
    va, vb = float(f.get("variable_soles_antes", 0) or 0), float(f.get("variable_soles_despues", 0) or 0)
    if va and vb and abs(va - vb) > 0.5:
        m.append(f"escala: S/ {va:,.0f} -> S/ {vb:,.0f} ({f.get('origen_variable_despues', '')})")
    aa, ab = float(f.get("avance_pdv_antes", 0) or 0), float(f.get("avance_pdv_despues", 0) or 0)
    if aa < UMBRAL <= ab:
        m.append(f"cruza el 70% general ({aa:.1%} -> {ab:.1%}): empieza a cobrar")
    elif ab < UMBRAL <= aa:
        m.append(f"cae bajo el 70% general ({aa:.1%} -> {ab:.1%}): deja de cobrar")
    ga = {x.strip() for x in str(f.get("grupos_pagan_antes", "") or "").split(",") if x.strip() and x.strip() != "nan"}
    gb = {x.strip() for x in str(f.get("grupos_pagan_despues", "") or "").split(",") if x.strip() and x.strip() != "nan"}
    if gb - ga:
        m.append("grupos que empiezan a pagar (llegan al 70%): " + ", ".join(sorted(gb - ga)))
    if ga - gb:
        m.append("grupos que dejan de pagar: " + ", ".join(sorted(ga - gb)))
    du = float(f.get("var_vendidos_pdv", 0) or 0)
    if du:
        m.append(f"{du:+.0f} unidades")
    return " | ".join(m)



RESUMEN_FIJO = SALIDA / "Resumen_mes_acumulado.xlsx"  # pedido por el usuario 29/10: siempre el mismo archivo, se regenera en cada corrida


def preparar(a):
    a = a.copy()
    a["id_promotor"] = a["id_promotor"].astype(str)
    a["tipo"] = a["cobertura"].astype(str).str.split(" ").str[0] if "cobertura" in a.columns else ""
    for c in METRICAS:  # columnas nuevas (cuota_ultra, vendido_ultra 30/10) pueden faltar en corridas anteriores
        a[c] = pd.to_numeric(a[c], errors="coerce").fillna(0) if c in a.columns else 0.0
    for c in ("supervisor", "coordinador", "estado", "nombre"):
        if c not in a.columns:
            a[c] = ""
    for c in EXPLICAN:
        if c not in a.columns:
            a[c] = 0.0 if c in ("avance_pdv", "variable_soles") else ""
    if "grupos_pagan" not in a.columns:
        a["grupos_pagan"] = a["id_promotor"].map(grupos_que_pagan(a.attrs.get("detalle"))).fillna("")
    return a


def consolidado(d, clave):
    """Mes acumulado por coordinador o supervisor: promotores, listos, cuota, vendidos, avance, premium y comision."""
    d = d.copy()
    d["listo"] = d["estado"].astype(str).str.upper().str.startswith("LISTO").astype(int)
    g = d.groupby(clave).agg(Promotores=("id_promotor", "count"), Listos=("listo", "sum"),
                             **{"Cuota": ("cuota_pdv", "sum"), "Vendidos": ("vendidos_pdv", "sum"),
                                "Cuota premium": ("cuota_premium", "sum"), "Vendido premium": ("vendido_premium", "sum"),
                                "Comision S/": ("comision_acum", "sum")}).reset_index()
    g["Avance %"] = (g["Vendidos"] / g["Cuota"].replace(0, float("nan")) * 100).round(1)
    g["Avance premium %"] = (g["Vendido premium"] / g["Cuota premium"].replace(0, float("nan")) * 100).round(1)
    g = g.sort_values("Comision S/", ascending=False)
    tot = {clave: "TOTAL", "Promotores": g["Promotores"].sum(), "Listos": g["Listos"].sum(), "Cuota": g["Cuota"].sum(),
           "Vendidos": g["Vendidos"].sum(), "Cuota premium": g["Cuota premium"].sum(), "Vendido premium": g["Vendido premium"].sum(),
           "Comision S/": round(g["Comision S/"].sum(), 2),
           "Avance %": round(g["Vendidos"].sum() / g["Cuota"].sum() * 100, 1) if g["Cuota"].sum() else None,
           "Avance premium %": round(g["Vendido premium"].sum() / g["Cuota premium"].sum() * 100, 1) if g["Cuota premium"].sum() else None}
    g = pd.concat([g, pd.DataFrame([tot])], ignore_index=True)
    g["Comision S/"] = g["Comision S/"].round(2)
    return g[[clave, "Promotores", "Listos", "Cuota", "Vendidos", "Avance %", "Cuota premium", "Vendido premium", "Avance premium %", "Comision S/"]]


def escribir_resumen_fijo(antes, despues, etiqueta_antes, etiqueta_despues, fc=None, ruta=RESUMEN_FIJO):
    """Excel fijo con la hoja RESUMEN (totales del mes acumulado y variacion vs la corrida anterior), POR_TIPO y
    QUIEN_VARIA (las 30 personas que mas cambian). antes puede ser None (primera corrida)."""
    despues = preparar(despues)
    if antes is None:
        antes = despues.copy()
        for c in METRICAS:
            antes[c] = 0.0
        etiqueta_antes = "(sin corrida anterior)"
    else:
        antes = preparar(antes)
    resumen, por_tipo, por_prom = comparar(antes, despues)
    cab = pd.DataFrame([("Corte", f"{pd.Timestamp(fc):%d/%m/%Y}" if fc is not None else ""),
                        ("Corrida anterior (antes)", etiqueta_antes), ("Corrida actual (despues)", etiqueta_despues),
                        ("Generado", datetime.now().strftime("%d/%m/%Y %H:%M"))], columns=["Campo", "Valor"])
    tmp = Path(str(ruta) + ".tmp.xlsx")
    with pd.ExcelWriter(tmp, engine="openpyxl") as w:
        cab.to_excel(w, sheet_name="RESUMEN", index=False, startrow=0)
        resumen.to_excel(w, sheet_name="RESUMEN", index=False, startrow=len(cab) + 3)
        por_tipo.to_excel(w, sheet_name="POR_TIPO", index=False)
        for nombre, clave in (("POR_COORDINADOR", "coordinador"), ("POR_SUPERVISOR", "supervisor")):
            consolidado(despues, clave).to_excel(w, sheet_name=nombre, index=False)
        top = por_prom[por_prom["var_comision_acum"].abs() > 0.005].head(30)
        top.to_excel(w, sheet_name="QUIEN_VARIA", index=False)
        try:  # carga retroactiva del DW en la ultima extraccion (alerta/retroactivo.py); hoja informativa
            from alerta import retroactivo
            retro = retroactivo.ultima_extraccion(str(rutas.DATA))
            if retro.empty:
                retro = pd.DataFrame([{"aviso": "sin cambios retroactivos en la ultima extraccion del DW"}])
            retro.to_excel(w, sheet_name="RETRO_MOTOTALK", index=False)
        except Exception as e:
            pd.DataFrame([{"aviso": f"no se pudo leer el registro retroactivo: {e}"}]).to_excel(w, sheet_name="RETRO_MOTOTALK", index=False)
        for name, ws in w.sheets.items():
            if name != "RESUMEN":
                ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col[:300]) + 2, 50)
    try:
        os.replace(tmp, ruta)
    except PermissionError:  # abierto en Excel: se deja la copia con hora
        alt = Path(str(ruta).replace(".xlsx", f"_{datetime.now():%H%M%S}.xlsx"))
        os.replace(tmp, alt)
        return alt
    return Path(ruta)


def leer(ruta):
    a = pd.read_excel(ruta, sheet_name="CALCULOS")
    a["id_promotor"] = a["id_promotor"].astype(str)
    try:
        a["grupos_pagan"] = a["id_promotor"].map(grupos_que_pagan(pd.read_excel(ruta, sheet_name="DETALLE"))).fillna("")
    except Exception:
        a["grupos_pagan"] = ""
    for c in EXPLICAN:
        if c not in a.columns:
            a[c] = 0.0 if c in ("avance_pdv", "variable_soles") else ""
    a["tipo"] = a["cobertura"].astype(str).str.split(" ").str[0] if "cobertura" in a.columns else ""
    for c in METRICAS:  # columnas nuevas (cuota_ultra, vendido_ultra 30/10) pueden faltar en corridas anteriores
        a[c] = pd.to_numeric(a[c], errors="coerce").fillna(0) if c in a.columns else 0.0
    return a


def comparar(antes, despues):
    k = ["id_promotor"]
    ex = EXPLICAN + ["grupos_pagan"]
    m = antes[k + ["nombre", "tipo", "estado", "supervisor", "coordinador"] + METRICAS + ex].merge(
        despues[k + ["nombre", "tipo", "estado"] + METRICAS + ex], on=k, how="outer", suffixes=("_antes", "_despues"), indicator=True)
    m["nombre"] = m["nombre_despues"].fillna(m["nombre_antes"])
    m["tipo"] = m["tipo_despues"].fillna(m["tipo_antes"])
    for c in METRICAS:
        m[c + "_antes"] = m[c + "_antes"].fillna(0)
        m[c + "_despues"] = m[c + "_despues"].fillna(0)
        m["var_" + c] = (m[c + "_despues"] - m[c + "_antes"]).round(2)
    import numpy as np
    base = m["comision_acum_antes"].astype(float)
    m["var_%_comision"] = np.where(base > 0, (m["var_comision_acum"].astype(float) / base.replace(0, np.nan) * 100).round(1), np.nan)
    m["cambio_estado"] = (m["estado_antes"].fillna("") != m["estado_despues"].fillna("")).map({True: "SI", False: ""})
    m["situacion"] = m["_merge"].map({"both": "", "left_only": "SOLO ANTES", "right_only": "SOLO DESPUES"})
    m["por_que"] = m.apply(por_que, axis=1)
    cols = ["id_promotor", "nombre", "tipo", "supervisor", "coordinador", "situacion", "cambio_estado",
            "estado_antes", "estado_despues"] + [x for c in METRICAS for x in (c + "_antes", c + "_despues", "var_" + c)] + ["var_%_comision", "por_que",
            "avance_pdv_antes", "avance_pdv_despues", "variable_soles_antes", "variable_soles_despues", "cobertura_antes", "cobertura_despues"]
    por_prom = m[cols].sort_values("var_comision_acum", key=lambda s: s.abs(), ascending=False)
    por_tipo = m.groupby("tipo").agg(promotores=("id_promotor", "count"),
                                     **{c + "_antes": (c + "_antes", "sum") for c in METRICAS},
                                     **{c + "_despues": (c + "_despues", "sum") for c in METRICAS}).round(2).reset_index()
    for c in METRICAS:
        por_tipo["var_" + c] = (por_tipo[c + "_despues"] - por_tipo[c + "_antes"]).round(2)
    tot = {c: (float(m[c + "_antes"].sum()), float(m[c + "_despues"].sum())) for c in METRICAS}
    n_cambian = int((m["var_comision_acum"].abs() > 0.005).sum())
    resumen = pd.DataFrame([
        ("Promotores comparados", len(m), "", ""),
        ("Promotores cuya comision cambia", n_cambian, "", ""),
        ("  suben", int((m["var_comision_acum"] > 0.005).sum()), "", ""),
        ("  bajan", int((m["var_comision_acum"] < -0.005).sum()), "", ""),
        ("Promotores que cambian de estado (listo/excluido)", int((m["cambio_estado"] == "SI").sum()), "", ""),
        ("Solo en una corrida", int((m["situacion"] != "").sum()), "", ""),
    ] + [(f"Total {c}", round(a, 2), round(b, 2), round(b - a, 2)) for c, (a, b) in tot.items()],
        columns=["Indicador", "Antes", "Despues", "Variacion"])
    return resumen, por_tipo, por_prom


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--antes")
    ap.add_argument("--despues")
    ap.add_argument("--salida", default=str(SALIDA))
    ap.add_argument("--abrir", action="store_true")
    a = ap.parse_args()
    antes = a.antes or next(iter(sorted((SALIDA / "baseline_sin_venta_operador").glob("Alerta_calculo_*.xlsx"))), None)
    despues = a.despues or max(SALIDA.glob("Alerta_calculo_*.xlsx"), key=lambda p: p.stat().st_mtime, default=None)
    if not antes or not despues:
        sys.exit("Faltan archivos: --antes y --despues (o la linea base y un Alerta_calculo_*.xlsx en salida_alerta).")
    A, B = leer(antes), leer(despues)
    resumen, por_tipo, por_prom = comparar(A, B)
    meta = pd.DataFrame([("Antes", str(antes), datetime.fromtimestamp(Path(antes).stat().st_mtime).strftime("%d/%m/%Y %H:%M")),
                         ("Despues", str(despues), datetime.fromtimestamp(Path(despues).stat().st_mtime).strftime("%d/%m/%Y %H:%M"))],
                        columns=["Corrida", "Archivo", "Generado"])
    # Pedido 31/10/2026: UNA sola hoja, solo las columnas de variacion, y ALERTA cuando la variacion no hace sentido con
    # el ritmo del promotor (mas del doble de su promedio diario), baja, o cambia la comision sin unidades (cobertura/escala)
    pdv_b = B.set_index("id_promotor")[["operador", "pdv"]] if "pdv" in B.columns else None
    pp = por_prom.copy()
    pp["operador"] = pp["id_promotor"].map(pdv_b["operador"]) if pdv_b is not None else ""
    pp["pdv"] = pp["id_promotor"].map(pdv_b["pdv"]) if pdv_b is not None else ""
    try:
        dias_antes = max(int(pd.Timestamp(A["fecha_corte"].iloc[0]).day), 1)
    except Exception:
        dias_antes = 1
    pp["prom_dia"] = (pp["vendidos_pdv_antes"] / dias_antes).round(1)
    pp = pp[(pp["var_comision_acum"].abs() > 0.005) | (pp["var_vendidos_pdv"] != 0)]
    pp["alerta"] = [alerta(f) for _, f in pp.iterrows()]
    pp = pp.sort_values(["alerta", "var_comision_acum"], key=lambda c: (c != "") if c.name == "alerta" else c.abs(), ascending=[False, False])
    var = pp[["operador", "pdv", "nombre", "var_vendidos_pdv", "var_comision_acum", "var_%_comision", "alerta", "por_que"]].rename(columns={
        "operador": "Operador", "pdv": "Punto de venta", "nombre": "Promotor", "var_vendidos_pdv": "Var unidades",
        "var_comision_acum": "Var comision S/", "var_%_comision": "Var %", "alerta": "ALERTA", "por_que": "Por que"})
    tot_u, tot_c = float(pp["var_vendidos_pdv"].sum()), float(pp["var_comision_acum"].sum())
    total = pd.DataFrame([{"Operador": "TOTAL", "Punto de venta": f"{meta.iloc[0]['Archivo'].split(chr(92))[-1]} -> {meta.iloc[1]['Archivo'].split(chr(92))[-1]}",
                           "Promotor": f"{len(pp)} promotores varian", "Var unidades": tot_u, "Var comision S/": round(tot_c, 2),
                           "Var %": round(tot_c / float(A["comision_acum"].sum()) * 100, 1) if float(A["comision_acum"].sum()) else None,
                           "ALERTA": f"{int((pp['alerta'] != '').sum())} alertas", "Por que": ""}])
    var = pd.concat([total, var], ignore_index=True)
    out = Path(a.salida) / f"Variacion_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        var.to_excel(w, sheet_name="VARIACION", index=False)
        ws = w.sheets["VARIACION"]
        ws.freeze_panes = "D3"; ws.auto_filter.ref = ws.dimensions
        from openpyxl.styles import Font, PatternFill
        for c in ws[2]:
            c.font = Font(bold=True)
        rojo = PatternFill("solid", fgColor="FFCDD2")
        for row in ws.iter_rows(min_row=2, max_row=len(var) + 1):
            row[4].number_format = "#,##0.00"; row[5].number_format = "0.0"
            if row[6].value and ws.cell(row=row[0].row, column=1).value != "TOTAL":
                row[6].fill = rojo
        for col, ancho in zip(ws.columns, [12, 36, 34, 12, 15, 9, 60, 90]):
            ws.column_dimensions[col[0].column_letter].width = ancho
    print(f"Variacion: {out}")
    print(resumen.to_string(index=False))
    al = pp[pp["alerta"] != ""]
    print("")
    print("ALERTAS: " + str(len(al)))
    for _, f in al.iterrows():
        print(f"  {f['nombre'][:32]:32} {f['var_vendidos_pdv']:+5.0f} u  S/ {f['var_comision_acum']:+9.2f} | {f['alerta']}")
    top = por_prom[por_prom["var_comision_acum"].abs() > 0.005].head(15)
    if len(top):
        print("\nLas personas que mas varian (comision):")
        print(top[["nombre", "tipo", "vendidos_pdv_antes", "vendidos_pdv_despues", "comision_acum_antes", "comision_acum_despues", "var_comision_acum", "var_%_comision", "por_que"]].to_string(index=False))
    else:
        print("\nNinguna comision cambia entre las dos corridas.")
    if a.abrir:
        os.startfile(out)


if __name__ == "__main__":
    main()
