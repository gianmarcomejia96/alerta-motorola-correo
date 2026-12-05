"""MOTOTALK vs OPERADOR (pedido 31/10/2026): cuanto difiere la venta que reportan los promotores en Mototalk de la venta
cerrada que manda cada operador (hoja VENTA_OPERADOR), por operador, por tienda y hasta la persona. Excel con FORMULAS
(SUMIFS sobre la hoja DATOS) para que se pueda auditar y recalcular en Excel.

Regla de comparacion: por tienda, Mototalk se compara contra el operador solo hasta la ULTIMA FECHA que ese operador
reporto para esa tienda (misma regla del calculo). Lo que Mototalk tiene despues de esa fecha se muestra aparte.

    python reporte_mototalk_vs_operador.py [--maqueta C:\\dev\\fuentes\\Maqueta_alertas_motorola_v2.xlsx] [--abrir]
Escribe salida_alerta/Mototalk_vs_operador_<corte>.xlsx con PARAMETROS, RESUMEN_OPERADOR, POR_TIENDA, POR_PERSONA, DATOS.
"""
import argparse
import os
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
from alerta import rutas

MAQUETA, SALIDA = rutas.MAQUETA, rutas.SALIDA

CAB = Font(bold=True, color="FFFFFF")
FONDO = PatternFill("solid", fgColor="37474F")
NEG = Font(bold=True)


def datos(r, fc):
    """Tabla DATOS: una fila por fuente | operador | tienda | promotor | fecha | producto | unidades | comparable."""
    fc = pd.Timestamp(fc)
    mt = r.attrs["mototalk_crudo"].copy()
    op = r.attrs.get("venta_operador_df")
    if op is None or not len(op):
        sys.exit("La maqueta no tiene VENTA_OPERADOR con datos: no hay contra que comparar.")
    mt = mt[mt["fecha"] <= fc]
    mt["ID"] = mt["operador"].str.upper() + mt["pdv"]
    op = op.copy()
    op["ID"] = op["operador"].str.upper() + op["pdv"]
    ultima = op.groupby("ID")["fecha"].max()
    mt["ultima_operador"] = mt["ID"].map(ultima)
    mt["comparable"] = "SIN DATA OPERADOR"
    mt.loc[mt["ultima_operador"].notna() & (mt["fecha"] <= mt["ultima_operador"]), "comparable"] = "SI"
    mt.loc[mt["ultima_operador"].notna() & (mt["fecha"] > mt["ultima_operador"]), "comparable"] = "DESPUES DEL CIERRE OPERADOR"
    m = (mt.groupby(["operador", "pdv", "nombre", "fecha", "producto", "comparable", "ultima_operador"], dropna=False)["ventas"]
           .sum().reset_index())
    m.insert(0, "fuente", "MOTOTALK")
    o = op.groupby(["operador", "pdv", "fecha", "producto"])["ventas"].sum().reset_index()
    o["nombre"], o["comparable"] = "", "SI"
    o["ultima_operador"] = (o["operador"].str.upper() + o["pdv"]).map(ultima)
    o.insert(0, "fuente", "OPERADOR")
    d = pd.concat([m, o], ignore_index=True)
    d["operador"] = d["operador"].str.upper()
    con_prom = set(zip(mt["operador"].str.upper(), mt["pdv"]))  # tiendas donde algun promotor reporto en Mototalk este mes
    d["con_promotor"] = ["SI" if (o, t_) in con_prom else "NO" for o, t_ in zip(d["operador"], d["pdv"])]
    d = d.rename(columns={"pdv": "tienda", "nombre": "promotor", "ventas": "unidades"})
    d = d[["fuente", "operador", "tienda", "promotor", "fecha", "producto", "unidades", "comparable", "ultima_operador", "con_promotor"]]
    d["fecha"] = pd.to_datetime(d["fecha"]).dt.date
    d["ultima_operador"] = pd.to_datetime(d["ultima_operador"]).dt.date
    return fc, d.sort_values(["operador", "tienda", "fuente", "fecha"]).reset_index(drop=True), ultima


def hoja(wb, nombre, cab, filas, anchos=None, congelar="C2"):
    ws = wb.create_sheet(nombre)
    ws.append(cab)
    for c in ws[1]:
        c.font, c.fill, c.alignment = CAB, FONDO, Alignment(horizontal="center", vertical="center", wrap_text=True)
    for f in filas:
        ws.append(f)
    ws.freeze_panes = congelar
    ws.auto_filter.ref = ws.dimensions
    for i, a in enumerate(anchos or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = a
    return ws


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--maqueta", default=str(MAQUETA))
    ap.add_argument("--salida", default=str(SALIDA))
    ap.add_argument("--abrir", action="store_true")
    a = ap.parse_args()
    from alerta import fuente_maqueta
    fc, r = fuente_maqueta.leer(a.maqueta)
    fc, d, ultima = datos(r, fc)
    n = len(d) + 1  # ultima fila de DATOS
    D = lambda col: f"DATOS!${col}$2:${col}${n}"
    # SUMIFS sobre DATOS: A fuente, B operador, C tienda, D promotor, G unidades, H comparable
    def suma(fuente, extra):
        return f'SUMIFS({D("G")},{D("A")},"{fuente}"' + "".join(f',{D(c)},{v}' for c, v in extra) + ")"

    wb = Workbook()
    wb.remove(wb.active)
    info = r.attrs.get("venta_operador", {})
    sin_pdv = sum(info.get("sin_pdv", {}).values()) if isinstance(info.get("sin_pdv"), dict) else 0
    sin_modelo = sum(info.get("sin_modelo", {}).values()) if isinstance(info.get("sin_modelo"), dict) else 0
    op_rows = d[d["fuente"] == "OPERADOR"]
    mt_rows = d[d["fuente"] == "MOTOTALK"]
    par = [("Corte", f"{fc:%d/%m/%Y}"), ("Maqueta", a.maqueta), ("Generado", datetime.now().strftime("%d/%m/%Y %H:%M")),
           ("Regla", "Por tienda: Mototalk se compara con el operador solo hasta la ultima fecha que el operador reporto para esa tienda "
                     "(columna comparable = SI). Lo posterior va en 'Mototalk despues del cierre'. Diferencia = Mototalk - Operador."),
           ("Fuente del calculo", r.attrs.get("fuente_ventas", "")),
           ("Venta operador (unidades cruzadas por tienda)", float(op_rows["unidades"].sum())),
           ("Venta operador sin cruce de tienda (DICCIONARIO PDVS): NO comparada", sin_pdv),
           ("Venta operador de modelos fuera de SEGMENTOS: NO comparada", sin_modelo),
           ("Tiendas con data del operador", int(ultima.size)),
           ("Mototalk al corte (unidades, sin RESELLER)", float(mt_rows["unidades"].sum())),
           ("Mototalk en tiendas con data del operador, mismo periodo", float(mt_rows[mt_rows["comparable"] == "SI"]["unidades"].sum())),
           ("Ultima fecha por operador", "; ".join(f"{k}: {v}" for k, v in info.get("cierres", {}).items())),
           ("Hojas", "RESUMEN_OPERADOR y POR_TIENDA y POR_PERSONA son formulas SUMIFS sobre DATOS (cambiar DATOS recalcula todo)")]
    hoja(wb, "PARAMETROS", ["Campo", "Valor"], par, [58, 110], "A2")

    # RESUMEN_OPERADOR: bloque 1 = solo tiendas con promotor en Mototalk (la comparacion que importa); bloque 2 = todas las tiendas
    ops = sorted(op_rows["operador"].unique())
    filas, marcas = [], []
    fila = 2
    for titulo, extra, tcol in (("TIENDAS CON PROMOTOR (Mototalk deberia igualar al operador)", [("J", '"SI"')], "J"),
                                ("TODAS LAS TIENDAS (incluye tiendas online y canales sin promotor)", [], "")):
        filas.append([titulo]); marcas.append(fila); fila += 1
        ini = fila
        for o in ops:
            i = fila
            cnt = (f'=COUNTIFS(POR_TIENDA!$A$2:$A$10000,A{i},POR_TIENDA!$D$2:$D$10000,"SI")' if tcol
                   else f'=COUNTIFS(POR_TIENDA!$A$2:$A$10000,A{i})')
            filas.append([o, cnt, f'=MAXIFS(POR_TIENDA!$E$2:$E$10000,POR_TIENDA!$A$2:$A$10000,A{i})',
                          "=" + suma("OPERADOR", [("B", f"A{i}")] + extra),
                          "=" + suma("MOTOTALK", [("B", f"A{i}"), ("H", '"SI"')] + extra),
                          f"=E{i}-D{i}", f'=IF(D{i}=0,"",F{i}/D{i})',
                          "=" + suma("MOTOTALK", [("B", f"A{i}"), ("H", '"DESPUES DEL CIERRE OPERADOR"')] + extra),
                          "=" + suma("MOTOTALK", [("B", f"A{i}")] + extra)])
            fila += 1
        t = fila
        filas.append(["TOTAL", f"=SUM(B{ini}:B{t-1})", f"=MAX(C{ini}:C{t-1})", f"=SUM(D{ini}:D{t-1})", f"=SUM(E{ini}:E{t-1})", f"=E{t}-D{t}",
                      f'=IF(D{t}=0,"",F{t}/D{t})', f"=SUM(H{ini}:H{t-1})", f"=SUM(I{ini}:I{t-1})"])
        marcas.append(t); fila += 2
        filas.append([])
    ws = hoja(wb, "RESUMEN_OPERADOR", ["Operador", "Tiendas con data operador", "Ultima fecha operador", "Venta OPERADOR (A)",
                                       "MOTOTALK mismo periodo (B)", "Diferencia B - A", "Dif %", "Mototalk despues del cierre",
                                       "Mototalk total al corte"], filas, [14, 14, 14, 16, 18, 16, 10, 18, 16], "B2")
    for mrow in marcas:
        for c in ws[mrow]:
            c.font = NEG
    for row in ws.iter_rows(min_row=2, max_row=fila):
        row[2].number_format = "dd/mm/yyyy"; row[6].number_format = "0.0%"

    # POR_TIENDA (solo tiendas con data del operador), ordenadas por diferencia absoluta (calculada aqui, la celda es formula)
    prom_tienda = (mt_rows.groupby(["operador", "tienda"])["promotor"].apply(lambda s: ", ".join(sorted(set(x for x in s if x)))))
    tiendas = op_rows.groupby(["operador", "tienda"])["unidades"].sum().reset_index()
    tiendas["ultima"] = (tiendas["operador"] + tiendas["tienda"]).map(ultima)
    mt_cmp = mt_rows[mt_rows["comparable"] == "SI"].groupby(["operador", "tienda"])["unidades"].sum()
    tiendas["mt"] = [mt_cmp.get((o, t_), 0.0) for o, t_ in zip(tiendas["operador"], tiendas["tienda"])]
    tiendas["dif"] = tiendas["mt"] - tiendas["unidades"]
    tiendas["con_prom"] = [(o, t_) in prom_tienda.index for o, t_ in zip(tiendas["operador"], tiendas["tienda"])]
    tiendas = tiendas.sort_values(["con_prom", "dif"], key=lambda s: s if s.name == "con_prom" else s.abs(), ascending=[False, False])
    filas = []
    for i, (_, f) in enumerate(tiendas.iterrows(), 2):
        filas.append([f["operador"], f["tienda"], prom_tienda.get((f["operador"], f["tienda"]), "(sin promotor en Mototalk)"),
                      "SI" if f["con_prom"] else "NO",
                      pd.Timestamp(f["ultima"]).date() if pd.notna(f["ultima"]) else None,
                      "=" + suma("OPERADOR", [("B", f"A{i}"), ("C", f"B{i}")]),
                      "=" + suma("MOTOTALK", [("B", f"A{i}"), ("C", f"B{i}"), ("H", '"SI"')]),
                      f"=G{i}-F{i}", f'=IF(F{i}=0,"",H{i}/F{i})',
                      "=" + suma("MOTOTALK", [("B", f"A{i}"), ("C", f"B{i}"), ("H", '"DESPUES DEL CIERRE OPERADOR"')]),
                      "=" + suma("MOTOTALK", [("B", f"A{i}"), ("C", f"B{i}")])])
    ws = hoja(wb, "POR_TIENDA", ["Operador", "Tienda", "Promotores (Mototalk)", "Con promotor", "Ultima fecha operador", "Venta OPERADOR (A)",
                                 "MOTOTALK mismo periodo (B)", "Diferencia B - A", "Dif %", "Mototalk despues del cierre",
                                 "Mototalk total al corte"], filas, [12, 40, 45, 10, 14, 14, 16, 14, 9, 16, 14])
    for row in ws.iter_rows(min_row=2, max_row=len(filas) + 1):
        row[4].number_format = "dd/mm/yyyy"; row[8].number_format = "0.0%"

    # POR_PERSONA: promotor x tienda (todas las tiendas del promotor; sin data del operador = solo Mototalk)
    pp = mt_rows.groupby(["promotor", "operador", "tienda"])["unidades"].sum().reset_index()
    pp = pp[pp["promotor"] != ""]
    pp["ultima"] = (pp["operador"] + pp["tienda"]).map(ultima)
    comp = pp.groupby(["operador", "tienda"])["promotor"].apply(lambda s: sorted(set(s)))
    pp_cmp = mt_rows[mt_rows["comparable"] == "SI"].groupby(["promotor", "operador", "tienda"])["unidades"].sum()
    op_t = op_rows.groupby(["operador", "tienda"])["unidades"].sum()
    pp["mt"] = [pp_cmp.get((p_, o, t_), 0.0) for p_, o, t_ in zip(pp["promotor"], pp["operador"], pp["tienda"])]
    pp["op"] = [op_t.get((o, t_), float("nan")) for o, t_ in zip(pp["operador"], pp["tienda"])]
    pp["dif"] = pp["mt"] - pp["op"]
    pp = pp.sort_values(["dif", "promotor"], key=lambda s: s.abs() if s.name == "dif" else s, ascending=[False, True], na_position="last")
    filas = []
    for i, (_, f) in enumerate(pp.iterrows(), 2):
        otros = [x for x in comp.get((f["operador"], f["tienda"]), []) if x != f["promotor"]]
        con_op = pd.notna(f["ultima"])
        filas.append([f["promotor"], f["operador"], f["tienda"], ", ".join(otros),
                      pd.Timestamp(f["ultima"]).date() if con_op else "SIN DATA OPERADOR",
                      ("=" + suma("OPERADOR", [("B", f"B{i}"), ("C", f"C{i}")])) if con_op else None,
                      ("=" + suma("MOTOTALK", [("B", f"B{i}"), ("C", f"C{i}"), ("D", f"A{i}"), ("H", '"SI"')])) if con_op else None,
                      f"=G{i}-F{i}" if con_op else None, f'=IF(F{i}=0,"",H{i}/F{i})' if con_op else None,
                      "=" + suma("MOTOTALK", [("B", f"B{i}"), ("C", f"C{i}"), ("D", f"A{i}"), ("H", '"DESPUES DEL CIERRE OPERADOR"')]),
                      "=" + suma("MOTOTALK", [("B", f"B{i}"), ("C", f"C{i}"), ("D", f"A{i}")])])
    ws = hoja(wb, "POR_PERSONA", ["Promotor", "Operador", "Tienda", "Comparte tienda con", "Ultima fecha operador",
                                  "Venta OPERADOR tienda (A)", "MOTOTALK del promotor mismo periodo (B)", "Diferencia B - A", "Dif %",
                                  "Mototalk promotor despues del cierre", "Mototalk promotor total al corte"], filas,
              [34, 11, 38, 30, 16, 14, 18, 14, 9, 16, 16], "D2")
    for row in ws.iter_rows(min_row=2, max_row=len(filas) + 1):
        row[4].number_format = "dd/mm/yyyy"; row[8].number_format = "0.0%"

    # DATOS (valores): la base de todas las formulas
    ws = hoja(wb, "DATOS", ["fuente", "operador", "tienda", "promotor", "fecha", "producto", "unidades", "comparable", "ultima_fecha_operador", "con_promotor"],
              [list(x) for x in d.itertuples(index=False)], [11, 11, 38, 34, 11, 34, 9, 26, 14, 12], "E2")
    for row in ws.iter_rows(min_row=2, max_row=n):
        row[4].number_format = "dd/mm/yyyy"; row[8].number_format = "dd/mm/yyyy"

    out = Path(a.salida) / f"Mototalk_vs_operador_{fc:%Y-%m-%d}.xlsx"
    try:
        wb.save(out)
    except PermissionError:
        out = Path(a.salida) / f"Mototalk_vs_operador_{fc:%Y-%m-%d}_{datetime.now():%H%M%S}.xlsx"
        wb.save(out)
    # resumen en consola (valores calculados aqui, iguales a las formulas)
    print(f"Reporte: {out} | corte {fc:%d/%m/%Y} | DATOS: {len(d):,} filas")
    res = []
    cp = d["con_promotor"] == "SI"
    for o in ops:
        A = float(op_rows[(op_rows["operador"] == o) & cp[op_rows.index]]["unidades"].sum())
        B = float(mt_rows[(mt_rows["operador"] == o) & (mt_rows["comparable"] == "SI") & cp[mt_rows.index]]["unidades"].sum())
        nt = int(tiendas[(tiendas["operador"] == o) & tiendas["con_prom"]].shape[0])
        res.append((o, nt, A, B, B - A, round((B - A) / A * 100, 1) if A else None))
    print("Solo tiendas con promotor:")
    print(pd.DataFrame(res, columns=["operador", "tiendas", "operador_A", "mototalk_B", "dif", "dif_%"]).to_string(index=False))
    print("Tiendas con promotor con mas diferencia:")
    print(tiendas[tiendas["con_prom"]].head(12)[["operador", "tienda", "unidades", "mt", "dif"]].rename(columns={"unidades": "operador_A", "mt": "mototalk_B"}).to_string(index=False))
    if a.abrir:
        os.startfile(out)


if __name__ == "__main__":
    main()
