"""Mapa de la carga RETROACTIVA del DW de Mototalk (30/10/2026).

Hallazgo: el DW carga de madrugada y ademas corrige dias anteriores (el 28/10 paso de 190 a 192 encuestas al dia
siguiente; el 21/10 gano 8 encuestas 9 dias despues). Para que cada numero tenga rastro, cada extraccion compara la
hoja MOTOTALK nueva contra la extraccion anterior (raw/mototalk_historial) y registra, por dia y promotor, que
cambio hacia atras: encuestas y unidades antes/despues. El dia nuevo (posterior al corte anterior) no es retroactivo
y no se lista; solo cuenta como "dia nuevo" en el resumen.

Salida: ALERTA_DATA/logs/retroactivo_mototalk.csv (acumulado, una fila por extraccion x dia x promotor) y la hoja
RETRO_MOTOTALK de Resumen_mes_acumulado.xlsx (ultima extraccion). Nunca frena la corrida.
"""
from pathlib import Path

import pandas as pd

COL_ID, COL_NOMBRE, COL_PDV, COL_FECHA = "Id de empleado", "Nombre del empleado", "Nombre del punto de venta", "Fecha de encuesta"


def _prep(m):
    m = m.copy()
    m["fecha"] = pd.to_datetime(m[COL_FECHA], format="%m-%d-%Y", errors="coerce").dt.normalize()
    m["unid"] = pd.to_numeric(m["Ventas Online"], errors="coerce").fillna(0) + pd.to_numeric(m["Ventas Retroactivas"], errors="coerce").fillna(0)
    return m


def comparar(anterior, actual):
    """Filas (dia, promotor) cuyo conteo de encuestas o unidades cambio respecto de la extraccion anterior,
    solo para dias que YA existian en la anterior (<= su ultimo dia). Devuelve (detalle, resumen_por_dia)."""
    a, b = _prep(anterior), _prep(actual)
    corte_ant = a["fecha"].max()
    b_viejo = b[b["fecha"] <= corte_ant]
    llaves = [COL_ID, "fecha"]
    ga = a.groupby(llaves).agg(encuestas_antes=("unid", "size"), unid_antes=("unid", "sum"))
    gb = b_viejo.groupby(llaves).agg(encuestas_despues=("unid", "size"), unid_despues=("unid", "sum"))
    d = ga.join(gb, how="outer").fillna(0).reset_index()
    d = d[(d["encuestas_antes"] != d["encuestas_despues"]) | (d["unid_antes"] != d["unid_despues"])].copy()
    nombres = pd.concat([b[[COL_ID, COL_NOMBRE, COL_PDV]], a[[COL_ID, COL_NOMBRE, COL_PDV]]]).drop_duplicates(COL_ID).set_index(COL_ID)
    d["nombre"] = d[COL_ID].map(nombres[COL_NOMBRE])
    d["pdv"] = d[COL_ID].map(nombres[COL_PDV])
    d["dif_encuestas"] = d["encuestas_despues"] - d["encuestas_antes"]
    d["dif_unidades"] = d["unid_despues"] - d["unid_antes"]
    d["dias_despues_del_dia"] = (corte_ant - d["fecha"]).dt.days + 1
    d = d.rename(columns={COL_ID: "id_promotor", "fecha": "dia"}).sort_values(["dia", "dif_unidades"], ascending=[True, False])
    cols = ["dia", "id_promotor", "nombre", "pdv", "encuestas_antes", "encuestas_despues", "dif_encuestas", "unid_antes", "unid_despues", "dif_unidades", "dias_despues_del_dia"]
    detalle = d[cols].reset_index(drop=True)
    nuevos = b[b["fecha"] > corte_ant]
    por_dia = detalle.groupby("dia").agg(promotores=("id_promotor", "nunique"), dif_encuestas=("dif_encuestas", "sum"), dif_unidades=("dif_unidades", "sum")).reset_index()
    por_dia["tipo"] = "retroactivo"
    if len(nuevos):
        nd = nuevos.groupby("fecha").agg(promotores=(COL_ID, "nunique"), dif_encuestas=("unid", "size"), dif_unidades=("unid", "sum")).reset_index().rename(columns={"fecha": "dia"})
        nd["tipo"] = "dia nuevo"
        por_dia = pd.concat([por_dia, nd], ignore_index=True)
    return detalle, por_dia


def registrar(actual, data, hora):
    """Compara contra la extraccion anterior guardada en raw/mototalk_historial y anexa el resultado al CSV.
    Devuelve una linea de resumen para el log (o None si no hay extraccion anterior)."""
    hist = sorted((Path(data) / "raw" / "mototalk_historial").glob("mototalk_*.parquet"))
    hist = [h for h in hist if h.stem.replace("mototalk_", "") < hora.strftime("%Y%m%d_%H%M%S")]
    if not hist:
        return None
    anterior = pd.read_parquet(hist[-1])
    detalle, por_dia = comparar(anterior, actual)
    csv = Path(data) / "logs" / "retroactivo_mototalk.csv"
    csv.parent.mkdir(parents=True, exist_ok=True)
    out = detalle.copy()
    out.insert(0, "extraccion_anterior", hist[-1].stem.replace("mototalk_", ""))
    out.insert(0, "extraccion", hora.strftime("%Y-%m-%d %H:%M"))
    out["dia"] = out["dia"].dt.strftime("%Y-%m-%d")
    out.to_csv(csv, mode="a", index=False, header=not csv.exists(), encoding="utf-8")
    retro = por_dia[por_dia["tipo"] == "retroactivo"]
    partes = [f"{r.dia:%d/%m}: {int(r.dif_encuestas):+d} enc / {int(r.dif_unidades):+d} unid ({int(r.promotores)} prom.)" for r in retro.itertuples()]
    nuevo = por_dia[por_dia["tipo"] == "dia nuevo"]
    txt_nuevo = "; ".join(f"{r.dia:%d/%m}: {int(r.dif_encuestas)} enc / {int(r.dif_unidades)} unid" for r in nuevo.itertuples()) or "ninguno"
    return (f"Retroactivo vs extraccion {hist[-1].stem.replace('mototalk_', '')}: "
            + (" | ".join(partes) if partes else "sin cambios en dias anteriores") + f" | dia nuevo: {txt_nuevo} | detalle: {csv}")


def ultima_extraccion(data):
    """Filas de la ultima extraccion registrada en el CSV (para la hoja RETRO_MOTOTALK). DataFrame vacio si no hay."""
    csv = Path(data) / "logs" / "retroactivo_mototalk.csv"
    if not csv.exists():
        return pd.DataFrame()
    h = pd.read_csv(csv)
    if h.empty:
        return h
    return h[h["extraccion"] == h["extraccion"].max()].reset_index(drop=True)
