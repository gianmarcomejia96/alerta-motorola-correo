"""Calculo por promotor segun la Escala Comisionaria (replica la hoja CALCULO de la plantilla).

Ademas de la comision a la fecha calcula el ritmo (dias habiles, cuota diaria, venta del dia y de la semana),
la proyeccion a fin de mes (misma regla sobre unidades proyectadas) y la asistencia del WORKDAY.
"""
import json

import numpy as np
import pandas as pd
import yaml

from .contrato import RAIZ

P = yaml.safe_load(open(RAIZ / "config/parametros.yaml", encoding="utf-8"))
SEG = pd.read_csv(RAIZ / "config/segmentos.csv")
MOD = pd.read_csv(RAIZ / "config/modelos.csv")
FERIADOS = pd.to_datetime([f["fecha"] for f in json.load(
    open(RAIZ / P["feriados_archivo"], encoding="utf-8"))["feriados"]])


def _redondeo(x):  # .5 sube, como en Excel
    return np.floor(x + 0.5)


def dias_habiles(fecha_corte):
    """(dias_habiles_mes, dias_habiles_transcurridos): lunes a sabado menos feriados; transcurridos incluye la fecha de corte."""
    fc = pd.Timestamp(fecha_corte).normalize()
    if fc.year not in set(FERIADOS.year):
        raise ValueError(f"No hay feriados {fc.year} en {P['feriados_archivo']}: agregarlos antes de calcular.")
    dias = pd.date_range(fc.replace(day=1), fc + pd.offsets.MonthEnd(0))
    habiles = dias[(dias.dayofweek < 6) & ~dias.isin(FERIADOS)]
    return len(habiles), int((habiles <= fc).sum())


def semana(fecha_corte):
    """(inicio, dias_habiles_semana): de lunes a la fecha de corte, sin salir del mes (la cuota es mensual)."""
    fc = pd.Timestamp(fecha_corte).normalize()
    inicio = max(fc - pd.Timedelta(days=fc.dayofweek), fc.replace(day=1))
    dias = pd.date_range(inicio, fc)
    return inicio, int(((dias.dayofweek < 6) & ~dias.isin(FERIADOS)).sum())


def _regla_ventas(venta, cuota, r):
    """Puntos de ventas (slides 2-6) a partir de las unidades por segmento. Se usa igual para la venta real y la proyectada."""
    u = P["umbral_alcance"]
    peso = SEG.set_index("codigo")["peso"]
    tope = SEG.set_index("codigo")["tope"]
    foco = SEG.set_index("codigo")["foco"].eq("SI")

    alc = (venta / cuota.replace(0, np.nan)).fillna(0)
    avance_total = (venta.sum(axis=1) / cuota.sum(axis=1).replace(0, np.nan)).fillna(0)
    avance_foco = (venta.loc[:, foco].sum(axis=1) / cuota.loc[:, foco].sum(axis=1).replace(0, np.nan)).fillna(0)
    seg_pts = (alc.clip(upper=tope, axis=1) * peso).where(alc >= u, 0).sum(axis=1)
    pts_segmentos = seg_pts.where(avance_total >= u, 0)

    pts_comodin = pd.Series(0.0, index=r.index)
    for puesto, c in P["comodines"].items():  # solo cobertura FIJA
        gana = (r["cobertura"] == "FIJA") & (r["posicion_tienda"] == puesto) & (avance_foco >= c["foco_min"])
        pts_comodin = pts_comodin.mask(gana, c["resultado"] * P["peso_ventas"])

    return alc, pd.DataFrame({"avance_total": avance_total, "avance_foco": avance_foco, "pts_segmentos": pts_segmentos,
                              "pts_comodin": pts_comodin, "pts_ventas": np.maximum(pts_segmentos, pts_comodin)})


def calcular(fecha_corte, promotores, cuotas, sell_out, workday=None, mensual=None):
    fc = pd.Timestamp(fecha_corte).normalize()
    im = fc.replace(day=1)
    pr = promotores[promotores["activo"] == "SI"].copy()

    so = sell_out[(sell_out["fecha"] >= im) & (sell_out["fecha"] <= fc)].merge(MOD, on="modelo", how="left")
    cu = cuotas[cuotas["mes"] == im]

    venta = so.dropna(subset=["id_promotor", "codigo_segmento"]).pivot_table(
        index="id_promotor", columns="codigo_segmento", values="unidades", aggfunc="sum")
    cuota = cu.pivot_table(index="id_promotor", columns="codigo_segmento", values="cuota_unidades", aggfunc="sum")
    codes = SEG["codigo"].tolist()
    venta = venta.reindex(index=pr["id_promotor"], columns=codes).fillna(0)
    cuota = cuota.reindex(index=pr["id_promotor"], columns=codes).fillna(0)

    r = pr.set_index("id_promotor")[["nombre", "telefono", "id_tienda", "cobertura", "variable_soles"]].copy()
    if mensual is not None:
        m = mensual[mensual["mes"] == im].set_index("id_promotor")
        for c in ["posicion_tienda", "nota_training", "incidencias_mototalk", "memorandums"]:
            r[c] = m[c].reindex(r.index)
    else:
        r[["posicion_tienda", "nota_training", "incidencias_mototalk", "memorandums"]] = np.nan
    r = r.fillna({"incidencias_mototalk": 0, "memorandums": 0})

    r["cuota_total"] = cuota.sum(axis=1)
    r["venta_total"] = venta.sum(axis=1)
    alc, ventas = _regla_ventas(venta, cuota, r)
    r = r.join(ventas)

    t = P["training"]
    nota = _redondeo(r["nota_training"])
    r["pts_training"] = np.where(nota >= t["nota_full"], t["peso"],
                                 np.where(nota >= t["nota_min"], nota / 20 * t["peso"], 0.0))

    # Asistencia (WORKDAY): fila = dia programado; con marcacion = asistio; tardanza = marco tarde (> tolerancia)
    d = P["descuento"]
    if workday is not None:
        w = workday[(workday["fecha"] >= im) & (workday["fecha"] <= fc)].copy()
        w["asistio"] = w["hora_marcacion"].notna()
        w["tarde"] = (w["hora_marcacion"] - w["hora_programada"]).clip(lower=0) > d["tolerancia_min"]
        g = w.groupby("id_promotor")
        r["dias_programados"] = g.size().reindex(r.index).fillna(0).astype(int)
        r["dias_asistidos"] = g["asistio"].sum().reindex(r.index).fillna(0).astype(int)
        r["tardanzas_mes"] = g["tarde"].sum().reindex(r.index).fillna(0).astype(int)
        gs = w[w["fecha"] >= semana(fc)[0]].groupby("id_promotor")  # flujo semanal: lunes a la fecha de corte
        r["dias_programados_semana"] = gs.size().reindex(r.index).fillna(0).astype(int)
        r["dias_asistidos_semana"] = gs["asistio"].sum().reindex(r.index).fillna(0).astype(int)
        r["tardanzas_semana"] = gs["tarde"].sum().reindex(r.index).fillna(0).astype(int)
    else:
        r["dias_programados"] = r["dias_asistidos"] = r["tardanzas_mes"] = 0
        r["dias_programados_semana"] = r["dias_asistidos_semana"] = r["tardanzas_semana"] = 0
    r["faltas"] = r["dias_programados"] - r["dias_asistidos"]

    causal = (r["tardanzas_mes"] >= d["tardanzas"]) | (r["incidencias_mototalk"] >= d["mototalk"]) | \
             (r["memorandums"] >= d["memorandums"])
    r["descuento"] = np.where(causal, d["tasa"], 0.0)
    factor = r["variable_soles"] * (1 - r["descuento"])
    r["comision"] = ((r["pts_ventas"] + r["pts_training"]) * factor).round(2)

    # Ritmo diario
    dh_mes, dh_trans = dias_habiles(fc)
    r["dias_habiles_mes"], r["dias_habiles_transcurridos"] = dh_mes, dh_trans
    cuota_dia = cuota / dh_mes
    r["cuota_diaria_total"] = cuota_dia.sum(axis=1)
    hoy = so[(so["fecha"] == fc) & (so["marca"] == P["marca_propia"])].dropna(subset=["id_promotor", "codigo_segmento"])
    r["venta_dia"] = hoy.groupby("id_promotor")["unidades"].sum().reindex(r.index).fillna(0)
    r["alcance_dia"] = (r["venta_dia"] / r["cuota_diaria_total"].replace(0, np.nan)).fillna(0)
    # Ritmo semanal (flujo semanal): venta de lunes a la fecha de corte vs cuota diaria x dias habiles de esa semana
    ini_sem, dh_sem = semana(fc)
    r["inicio_semana"], r["dias_habiles_semana"] = ini_sem, dh_sem
    r["cuota_semana_total"] = r["cuota_diaria_total"] * dh_sem
    sem = so[(so["fecha"] >= ini_sem) & (so["marca"] == P["marca_propia"])].dropna(subset=["id_promotor", "codigo_segmento"])
    r["venta_semana"] = sem.groupby("id_promotor")["unidades"].sum().reindex(r.index).fillna(0)
    r["alcance_semana"] = (r["venta_semana"] / r["cuota_semana_total"].replace(0, np.nan)).fillna(0)
    ritmo = r["cuota_diaria_total"] * max(dh_trans, 1)
    r["avance_vs_ritmo"] = (r["venta_total"] / ritmo.replace(0, np.nan)).fillna(0)

    # Proyeccion a fin de mes: misma regla sobre unidades proyectadas; training, comodin (posicion) y descuento con datos actuales
    venta_proy = venta / max(dh_trans, 1) * dh_mes
    _, proy = _regla_ventas(venta_proy, cuota, r)
    r["venta_total_proyectada"] = venta_proy.sum(axis=1)
    r["avance_proyectado"] = proy["avance_total"]
    r["pts_ventas_proyectado"] = proy["pts_ventas"]
    r["comision_proyectada"] = ((proy["pts_ventas"] + r["pts_training"]) * factor).round(2)

    soles = so.groupby("id_tienda")["monto_soles"].sum()
    propia = so[so["marca"] == P["marca_propia"]].groupby("id_tienda")["monto_soles"].sum()
    r["share"] = r["id_tienda"].map((propia / soles.replace(0, np.nan)).fillna(0)).fillna(0)

    nombres = SEG.set_index("codigo")["segmento"]
    bajo = (cuota > 0) & (alc < P["umbral_alcance"])
    r["segmentos_bajo_70"] = bajo.apply(lambda f: ", ".join(nombres[f[f].index]) or "Ninguno", axis=1)
    r["fecha_corte"] = fc
    for c in codes:
        r[f"venta_{c}"], r[f"cuota_{c}"] = venta[c], cuota[c]
        r[f"alc_{c}"] = alc[c]
        r[f"cuota_dia_{c}"] = cuota_dia[c]
        r[f"venta_proy_{c}"] = venta_proy[c]
    return r.reset_index()
