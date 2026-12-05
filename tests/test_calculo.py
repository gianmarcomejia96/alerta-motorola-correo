"""pytest -q : dias habiles, ritmo diario, proyeccion y asistencia (llama a calculo.calcular directo, sin pipeline)."""
from pathlib import Path

import pandas as pd
import pytest

from alerta import calculo, contrato

EJ = Path(__file__).resolve().parent.parent / "ejemplo_entrada"


@pytest.fixture(scope="module")
def t():
    def unir(tabla, carpetas):
        dfs = [contrato.cargar_tabla(tabla, c / tabla)[0] for c in carpetas]
        return pd.concat([d for d in dfs if d is not None], ignore_index=True)
    diario, mensual = sorted((EJ / "diario").glob("*")), sorted((EJ / "mensual").glob("*"))
    return {"promotores": unir("promotores", [EJ / "maestros"]), "cuotas": unir("cuotas", mensual),
            "mensual": unir("mensual", mensual), "sell_out": unir("sell_out", diario), "workday": unir("workday", diario)}


def calc(t, fecha):
    return calculo.calcular(fecha, t["promotores"], t["cuotas"], t["sell_out"], t["workday"], t["mensual"]).set_index("id_promotor")


def test_dias_habiles_octubre_2026():
    # 27 dias lun-sab menos el feriado del 8/10 (Angamos) = 26; al 17/10: 17 dias - 2 domingos - 1 feriado = 14
    assert calculo.dias_habiles("2026-10-17") == (26, 14)
    assert calculo.dias_habiles("2026-10-01") == (26, 1)
    assert calculo.dias_habiles("2026-10-08")[1] == 6  # el feriado no suma


def test_comision_a_la_fecha_sin_cambios(t):
    r = calc(t, "2026-10-17")
    assert r.loc["P001", "comision"] == 806.67
    assert r.loc["P002", "comision"] == 1026.00
    assert r.loc["P003", "comision"] == 1085.00


def test_proyeccion_dia_1_es_venta_por_dias_habiles(t):
    r = calc(t, "2026-10-01")
    so = t["sell_out"].merge(calculo.MOD, on="modelo")
    so = so[(so["fecha"] == "2026-10-01") & so["id_promotor"].notna()]
    venta1 = so.groupby("id_promotor")["unidades"].sum().reindex(r.index).fillna(0)
    assert (r["venta_total_proyectada"] - venta1 * 26).abs().max() < 1e-9
    assert (r["venta_dia"] == venta1).all()  # dia 1: venta del dia = venta del mes


def test_proyeccion_misma_regla(t):
    r = calc(t, "2026-10-17")
    assert (r["venta_total_proyectada"] - r["venta_total"] / 14 * 26).abs().max() < 1e-9
    # proyectar multiplica las unidades por 26/14 > 1 y la regla es monotona: nunca puede bajar la comision
    assert (r["comision_proyectada"] >= r["comision"] - 0.01).all()


def test_semana():
    # 17/10/2026 es sabado: semana lun 12 - sab 17 = 6 habiles; 08/10 (jueves, feriado): lun 05 - jue 08 = 3
    assert calculo.semana("2026-10-17") == (pd.Timestamp("2026-10-12"), 6)
    assert calculo.semana("2026-10-08") == (pd.Timestamp("2026-10-05"), 3)
    # 01/10/2026 es jueves: la semana no sale del mes (la cuota es mensual)
    assert calculo.semana("2026-10-01") == (pd.Timestamp("2026-10-01"), 1)


def test_ritmo_semanal(t):
    r = calc(t, "2026-10-17")
    so = t["sell_out"].merge(calculo.MOD, on="modelo")
    so = so[(so["fecha"] >= "2026-10-12") & (so["fecha"] <= "2026-10-17") & (so["marca"] == "Motorola") & so["id_promotor"].notna()]
    venta = so.groupby("id_promotor")["unidades"].sum().reindex(r.index).fillna(0)
    assert (r["venta_semana"] == venta).all()
    assert (r["cuota_semana_total"] - r["cuota_diaria_total"] * 6).abs().max() < 1e-9
    assert (r["venta_semana"] <= r["venta_total"]).all()
    w = t["workday"][(t["workday"]["id_promotor"] == "P001") & (t["workday"]["fecha"] >= "2026-10-12")
                     & (t["workday"]["fecha"] <= "2026-10-17")]
    assert r.loc["P001", "dias_programados_semana"] == len(w)
    assert r.loc["P001", "dias_asistidos_semana"] == w["hora_marcacion"].notna().sum()
    assert (r["tardanzas_semana"] <= r["tardanzas_mes"]).all()


def test_ritmo_y_asistencia(t):
    r = calc(t, "2026-10-17")
    assert (r["cuota_diaria_total"] - r["cuota_total"] / 26).abs().max() < 1e-9
    assert (r["avance_vs_ritmo"] - r["venta_total"] / (r["cuota_diaria_total"] * 14)).abs().max() < 1e-9
    assert (r["faltas"] == r["dias_programados"] - r["dias_asistidos"]).all()
    assert (r["dias_asistidos"] <= r["dias_programados"]).all()
    w = t["workday"][t["workday"]["id_promotor"] == "P001"]
    assert r.loc["P001", "dias_programados"] == len(w)
    assert r.loc["P001", "dias_asistidos"] == w["hora_marcacion"].notna().sum()
