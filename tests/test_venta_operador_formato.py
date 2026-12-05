"""VENTA_OPERADOR llega como la pegue el operador: fecha real, texto o serial de Excel; cantidad numero o texto."""
import pandas as pd
from alerta.fuente_maqueta import cantidad_operador, fecha_operador


def test_fecha_serial_excel():
    assert fecha_operador(46297) == pd.Timestamp("2026-10-02")
    assert fecha_operador(46320.0) == pd.Timestamp("2026-10-25")


def test_fecha_real_y_texto():
    assert fecha_operador(pd.Timestamp("2026-10-04")) == pd.Timestamp("2026-10-04")
    assert fecha_operador("05/10/2026") == pd.Timestamp("2026-10-05")


def test_fecha_invalida():
    assert pd.isna(fecha_operador(None)) and pd.isna(fecha_operador(3)) and pd.isna(fecha_operador("x"))


def test_cantidad():
    assert cantidad_operador(2) == 2.0 and cantidad_operador(" 3 ") == 3.0 and cantidad_operador("1,5") == 1.5
    assert cantidad_operador(None) == 0.0 and cantidad_operador("abc") == 0.0 and cantidad_operador(float("nan")) == 0.0
