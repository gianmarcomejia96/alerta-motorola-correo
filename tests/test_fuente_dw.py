"""Extraccion de MOTOTALK desde el DW: sin base de datos (la consulta es texto; el formato se prueba con un DataFrame)."""
import pandas as pd

from alerta import fuente_dw
from alerta.fuente_maqueta import clave_producto


def test_categoria_como_la_descarga_de_mototalk():
    # el nombre del producto lleva el canal al final; 'Product Category' de la descarga no
    assert fuente_dw.categoria("Moto G77 5G 8/256 Entel") == "Moto G77 5G 8/256"
    assert fuente_dw.categoria("Moto G56 5G 8/256 Resellers") == "Moto G56 5G 8/256"
    assert fuente_dw.categoria("Moto Razr 40 Ultra 5G 12/512 Movistar") == "Moto Razr 40 Ultra 5G 12/512"
    assert fuente_dw.categoria("Moto Others Retail") == "Moto Others"
    assert fuente_dw.categoria(None) == ""


def test_clave_producto_tolera_variantes_de_escritura():
    # mismo producto escrito distinto en el DW y en SEGMENTOS ('5G', 'GB', espacios, signos): debe cruzar igual
    assert clave_producto("Moto Razr 60 Ultra 5G 16/1TB") == clave_producto("Moto Razr 60 Ultra 16GB/1TB") == "MOTORAZR60ULTRA161TB"
    assert clave_producto("MOTO G15 128") == clave_producto("Moto G15 128")
    assert clave_producto("Moto G06 4/128") != clave_producto("Moto G06 4/256")  # la memoria si distingue


def test_consulta_filtra_por_estructura_no_por_nombres():
    sql = fuente_dw.consulta("2026-10-01", "2026-10-31")
    assert "project = N'Perú'" in sql
    assert "'Ventas Online', 'Ventas Retroactivas'" in sql
    assert "surveydate >= '2026-10-01'" in sql and "surveydate < '2026-11-01'" in sql  # fin inclusivo
    assert "GROUP BY surveyid, productid" in sql
    for tabla in ("employee", "occupation", "product", "brand", "pointOfSale", "posAddress", "region", "macroRegion"):
        assert f"GLO_MOTOROLA_DW.{tabla}" in sql


def test_ultimo_dia_cerrado_lo_decide_la_data_no_la_hora():
    dias = pd.date_range("2026-10-19", "2026-10-26")
    conteos = pd.Series([180, 190, 170, 160, 200, 190, 130, 175], index=dias)  # mediana previa ~180
    hoy = pd.Timestamp("2026-10-26")
    assert fuente_dw.ultimo_dia_cerrado(conteos, hoy) == hoy                                   # 21:30: hoy ya tiene volumen
    pocas = conteos.copy(); pocas[hoy] = 12
    assert fuente_dw.ultimo_dia_cerrado(pocas, hoy) == pd.Timestamp("2026-10-25")              # 9 am: hoy sigue en curso
    assert fuente_dw.ultimo_dia_cerrado(conteos, pd.Timestamp("2026-10-27")) == hoy            # sin data de hoy: ultimo dia
    assert fuente_dw.ultimo_dia_cerrado(conteos[:1], pd.Timestamp("2026-10-19")) == dias[0]   # sin historial: lo que hay
    assert fuente_dw.ultimo_dia_cerrado(pd.Series(dtype=float), hoy) is None


def _fila(**k):
    base = dict(surveyid=1, surveydate=pd.Timestamp("2026-10-01 11:42"), online=2, retro=None, employeeid=10,
                empleado="PEREZ GOMEZ JUAN CARLOS", puesto_id=551, puesto_ext=None, puesto="GRUPO DE PROMOTORES RETAIL",
                superior_id=20, superior="SUPERIOR X", productid=51106, producto_ext="5379", producto="Moto G77 5G 8/256 Entel",
                supercategoria="Moto G", origen="Propio", memoria="8/256", marca_id=None, marca=None, pointofsaleid=222425,
                pdv_ext=None, pdv="TOTTUS X", ciudad="AREQUIPA", estado="AREQUIPA", region_id=885, region="AREQUIPA",
                macro_id=47, macro="SUR", coordenadas="-16.41,-71.51", bandeira="ENTEL", rede="RETAIL", tipo_pdv="RETAIL",
                canal_pdv="CADENAS", centro_comercial=None)
    base.update(k)
    return base


def test_formato_mototalk_misma_estructura_que_la_descarga():
    m = fuente_dw.a_formato_mototalk(pd.DataFrame([_fila(), _fila(surveyid=1, productid=51106, online=5),  # duplicado
                                                    _fila(surveyid=2, empleado=None)]))                       # sin empleado
    assert list(m.columns) == fuente_dw.COLUMNAS and len(m) == 1
    f = m.iloc[0]
    assert f["Fecha de encuesta"] == "10-01-2026" and f["Día del mes"] == 1 and f["Mes"] == 10  # la maqueta usa RIGHT(fecha,4)
    assert f["Día de la semana"] == 5 and f["Semana del año"] == 40  # jueves 1/10/2026, como WEEKDAY/WEEKNUM de Excel
    assert f["Product Category"] == "Moto G77 5G 8/256" and f["Nombre de la marca"] == "Motorola"
    assert f["Bandeira"] == "ENTEL" and f["Ventas Online"] == 2 and pd.isna(f["Ventas Retroactivas"])
    assert f["Latitud del punto de venta"] == -16.41 and f["Longitud del punto de venta"] == -71.51
