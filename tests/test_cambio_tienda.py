import pandas as pd

from alerta.fuente_maqueta import pdvs_vigentes


def _mt(filas):
    return pd.DataFrame([(n, o, p, pd.Timestamp(f)) for n, o, p, f in filas], columns=["nombre", "operador", "pdv", "fecha"])


def test_cambio_de_tienda_saca_la_tienda_anterior():
    mt = _mt([("PETER", "ENTEL", "ANGAMOS", "2026-11-01"), ("PETER", "ENTEL", "PURUCHUCO", "2026-11-05"),
              ("PETER", "ENTEL", "PURUCHUCO", "2026-11-17")])
    pdvs, dejados = pdvs_vigentes(mt, {"PETER": [("ENTEL", "ANGAMOS"), ("ENTEL", "PURUCHUCO")]})
    assert pdvs["PETER"] == [("ENTEL", "PURUCHUCO")]
    assert dejados["PETER"] == ["ENTEL ANGAMOS (hasta 01/11)"]


def test_rotativo_que_alterna_no_cambia():
    mt = _mt([("ANA", "R", "A", "2026-11-02"), ("ANA", "R", "B", "2026-11-03"), ("ANA", "R", "A", "2026-11-10")])
    lista = [("R", "A"), ("R", "B")]
    pdvs, dejados = pdvs_vigentes(mt, {"ANA": lista})
    assert pdvs["ANA"] == lista and not dejados


def test_itinerante_con_4_o_mas_tiendas_no_cambia():
    mt = _mt([("NICK", "M", f"T{i}", f"2026-11-0{i + 1}") for i in range(5)])
    lista = [("M", f"T{i}") for i in range(5)]
    pdvs, dejados = pdvs_vigentes(mt, {"NICK": lista})
    assert pdvs["NICK"] == lista and not dejados
