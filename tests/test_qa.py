import pandas as pd

from alerta import qa


def _mototalk():
    return pd.DataFrame([
        # duplicado: 99 retro el 18/10 y 99 online el 21/10, misma persona/PDV/producto
        ("10-18-2026", "CORDOVA X JUAN", "PLAZA VEA", "Moto G17", 0, 99),
        ("10-21-2026", "CORDOVA X JUAN", "PLAZA VEA", "Moto G17", 99, 0),
        # encuesta atipica (25) pero no duplicada
        ("10-15-2026", "POMIANO Y ZAIDA", "RIPLEY", "Edge 70", 25, 0),
        # normal
        ("10-16-2026", "PEREZ Z ANA", "TOTTUS", "Moto G06", 2, 0),
        ("10-17-2026", "PEREZ Z ANA", "TOTTUS", "Moto G06", 1, 1),
        # fecha posterior al corte
        ("10-30-2026", "PEREZ Z ANA", "TOTTUS", "Moto G06", 1, 0),
    ], columns=["fecha", "promotor", "pdv", "producto", "online", "retro"])


def test_revisar_detecta_duplicado_dia_encuesta_y_fecha():
    q = qa.revisar(_mototalk(), fc="2026-10-28")
    controles = q.groupby("Control")["Promotor"].apply(set).to_dict()
    assert controles["DUPLICADO_RETRO_ONLINE"] == {"CORDOVA X JUAN"}
    assert controles["DIA_ATIPICO"] == {"CORDOVA X JUAN"}
    assert controles["ENCUESTA_ATIPICA"] == {"CORDOVA X JUAN", "POMIANO Y ZAIDA"}
    assert controles["FECHA_FUERA_DE_RANGO"] == {"PEREZ Z ANA"}
    assert q["Nivel"].iloc[0] == "ALTO" and set(q["Nivel"]) == {"ALTO", "MEDIO"}
    detalle = q[q["Control"] == "DUPLICADO_RETRO_ONLINE"]["Detalle"].iloc[0]
    assert "99 retroactivas el 18/10/2026 y 99 online el 21/10/2026" in detalle


def test_sin_hallazgos_y_marcar():
    limpio = _mototalk().iloc[3:5]
    q = qa.revisar(limpio, fc="2026-10-28")
    assert q.empty and qa.resumen(q) == "QA: sin hallazgos"
    a = pd.DataFrame({"nombre": ["Cordova  X Juan", "PEREZ Z ANA"]})
    qa.marcar(a, qa.revisar(_mototalk(), fc="2026-10-28"))
    assert a["alerta_qa"].tolist()[0] == "DIA_ATIPICO, DUPLICADO_RETRO_ONLINE, ENCUESTA_ATIPICA"
    assert a["alerta_qa"].tolist()[1] == "FECHA_FUERA_DE_RANGO"
    qa.marcar(a, q)
    assert a["alerta_qa"].tolist() == ["", ""]
