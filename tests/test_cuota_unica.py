"""30/11/2026: la cuota de una tienda con 2 promotores cuenta UNA vez; si algo no cuadra, hay error (el correo no sale)."""
import pandas as pd
import pytest

from alerta import cuota_unica as q


def _r(pdvs):
    r = pd.DataFrame({"pdvs": pdvs})
    r.attrs["cuota_detalle"] = pd.DataFrame({"id": ["ENTELA", "ENTELA", "CLAROB", "CLAROSIN"], "grupo": ["G47", "G06", "G47", "G47"],
                                             "cuota": [100.0, 50.0, 30.0, 999.0]})
    return r


def test_tienda_compartida_cuenta_una_vez():
    cu, op = q.por_tienda(_r(["ENTEL A", "ENTEL A", "ENTEL A | CLARO B"]))  # 3 promotores en A
    assert cu["cuota"].sum() == 180
    assert cu.groupby(cu["id"].map(op))["cuota"].sum().to_dict() == {"ENTEL": 150, "CLARO": 30}


def test_candados():
    hoja = _r([]).attrs["cuota_detalle"]
    ok = pd.Series([hoja["cuota"].sum()])
    q.validar(hoja, hoja, ok, ok)
    doble = pd.concat([hoja, hoja])
    with pytest.raises(q.CuotaNoCuadra):  # el error del 27/11
        q.validar(doble, hoja, ok * 2, ok * 2)
    with pytest.raises(q.CuotaNoCuadra):
        q.validar(doble.reset_index(drop=True), hoja, ok * 2, ok * 2)
    with pytest.raises(q.CuotaNoCuadra):
        q.validar(hoja, hoja, ok, ok - 10)    # cuota sin segmento
    with pytest.raises(q.CuotaNoCuadra):
        q.validar(hoja.iloc[:0], hoja, ok, ok)
