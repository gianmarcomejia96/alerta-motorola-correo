import pandas as pd

from alerta import prorrateo


def test_factor():
    assert prorrateo.factor(None, "2026-10-28") == (31, 31, 1.0)
    assert prorrateo.factor("2026-09-15", "2026-10-28") == (31, 31, 1.0)      # ya existia: no prorratea
    assert prorrateo.factor("2026-10-01", "2026-10-28") == (31, 31, 1.0)      # alta el dia 1 = mes completo
    assert prorrateo.factor("2026-10-14", "2026-10-28") == (31, 18, round(18 / 31, 4))
    assert prorrateo.factor("2026-10-31", "2026-10-28") == (31, 1, round(1 / 31, 4))
    assert prorrateo.factor("2026-11-02", "2026-10-28") == (31, 31, 1.0)      # alta futura: no aplica


def test_aplicar_con_rastro():
    r = pd.DataFrame({"id_promotor": ["1", "2", "3"], "comision_acum": [310.0, 100.0, 50.0], "comision_acum_txt": ["310", "100", "50"]})
    jer = pd.DataFrame({"id_promotor": [1, 2], "alta": ["2026-10-14", "2024-01-01"]})
    out = prorrateo.aplicar(r, jer, "2026-10-28")
    assert out["factor_prorrateo"].tolist() == [round(18 / 31, 4), 1.0, 1.0]
    assert out["comision_sin_prorrateo"].tolist() == [310.0, 100.0, 50.0]
    assert out["comision_acum"].tolist() == [180.0, 100.0, 50.0]
    assert out["comision_acum_txt"].tolist() == ["180", "100", "50"]
    assert out["fecha_alta"].tolist() == ["2026-10-14", "2024-01-01", ""]
    assert "1 promotor(es)" in prorrateo.resumen(out) and "130.00" in prorrateo.resumen(out)
    sin = prorrateo.aplicar(r, None, "2026-10-28")
    assert sin["factor_prorrateo"].tolist() == [1.0, 1.0, 1.0]
