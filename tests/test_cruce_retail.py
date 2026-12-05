"""Regresion del cruce RETAIL (29/10/2026): la llave de CUOTA debe ser OPERADOR + PDV MOTOTALK, igual que el ID de
MOTOTALK (Bandeira + PDV). Con SUB-OPERADOR ("PLAZA VEA" + PDV) las 50 tiendas de cadenas quedaban sin cuota.
Corre sobre la maqueta real si esta en la ruta de siempre; si no, se omite."""
from pathlib import Path

import pytest

from alerta import fuente_maqueta

MAQUETA = Path(r"C:\dev\fuentes\Maqueta_alertas_motorola_v2.xlsx")


@pytest.fixture(scope="module")
def r():
    if not MAQUETA.exists():
        pytest.skip("maqueta real no disponible")
    _, r = fuente_maqueta.leer(str(MAQUETA))
    return r


def test_retail_cruza_con_cuota(r):
    retail = r[r["operador"] == "RETAIL"]
    assert len(retail) >= 40
    con_cuota = retail[retail["cuota_pdv"].fillna(0) > 0]
    assert len(con_cuota) >= 0.9 * len(retail), "la mayoria de retail debe tener cuota (llave OPERADOR + PDV)"


def test_operadores_siguen_cruzando(r):
    for op in ("CLARO", "ENTEL", "MOVISTAR"):
        d = r[r["operador"] == op]
        assert (d["cuota_pdv"].fillna(0) > 0).mean() >= 0.8, f"{op} perdio cuota con el cambio de llave"
