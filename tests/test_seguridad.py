"""pytest -q : barreras de envio y que el repo no tenga secretos."""
import re
from pathlib import Path

import pandas as pd
import pytest

from alerta import seguridad

RAIZ = Path(__file__).resolve().parent.parent


def calculo(n=3, comision=500.0):
    return pd.DataFrame({"id_promotor": [f"P{i:03}" for i in range(1, n + 1)],
                         "telefono": [f"5190000000{i}" for i in range(1, n + 1)],
                         "variable_soles": 1000.0, "comision": comision, "comision_proyectada": comision})


@pytest.fixture(autouse=True)
def entorno(monkeypatch):
    for v in ("ALERTA_MODO", "WA_NUMEROS_PRUEBA", "WA_MAX_ENVIOS"):
        monkeypatch.delenv(v, raising=False)
    return monkeypatch


def test_prueba_sin_lista_bloquea(entorno):
    assert any("WA_NUMEROS_PRUEBA" in b for b in seguridad.revisar(["51999999999"], calculo(1)))


def test_prueba_solo_numeros_permitidos(entorno):
    entorno.setenv("WA_NUMEROS_PRUEBA", "51999999999")
    assert seguridad.revisar(["51999999999"], calculo(1)) == []
    assert any("no estan" in b for b in seguridad.revisar(["51999999999", "51911111111"], calculo(2)))


def test_maximo_de_envios(entorno):
    entorno.setenv("WA_NUMEROS_PRUEBA", "51999999999")
    destinos = ["51999999999"] * 6  # --a-numero con --limite 6: supera el maximo de prueba (5)
    assert any("WA_MAX_ENVIOS" in b for b in seguridad.revisar(destinos, calculo(6)))


def test_produccion_respeta_maximo_y_formato(entorno):
    entorno.setenv("ALERTA_MODO", "produccion")
    entorno.setenv("WA_MAX_ENVIOS", "2")
    r = calculo(3)
    assert any("WA_MAX_ENVIOS" in b for b in seguridad.revisar(r["telefono"].tolist(), r))
    assert any("formato" in b for b in seguridad.revisar(["987654321"], calculo(1)))


def test_modo_invalido(entorno):
    entorno.setenv("ALERTA_MODO", "prod")
    assert seguridad.revisar([], calculo(1))[0].startswith("ALERTA_MODO")


def test_comision_fuera_de_rango_bloquea(entorno):
    entorno.setenv("WA_NUMEROS_PRUEBA", "51900000001")
    assert seguridad.revisar(["51900000001"], calculo(1, comision=1275.0)) == []  # maximo teorico de la escala
    assert any("fuera de rango" in b for b in seguridad.revisar(["51900000001"], calculo(1, comision=1300.0)))
    assert any("fuera de rango" in b for b in seguridad.revisar(["51900000001"], calculo(1, comision=float("nan"))))


def test_telefonos_repetidos_bloquean(entorno):
    entorno.setenv("ALERTA_MODO", "produccion")
    r = calculo(2)
    r["telefono"] = "51900000001"
    assert any("repetidos" in b for b in seguridad.revisar(r["telefono"].tolist(), r))


def test_repo_sin_tokens_ni_env():
    gitignore = (RAIZ / ".gitignore").read_text(encoding="utf-8").splitlines()
    assert ".env" in gitignore and "venv/" in gitignore
    token = re.compile(r"EAA[A-Za-z0-9]{40,}|gh[pousr]_[A-Za-z0-9]{30,}|\"private_key\"")
    excluir = {"venv", ".git", "data", "mockup", "__pycache__", ".pytest_cache", "_entrada", "entrada"}
    for f in RAIZ.rglob("*"):
        if f.is_file() and f.name != ".env" and not excluir & set(f.relative_to(RAIZ).parts) \
                and f.suffix in {".py", ".md", ".yml", ".yaml", ".csv", ".json", ".txt", ".example", ".ini"}:
            assert not token.search(f.read_text(encoding="utf-8", errors="ignore")), f"posible secreto en {f}"
