"""30/11/2026: un cesado sin registros posteriores a su cese no es una inconsistencia; si registro despues, se muestra."""
from datetime import datetime

from alerta import bases_rrhh, cruce


def test_cesados_limpios(monkeypatch):
    monkeypatch.setattr(bases_rrhh, "cesados", lambda: {"ANTES", "DESPUES", "ILEGIBLE", "MISMO DIA"})
    monkeypatch.setattr(bases_rrhh, "talent", lambda: {str(i): {"nombre": n, "cese": "2026-10-29"} for i, n in
                                                       enumerate(("ANTES", "DESPUES", "ILEGIBLE", "MISMO DIA", "ACTIVO"))})
    fechas = {"ANTES": ["10-23-2026", datetime(2026, 10, 23)], "DESPUES": ["10-23-2026", "11-05-2026"],
              "ILEGIBLE": ["10-23-2026", None], "MISMO DIA": ["10-29-2026"], "ACTIVO": ["10-23-2026"]}
    assert cruce.cesados_limpios(fechas) == {"ANTES", "MISMO DIA"}
