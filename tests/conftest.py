import pytest


@pytest.fixture(autouse=True)
def _sin_textos_de_los_lanzadores(monkeypatch):
    """Los .bat fijan "Por confirmar"; las pruebas parten sin eso para no depender de la consola."""
    for v in ("ALERTA_COMISION_TEXTO", "ALERTA_PROYECCION_TEXTO"):
        monkeypatch.delenv(v, raising=False)
    # La plantilla por defecto del flujo antiguo (--entrada) no debe depender del WA_TEMPLATE_NAME del .env
    # (el 29/10/2026 paso a avance_acumulado_v2, que es del flujo --maqueta y usa otras variables).
    monkeypatch.setenv("WA_TEMPLATE_NAME", "reporte_promotor_v2")
