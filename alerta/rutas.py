"""RUTAS del proyecto en un solo lugar (31/10/2026, fase 3 del roadmap nube, PLAN_NUBE.md).

Cada script toma de aqui sus carpetas. En la laptop siguen siendo las de siempre (C:/dev/...); en la nube (GitHub
Actions, Linux) viven dentro del repo en estado/ (rama nube-estado) y se fijan con variables de entorno:

  ALERTA_DATA      datos de trabajo, registros y logs      laptop C:/dev/_alerta_piloto   nube estado/data
  ALERTA_SALIDA    Excel de calculo, Control_calidad.xlsx  laptop C:/dev/salida_alerta    nube estado/salida
  ALERTA_FUENTES   maqueta, correos.xlsx, baja.xlsx        laptop C:/dev/fuentes          nube estado/fuentes
  ALERTA_MAQUETA   maqueta (FUENTES/Maqueta_alertas_motorola_v2.xlsx)
  ALERTA_CORREOS   correos corregidos (FUENTES/correos.xlsx)
  ALERTA_BAJA      lista de baja (FUENTES/baja.xlsx)
  ALERTA_MOTOTALK_PARQUET  si esta definida, MOTOTALK se lee de ese parquet y no de la hoja (nube: no hay Excel)
"""
import os
import sys
from pathlib import Path

from dotenv import load_dotenv

RAIZ = Path(__file__).resolve().parent.parent
load_dotenv(RAIZ / ".env")  # no pisa variables ya definidas (los .bat y los workflows mandan)
EN_WINDOWS = sys.platform == "win32"
EN_NUBE = os.getenv("NUBE", "").strip().upper() == "SI" or bool(os.getenv("GITHUB_ACTIONS"))


def _carpeta(variable, laptop, nube):
    v = os.getenv(variable, "").strip()
    return Path(v) if v else (Path(laptop) if EN_WINDOWS and not EN_NUBE else RAIZ / nube)


DATA = _carpeta("ALERTA_DATA", "C:/dev/_alerta_piloto", "estado/data")
SALIDA = _carpeta("ALERTA_SALIDA", "C:/dev/salida_alerta", "estado/salida")
FUENTES = _carpeta("ALERTA_FUENTES", "C:/dev/fuentes", "estado/fuentes")
MAQUETA = Path(os.getenv("ALERTA_MAQUETA", "").strip() or FUENTES / "Maqueta_alertas_motorola_v2.xlsx")
CORREOS = Path(os.getenv("ALERTA_CORREOS", "").strip() or FUENTES / "correos.xlsx")
BAJA = Path(os.getenv("ALERTA_BAJA", "").strip() or FUENTES / "baja.xlsx")
LOGS = DATA / "logs"
MOTOTALK_PARQUET = DATA / "raw" / "mototalk.parquet"

# Los scripts que se lanzan como subproceso (corrida.py -> main.py, actualizar_mototalk.py...) leen ALERTA_DATA/SALIDA/FUENTES
# del entorno: se dejan fijadas aqui para que todos usen las mismas carpetas (31/10/2026: en la nube el parquet caia en data/).
for _k, _v in (("ALERTA_DATA", DATA), ("ALERTA_SALIDA", SALIDA), ("ALERTA_FUENTES", FUENTES), ("ALERTA_MAQUETA", MAQUETA),
               ("ALERTA_CORREOS", CORREOS), ("ALERTA_BAJA", BAJA)):
    os.environ.setdefault(_k, str(_v))


def resumen():
    """Una linea por ruta, para los logs ("con que archivos corrio")."""
    pares = (("DATA", DATA), ("SALIDA", SALIDA), ("FUENTES", FUENTES), ("MAQUETA", MAQUETA), ("CORREOS", CORREOS),
             ("BAJA", BAJA), ("MOTOTALK", os.getenv("ALERTA_MOTOTALK_PARQUET", "") or "hoja de la maqueta"))
    return "\n".join(f"  {k:<10} {v}" for k, v in pares)
