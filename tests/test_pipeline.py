"""pytest -q : valida la regla de comision contra los ejemplos de la escala y el contrato de datos."""
import os, subprocess, sys, shutil
from pathlib import Path
import pandas as pd

RAIZ = Path(__file__).resolve().parent.parent


def correr(entrada, data, *extra):
    """Corre en una carpeta de datos temporal: nunca toca el historico real (data/)."""
    env = {**os.environ, "ALERTA_DATA": str(data)}
    return subprocess.run([sys.executable, "main.py", "--entrada", str(entrada), "--fecha", "2026-10-17", "--dry-run", *extra],
                          cwd=RAIZ, capture_output=True, text=True, env=env)


def test_ejemplos_escala_comisionaria(tmp_path):
    r = correr(RAIZ / "ejemplo_entrada", tmp_path)
    assert r.returncode == 0, r.stdout + r.stderr
    g = pd.read_parquet(tmp_path / "gold/alerta/fecha=2026-10-17/data.parquet").set_index("id_promotor")
    assert g.loc["P001", "comision"] == 806.67   # Ejemplo 1: segmentos, 4.o lugar, training 18
    assert g.loc["P002", "comision"] == 1026.00  # Ejemplo 2: comodin 1.er lugar, 3 tardanzas
    assert g.loc["P003", "comision"] == 1085.00  # Ejemplo 3: topes 150%, training 14.4
    assert "P010" not in g.index                 # inactivo


def test_contrato_bloquea_envio(tmp_path):
    e = tmp_path / "entrada"
    shutil.copytree(RAIZ / "ejemplo_entrada", e)
    p = e / "maestros/promotores.csv"
    df = pd.read_csv(p, dtype=str); df.loc[0, "telefono"] = "987"; df.to_csv(p, index=False)
    r = correr(e, tmp_path / "data")
    assert r.returncode != 0 and "telefono" in r.stdout
