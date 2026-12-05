"""SECRETOS Y VARIABLES DE LA NUBE: lee el .env de la laptop y los sube al repo privado con `gh` (nunca los imprime).

    python nube_secretos.py          # sube los secretos que existan en .env y crea las variables ENVIO_OK / NUBE_MODO si faltan
    python nube_secretos.py --ver    # solo dice cuales estan y cuales faltan

Secretos: FABRIC_* (token_dw.py), FLOW_* (docs/NUBE_FLOW.md), GRAPH_* (docs/NUBE_GRAPH.md), correos de destino. Variables (se cambian en GitHub en un clic):
ENVIO_OK = SI/NO (candado del envio diario en la nube) y NUBE_MODO = prueba/real (prueba = todo solo a CORREO_PRUEBA).
"""
import os
import subprocess
import sys
from pathlib import Path

from dotenv import dotenv_values

RAIZ = Path(__file__).resolve().parent
REPO = os.getenv("NUBE_REPO", "gianmarcomejia96/alerta-motorola-correo")
SECRETOS = ["FABRIC_SERVER", "FABRIC_DATABASE", "FABRIC_REFRESH_TOKEN", "GRAPH_TENANT_ID", "GRAPH_CLIENT_ID", "GRAPH_CLIENT_SECRET",
            "GRAPH_REMITENTE", "GRAPH_REFRESH_TOKEN", "FLOW_URL", "FLOW_REMITENTE", "CORREO_PRUEBA", "CORREO_EJECUTIVO_PARA", "CORREO_EJECUTIVO_CC", "CORREO_RESUMEN_CS_PARA",
            "CORREO_RESUMEN_CS_CC", "CORREO_UNIDADES_CC", "CORREO_CC_RESUMEN", "CORREO_DISCLAIMER"]
VARIABLES = {"ENVIO_OK": "SI", "NUBE_MODO": "prueba", "CORREO_MOTOR": "flow", "LUNES_EJECUTIVO": "SI", "LUNES_MOTOTALK_OPERADOR": "SI"}


def gh(*args, entrada=None):
    return subprocess.run(["gh"] + list(args), input=entrada, text=True, capture_output=True, encoding="utf-8", errors="replace")


def main():
    ver = "--ver" in sys.argv
    env = {k: (v or "").strip() for k, v in dotenv_values(RAIZ / ".env").items()}
    hay = [k for k in SECRETOS if env.get(k)]
    faltan = [k for k in SECRETOS if not env.get(k)]
    print(f"Repo: {REPO}\nEn .env: {', '.join(hay)}\nFaltan en .env (se suben cuando esten): {', '.join(faltan) or 'ninguno'}")
    if ver:
        return 0
    if gh("auth", "status").returncode != 0:
        sys.exit("gh no esta autenticado: correr `gh auth login` primero.")
    for k in hay:
        p = gh("secret", "set", k, "--repo", REPO, entrada=env[k])
        print(f"  secreto {k}: {'OK' if p.returncode == 0 else 'ERROR ' + p.stderr.strip()[:150]}")
    actuales = gh("variable", "list", "--repo", REPO).stdout
    for k, v in VARIABLES.items():
        if k in actuales:
            print(f"  variable {k}: ya existe (no se toca)")
            continue
        p = gh("variable", "set", k, "--repo", REPO, "--body", v)
        print(f"  variable {k}={v}: {'OK' if p.returncode == 0 else 'ERROR ' + p.stderr.strip()[:150]}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
