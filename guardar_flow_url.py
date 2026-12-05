"""Guarda en .env la URL del flujo de Power Automate (FLOW_URL) tomandola del PORTAPAPELES, sin mostrarla, y FLOW_REMITENTE.
Uso: en Power Automate, clic en el trigger -> copiar "HTTP POST URL" -> correr esto (docs/NUBE_FLOW.md).

    python guardar_flow_url.py                      # FLOW_REMITENTE = CORREO_PRUEBA del .env
    python guardar_flow_url.py --remitente x@y.com
"""
import os
import re
import subprocess
import sys
from pathlib import Path

from dotenv import load_dotenv

RAIZ = Path(__file__).resolve().parent
ENV = RAIZ / ".env"
load_dotenv(ENV)


def guardar_env(clave, valor):
    t = ENV.read_text(encoding="utf-8") if ENV.exists() else ""
    if re.search(rf"^{clave}=", t, flags=re.M):
        t = re.sub(rf"^{clave}=.*$", lambda m: f"{clave}={valor}", t, flags=re.M)
    else:
        t = t.rstrip("\n") + f"\n{clave}={valor}\n"
    ENV.write_text(t, encoding="utf-8")


def main():
    remitente = sys.argv[sys.argv.index("--remitente") + 1] if "--remitente" in sys.argv else os.getenv("CORREO_PRUEBA", "").strip()
    url = subprocess.run(["powershell", "-NoProfile", "-Command", "Get-Clipboard"], capture_output=True, text=True, encoding="utf-8").stdout.strip()
    if not url.startswith("https://") or "sig=" not in url:
        sys.exit("El portapapeles no tiene la URL del flujo (debe empezar con https:// y traer sig=). Copiala de nuevo del trigger.")
    guardar_env("FLOW_URL", url)
    guardar_env("FLOW_REMITENTE", remitente)
    host = re.sub(r"^https://([^/]+).*$", r"\1", url)
    print(f"GUARDADO en .env: FLOW_URL (host {host}, {len(url)} caracteres, no se muestra) y FLOW_REMITENTE={remitente}. Siguiente: prueba_flow.py", flush=True)


if __name__ == "__main__":
    main()
