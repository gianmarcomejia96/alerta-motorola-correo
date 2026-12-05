"""CORREO POR POWER AUTOMATE (nube, sin administrador): la nube no manda el correo directamente; se lo entrega a un flujo de
Power Automate del propio usuario ("Cuando se recibe una solicitud HTTP" -> "Enviar un correo electronico (V2)") y el flujo lo
envia desde SU cuenta de MARCO (gianmarcom@heymarco.com), el mismo remitente que hoy sale del Outlook. Guia: docs/NUBE_FLOW.md.

Por que: MARCO exige aprobacion del administrador para cualquier app que envie correo por Graph (31/10/2026, AADSTS65002 y
"Aprobacion necesaria" con Azure CLI, Office y Graph PowerShell). Power Automate usa la cuenta del usuario con un conector
estandar de Office, asi que no pide nada a TI.

Se activa con CORREO_MOTOR=flow. Variables: FLOW_URL (la URL del flujo, es un secreto: lleva la firma) y FLOW_REMITENTE
(el correo del usuario, solo para mostrar quien firma). No lee rebotes: eso sigue en la laptop (mantenimiento_correos.py).
"""
import base64
import os
import re
import time
from pathlib import Path

import requests

VARS = ("FLOW_URL", "FLOW_REMITENTE")


def faltan():
    return [v for v in VARS if not os.getenv(v, "").strip()]


def _lista(texto):
    """'a@x.com, b@x.com' -> 'a@x.com; b@x.com' (el conector de Outlook separa con ;)."""
    return "; ".join(x.strip() for x in re.split(r"[;,]", texto or "") if x.strip())


def carga(destino, asunto, cuerpo, cc="", adjunto=None):
    """JSON que recibe el flujo: para, cc, asunto, cuerpo (HTML) y adjuntos [{Name, ContentBytes}] (formato del conector)."""
    c = {"para": _lista(destino), "cc": _lista(cc), "asunto": asunto, "cuerpo": cuerpo, "adjuntos": []}
    if adjunto and Path(adjunto).exists():
        # objeto binario de Power Automate: con un string plano el flujo adjunta el texto base64 y el Excel no abre (23/11/2026)
        b64 = base64.b64encode(Path(adjunto).read_bytes()).decode("ascii")
        c["adjuntos"] = [{"Name": Path(adjunto).name, "ContentBytes": {"$content-type": "application/octet-stream", "$content": b64}}]
    return c


def remitente():
    return f"{os.getenv('FLOW_REMITENTE', '').strip()} (cuenta del usuario, Power Automate)"


def verificar():
    """Problemas que impiden enviar (mismo contrato que correo.verificar). No manda nada."""
    if faltan():
        return [f"Faltan variables para Power Automate: {', '.join(faltan())} (docs/NUBE_FLOW.md)"]
    url = os.environ["FLOW_URL"].strip()
    if not url.startswith("https://") or "sig=" not in url:
        return ["FLOW_URL no parece la URL del flujo (debe empezar con https:// y traer sig=)"]
    return []


def enviar(destino, asunto, cuerpo, cc="", adjunto=None):
    """POST al flujo. Devuelve (estado, id, detalle) como correo.enviar. 200/202 = el flujo recibio el correo y lo envia."""
    error = ""
    for intento in range(3):
        try:
            r = requests.post(os.environ["FLOW_URL"].strip(), json=carga(destino, asunto, cuerpo, cc, adjunto), timeout=120)
            if r.status_code in (200, 202):
                try:  # si el flujo tiene paso "Respuesta" con {"estado": "...", "detalle": "..."}, se respeta
                    j = r.json()
                    if isinstance(j, dict) and j.get("estado", "OK").upper() != "OK":
                        return "ERROR", "", str(j.get("detalle", ""))[:300]
                except ValueError:
                    pass
                return "OK", r.headers.get("x-ms-workflow-run-id", ""), ""
            error = f"HTTP {r.status_code}: {r.text[:300]}".replace("\n", " ")
            if r.status_code in (400, 401, 403, 404):  # URL o firma mal, o el flujo esta apagado: reintentar no ayuda
                break
            if r.status_code == 429:
                time.sleep(int(r.headers.get("Retry-After", "10")))
        except Exception as e:
            error = str(e).replace("\n", " ")[:300]
        time.sleep(5 * (intento + 1))
    return "ERROR", "", error
