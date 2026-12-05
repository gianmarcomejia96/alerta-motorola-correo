"""CORREO POR MICROSOFT GRAPH (nube, fase 3 del roadmap): el mismo HTML, asunto, CC y adjuntos que alerta/correo.py, pero sin
Outlook ni Windows. Sale desde un buzon del tenant propio (GRAPH_REMITENTE, p. ej. alertas@concatechperu.com, nombre
"Equipo Marco") con una app de Entra ID que tiene el permiso de aplicacion Mail.Send (guia: docs/NUBE_GRAPH.md).

Se activa con CORREO_MOTOR=graph; sin eso, alerta/correo.py sigue usando el Outlook del usuario. Dos formas de autorizar:
  a) App de Entra ID (administrador): GRAPH_TENANT_ID, GRAPH_CLIENT_ID, GRAPH_CLIENT_SECRET, GRAPH_REMITENTE (buzon compartido).
  b) Cuenta del usuario (token_graph.py, sin administrador): GRAPH_REFRESH_TOKEN + GRAPH_REMITENTE = su propio correo;
     la nube envia como el (mismo remitente que el Outlook de hoy) y lee los rebotes de su bandeja. Caduca ~90 dias.
Nunca se imprime el secreto ni el token.
"""
import base64
import os
import re
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

import requests

VARS = ("GRAPH_TENANT_ID", "GRAPH_CLIENT_ID", "GRAPH_CLIENT_SECRET", "GRAPH_REMITENTE")
VARS_USUARIO = ("GRAPH_REFRESH_TOKEN", "GRAPH_REMITENTE")
APP_PUBLICA = os.getenv("GRAPH_APP_PUBLICA", "14d82eec-204b-4c2f-b7e8-296a70dab67e")  # Microsoft Graph PowerShell (publica, preautorizada para Graph); misma que token_graph.py
SCOPES_USUARIO = ["Mail.Send", "Mail.Read", "User.Read"]
GRAPH = "https://graph.microsoft.com/v1.0"
_token = {"valor": "", "vence": 0.0}


def delegado():
    """True = autorizado con la cuenta del usuario (token_graph.py); False = app de Entra ID."""
    return bool(os.getenv("GRAPH_REFRESH_TOKEN", "").strip())


def faltan():
    return [v for v in (VARS_USUARIO if delegado() else VARS) if not os.getenv(v, "").strip()]


def _buzon():
    """Segmento de la URL: el buzon del usuario (me) o el buzon de la app."""
    return "me" if delegado() else f"users/{os.environ['GRAPH_REMITENTE'].strip()}"


def token():
    """Access token de aplicacion (client credentials), cacheado hasta un minuto antes de vencer."""
    if _token["valor"] and time.time() < _token["vence"] - 60:
        return _token["valor"]
    import msal
    if delegado():
        app = msal.PublicClientApplication(APP_PUBLICA, authority="https://login.microsoftonline.com/organizations")
        res = app.acquire_token_by_refresh_token(os.environ["GRAPH_REFRESH_TOKEN"], scopes=SCOPES_USUARIO)
        if "access_token" not in res:
            raise ConnectionError(f"GRAPH_REFRESH_TOKEN vencido o invalido ({res.get('error', '')}): correr token_graph.py de nuevo. {res.get('error_description', '')[:200]}")
        _token.update(valor=res["access_token"], vence=time.time() + int(res.get("expires_in", 3600)))
        return _token["valor"]
    app = msal.ConfidentialClientApplication(os.environ["GRAPH_CLIENT_ID"],
                                             authority=f"https://login.microsoftonline.com/{os.environ['GRAPH_TENANT_ID']}",
                                             client_credential=os.environ["GRAPH_CLIENT_SECRET"])
    res = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in res:
        raise ConnectionError(f"Graph sin token ({res.get('error', '')}): {res.get('error_description', '')[:200]}")
    _token.update(valor=res["access_token"], vence=time.time() + int(res.get("expires_in", 3600)))
    return _token["valor"]


def _cabeceras():
    return {"Authorization": f"Bearer {token()}", "Content-Type": "application/json"}


def destinatarios(texto):
    """'a@x.com; b@x.com' -> lista de recipients de Graph (acepta ; o ,)."""
    return [{"emailAddress": {"address": x.strip()}} for x in re.split(r"[;,]", texto or "") if x.strip()]


def mensaje(destino, asunto, cuerpo, cc="", adjunto=None):
    m = {"subject": asunto, "body": {"contentType": "HTML", "content": cuerpo}, "toRecipients": destinatarios(destino)}
    if cc:
        m["ccRecipients"] = destinatarios(cc)
    if adjunto and Path(adjunto).exists():
        m["attachments"] = [{"@odata.type": "#microsoft.graph.fileAttachment", "name": Path(adjunto).name,
                             "contentBytes": base64.b64encode(Path(adjunto).read_bytes()).decode("ascii")}]
    return m


def remitente():
    quien = os.getenv("GRAPH_REMITENTE", "").strip()
    return f"{quien} (cuenta del usuario, Graph)" if delegado() else f"Equipo Marco <{quien}>"


def verificar():
    """Problemas que impiden enviar (mismo contrato que correo.verificar)."""
    if faltan():
        return [f"Faltan variables para Graph: {', '.join(faltan())}"]
    try:
        token()
    except Exception as e:
        return [f"Graph no da token: {e}"]
    return []


def enviar(destino, asunto, cuerpo, cc="", adjunto=None):
    """POST /users/{remitente}/sendMail. Devuelve (estado, id, detalle) como correo.enviar / whatsapp.enviar."""
    error = ""
    for intento in range(3):
        try:
            r = requests.post(f"{GRAPH}/{_buzon()}/sendMail", headers=_cabeceras(),
                              json={"message": mensaje(destino, asunto, cuerpo, cc, adjunto), "saveToSentItems": True}, timeout=90)
            if r.status_code == 202:
                return "OK", "", ""
            error = f"HTTP {r.status_code}: {r.text[:300]}".replace("\n", " ")
            if r.status_code in (400, 403, 404):  # destinatario o permiso mal: reintentar no ayuda
                break
            if r.status_code == 429:
                time.sleep(int(r.headers.get("Retry-After", "10")))
        except Exception as e:
            error = str(e).replace("\n", " ")[:300]
            _token["valor"] = ""
        time.sleep(5 * (intento + 1))
    return "ERROR", "", error


def rebotes(desde=None, maximo=300):
    """Avisos de no entrega en la bandeja del remitente desde `desde`: lista de (hora local naive, asunto, cuerpo en texto)."""
    desde = desde or datetime.now() - timedelta(hours=3)
    if desde.tzinfo is None:
        desde = desde.astimezone()
    iso = desde.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    url = (f"{GRAPH}/{_buzon()}/mailFolders/inbox/messages?$filter=receivedDateTime ge {iso}"
           f"&$orderby=receivedDateTime desc&$top={min(maximo, 100)}&$select=subject,receivedDateTime,body")
    filas = []
    while url and len(filas) < maximo:
        r = requests.get(url, headers=_cabeceras(), timeout=60)
        if r.status_code != 200:
            break
        j = r.json()
        for it in j.get("value", []):
            asunto = it.get("subject") or ""
            if re.search(r"undeliverable|no se puede entregar|delivery.*fail|no entregado|mail delivery", asunto, re.I):
                hora = datetime.fromisoformat(it["receivedDateTime"].replace("Z", "+00:00")).astimezone().replace(tzinfo=None)
                filas.append((hora, asunto, re.sub(r"<[^>]+>", " ", (it.get("body") or {}).get("content", ""))[:4000]))
        url = j.get("@odata.nextLink")
    return filas
