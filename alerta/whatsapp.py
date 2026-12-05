"""Envio de la plantilla aprobada por WhatsApp Cloud API (Meta)."""
import os
import time

import pandas as pd
import requests

# Columnas del calculo que llenan {{1}}, {{2}}, ... de cada plantilla aprobada en Meta (el orden importa)
PLANTILLAS = {
    "alerta_performance": ["nombre", "fecha_corte", "avance_total", "venta_total", "cuota_total",
                           "avance_foco", "segmentos_bajo_70", "tardanzas_mes", "share", "comision"],
    # FASE 1: plantilla APROBADA en Meta (id 1122905336791153). El texto no se puede cambiar: solo los valores.
    "reporte_promotor": ["nombre", "fecha_corte",
                         # SCORECARD
                         "avance_total", "venta_total", "cuota_total", "avance_foco", "segmentos_bajo_70",
                         # CALCULADORA
                         "venta_dia", "cuota_diaria_total", "alcance_dia", "dias_asistidos", "dias_programados",
                         "tardanzas_mes", "avance_proyectado", "comision_proyectada"],
    # FASE 2, LA QUE SE USA (22/10/2026): APROBADA en Meta (id 1608323880510102). Flujo semanal + tono humano.
    "reporte_promotor_v2": ["nombre", "fecha_corte",
                            "avance_total", "venta_total", "cuota_total", "avance_foco", "segmentos_bajo_70",
                            "venta_semana", "cuota_semana_total", "alcance_semana", "dias_asistidos_semana",
                            "dias_programados_semana", "tardanzas_mes", "avance_proyectado", "comision_proyectada"],
    # FASE 3, DIARIA (26/10/2026): tarjeta minimalista del dia de corte; sale cada mañana. Cierre fijo, igual para todos
    # (sin % ni "cumpliste": gerencia pidio no mostrar si llego a su cuota)
    "reporte_diario": ["nombre", "fecha_corte", "venta_dia", "premium_dia", "comision_proyectada"],
    # FASE 4 (27/10/2026): avance acumulado del mes desde Maqueta_alertas_motorola.xlsx (alerta/fuente_maqueta.py)
    "avance_acumulado": ["nombre_pila", "fecha_corte", "cuota_pdv", "vendidos_pdv", "cuota_premium", "vendido_premium",
                         "comision_acum_txt", "ratio_proy_gen", "ratio_proy_premium"],
}
# Variantes UTILITY de avance_acumulado (29/10/2026): mismas 9 variables, solo cambia el cierre
PLANTILLAS["avance_acumulado_v2"] = PLANTILLAS["avance_acumulado"]
PLANTILLAS["avance_acumulado_v3"] = PLANTILLAS["avance_acumulado"]


VARIABLES = PLANTILLAS["alerta_performance"]
PCT = {"avance_total", "avance_foco", "share", "alcance_dia", "alcance_semana", "avance_vs_ritmo", "avance_proyectado"}
SOLES = {"comision", "comision_proyectada"}
DECIMAL1 = {"cuota_diaria_total", "cuota_semana_total"}


def formatear(v, col):
    if v is None or (isinstance(v, float) and pd.isna(v)) or str(v).strip() == "":
        return "-"
    if isinstance(v, pd.Timestamp):
        return v.strftime("%d/%m")
    if col in PCT:
        return f"{float(v):.0%}"
    if col in SOLES:
        return f"S/ {float(v):,.2f}"
    if col in DECIMAL1:
        return f"{float(v):,.1f}"
    if isinstance(v, (int, float)) and float(v).is_integer():
        return f"{int(v):,}"
    return " ".join(str(v).split())  # sin saltos de linea ni espacios multiples (regla de Meta)


def payload(fila, plantilla=None):
    nombre = plantilla or os.getenv("WA_TEMPLATE_NAME", "alerta_performance")
    # hello_world existe solo en en_US; las plantillas propias son todas "es"
    idioma = os.getenv("WA_TEMPLATE_LANG", "en_US") if nombre == "hello_world" else "es"
    tpl = {"name": nombre, "language": {"code": idioma}}
    if nombre != "hello_world":
        if nombre not in PLANTILLAS:
            raise ValueError(f"Plantilla desconocida '{nombre}'. Opciones: hello_world, {', '.join(PLANTILLAS)}")
        # ALERTA_COMISION_TEXTO / ALERTA_PROYECCION_TEXTO (p. ej. "Por confirmar"): reemplazan ese dato para todos,
        # sin tocar el calculo
        ocultos = {c: os.getenv("ALERTA_COMISION_TEXTO", "").strip() for c in SOLES}
        ocultos["avance_proyectado"] = os.getenv("ALERTA_PROYECCION_TEXTO", "").strip()
        tpl["components"] = [{"type": "body", "parameters": [
            {"type": "text", "text": ocultos.get(c) or formatear(fila[c], c)} for c in PLANTILLAS[nombre]]}]
    return {"messaging_product": "whatsapp", "to": str(fila["telefono"]), "type": "template", "template": tpl}


def _base():
    return f"https://graph.facebook.com/{os.getenv('WA_API_VERSION', 'v23.0')}"


def _id(var):
    """WA_USAR_PROD=1: usa la cuenta de produccion (Concatech Peru) -> WA_PROD_PHONE_NUMBER_ID / WA_PROD_WABA_ID."""
    if os.getenv("WA_USAR_PROD", "").strip() == "1":
        var = var.replace("WA_", "WA_PROD_", 1)
    return os.getenv(var, "").strip()


def _cabecera():
    return {"Authorization": f"Bearer {os.environ['WA_TOKEN'].strip()}"}


def verificar(plantilla):
    """Chequeo previo al envio real (no envia nada): token, numero emisor y plantilla APROBADA. Devuelve lista de problemas."""
    problemas = []
    for var in ("WA_TOKEN", "WA_PHONE_NUMBER_ID"):
        if not (os.getenv(var, "").strip() if var == "WA_TOKEN" else _id(var)):
            problemas.append(f"falta {var} en .env (con WA_USAR_PROD=1: WA_PROD_...)")
    if problemas:
        return problemas
    try:
        r = requests.get(f"{_base()}/{_id('WA_PHONE_NUMBER_ID')}", headers=_cabecera(), timeout=30,
                         params={"fields": "display_phone_number,verified_name,quality_rating"})
        if not r.ok:
            e = r.json().get("error", {}) if r.content else {}
            return [f"token o WA_PHONE_NUMBER_ID no validos: {r.status_code} [{e.get('code')}] {e.get('message')}"]
        waba = _id("WA_WABA_ID")
        if not waba:
            return ["falta WA_WABA_ID en .env (para confirmar que la plantilla esta aprobada)"]
        t = requests.get(f"{_base()}/{waba}/message_templates", headers=_cabecera(), timeout=30,
                         params={"name": plantilla, "fields": "name,status,language"})
        estados = {x["language"]: x["status"] for x in t.json().get("data", []) if x.get("name") == plantilla} if t.ok else {}
        idioma = "en_US" if plantilla == "hello_world" else "es"
        if estados.get(idioma) != "APPROVED":
            problemas.append(f"la plantilla {plantilla} ({idioma}) no esta APROBADA en Meta (estado: {estados.get(idioma, 'no existe')})")
    except requests.RequestException as e:
        problemas.append(f"sin conexion con Meta: {e}")
    return problemas


def enviar(p):
    """Envia un mensaje. Reintenta solo cuando Meta seguro NO lo recibio (no hubo conexion, 429 o 5xx):
    tras un timeout de lectura no reintenta, porque Meta pudo haberlo entregado y se duplicaria."""
    url = f"{_base()}/{_id('WA_PHONE_NUMBER_ID')}/messages"
    error = ""
    for i in range(3):
        try:
            r = requests.post(url, headers=_cabecera(), json=p, timeout=(10, 30))
        except requests.ConnectionError as e:  # incluye ConnectTimeout: la solicitud no salio
            error = f"sin conexion: {e}"; time.sleep(2 * (i + 1)); continue
        except requests.Timeout as e:  # ReadTimeout: estado desconocido, no reintentar
            return "DUDOSO", "", f"sin respuesta de Meta (puede haberse entregado): {e}"
        except requests.RequestException as e:
            return "ERROR", "", str(e)
        if r.ok:
            return "OK", r.json()["messages"][0]["id"], ""
        try:
            e = r.json().get("error", {})
        except ValueError:
            e = {}
        error = f"{r.status_code} [{e.get('code')}] {e.get('message')} {e.get('error_data', {}).get('details', '')}"
        if r.status_code not in (429, 500, 502, 503):
            break
        time.sleep(2 * (i + 1))
    return "ERROR", "", error.strip()
