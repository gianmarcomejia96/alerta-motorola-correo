"""Canal de CORREO: respaldo de WhatsApp con el MISMO calculo y el MISMO texto de la plantilla.

- Correos de los promotores: tabla employee del DW de Mototalk (id_promotor = "Id de empleado"). No se pega nada a mano.
- Remitente: el Outlook del usuario (cuenta corporativa de MARCO). Si TI entrega un buzon compartido con permiso
  "Enviar como", basta poner CORREO_DESDE=<buzon> en .env y sale con ese nombre, sin tocar codigo.
- Ritmo: una pausa entre correos (CORREO_PAUSA_SEG, por defecto 3 s) para no parecer una rafaga ante Exchange
  (limite de Exchange Online: 30 mensajes por minuto, 10,000 destinatarios por dia; la marcha blanca usa 50 por dia).

Variables .env: CORREO_DESDE (opcional), CORREO_ASUNTO (opcional), CORREO_PAUSA_SEG (3).
"""
import html
import os
from pathlib import Path
import re
import time

import pandas as pd

from alerta import whatsapp

ASUNTO = "Tu avance acumulado al {fecha} - Equipo Marco"
# Notas al pie del correo (redaccion corporativa pedida por el usuario el 29/10/2026). Solo en correo: la plantilla de
# WhatsApp es fija. Una nota por linea; CORREO_DISCLAIMER en .env las reemplaza.
DISCLAIMER = "|".join([
    "Este cálculo es un avance preliminar. Corresponde a la escala comisionaria de ventas, que representa el 85% de la "
    "comisión. El 15% correspondiente a training se incorpora al cierre del mes.",
    "Los avances diarios pueden variar. La información se valida entre lo reportado por el retail y lo registrado en "
    "Mototalk; si hay diferencias, el acumulado se ajusta tomando como válido la data del operador en primera instancia.",
])
_outlook = None


from alerta import rutas

CORREOS_CORREGIDOS = rutas.CORREOS


def motor():
    """outlook (laptop, por defecto), flow (nube: alerta/correo_flow.py, Power Automate del usuario) o graph (alerta/correo_graph.py).
    CORREO_MOTOR en .env o en el workflow."""
    return os.getenv("CORREO_MOTOR", "outlook").strip().lower()


def correos_corregidos(tipo):
    """Correos corregidos a mano (C:/dev/fuentes/correos.xlsx: tipo, id_promotor, nombre, correo). tipo=promotor -> {id: correo};
    tipo=responsable -> {NOMBRE: correo}. Mandan sobre el DW. Sin archivo -> {}."""
    if not CORREOS_CORREGIDOS.exists():
        return {}
    d = pd.read_excel(CORREOS_CORREGIDOS, dtype=str).fillna("")
    d = d[d["tipo"].str.strip().str.lower() == tipo].copy()
    # 23/11/2026: correo vacio + REBOTE reciente (<= 7 dias) = NO enviar (antes se descartaba la fila y salia el correo del DW)
    fecha = pd.to_datetime(d["nota"].str.extract(r"REBOTE (\d{2}/\d{2}/\d{4})")[0], format="%d/%m/%Y", errors="coerce")
    bloqueo = (d["correo"].str.strip() == "") & fecha.notna() & (fecha >= pd.Timestamp.now().normalize() - pd.Timedelta(days=7))
    d = d[d["correo"].str.contains("@") | bloqueo].copy()
    if "pausa_hasta" in d.columns:  # licencia u otra pausa: hasta esa fecha no se le envia (correo vacio = no enviar)
        pausa = pd.to_datetime(d["pausa_hasta"], errors="coerce")
        d.loc[pausa.notna() & (pausa > pd.Timestamp.now().normalize()), "correo"] = ""
    if tipo == "promotor":
        return {str(i).strip().split(".")[0]: c.strip().lower() for i, c in zip(d["id_promotor"], d["correo"]) if str(i).strip()}  # "" = pausado
    return {" ".join(n.upper().split()): c.strip().lower() for n, c in zip(d["nombre"], d["correo"]) if n.strip()}


def correos_dw(ids):
    """Serie id_promotor -> correo (minusculas) desde employee.email del DW. Sin correo o sin '@' -> NaN."""
    from alerta import fuente_dw
    ids = [int(i) for i in pd.Series(ids).dropna().unique()]
    if not ids:
        return pd.Series(dtype="object")
    cur = fuente_dw.conexion().cursor()
    filas = []
    for i in range(0, len(ids), 500):
        lote = ", ".join(str(x) for x in ids[i:i + 500])
        cur.execute(f"SELECT id, email, documentNumber FROM {fuente_dw.ESQUEMA}.employee WHERE id IN ({lote})")
        filas += [(r[0], r[1], r[2]) for r in cur.fetchall()]
    s = pd.Series({k: (v or "").strip().lower() for k, v, _ in filas})
    s = s.where(s.str.contains("@", regex=False), other=pd.NA)
    # 18/11/2026: sin correo en Mototalk -> base de RRHH (HC / nuevos ingresos) por DNI (employee.documentNumber)
    if s.isna().any():
        from alerta import bases_rrhh
        rrhh = bases_rrhh.leer()
        dni = {k: bases_rrhh._dni(d) for k, _, d in filas}
        for k in s[s.isna()].index:
            if rrhh.get(dni.get(k, "")):
                s[k] = rrhh[dni[k]]
    return s


def agregar_correos(r):
    """Columna 'correo' en el calculo (NaN si el DW no lo tiene) y 'correo_repetido'."""
    mapa = correos_dw(r["id_promotor"])
    r = r.copy()
    r["correo"] = r["id_promotor"].map(lambda i: mapa.get(int(i)) if pd.notna(i) else pd.NA)
    corr = correos_corregidos("promotor")  # C:/dev/fuentes/correos.xlsx manda sobre el DW (rebotes 30/10/2026)
    if corr:
        r["correo"] = [(corr[k] or None) if (k := (str(int(i)) if pd.notna(i) else "")) in corr else c for i, c in zip(r["id_promotor"], r["correo"])]
    r["correo"] = r["correo"].astype("object").where(r["correo"].notna(), None)
    r["correo_repetido"] = r["correo"].notna() & r["correo"].duplicated(keep=False)
    return r


def completos(r):
    """Con correo unico, promotor fijo y cuota > 0 (el telefono no importa en este canal)."""
    return r["correo"].notna() & ~r["correo_repetido"] & (r["motivo_exclusion"] == "")


def motivos(f):
    m = []
    if f["correo"] is None or pd.isna(f["correo"]):
        m.append("sin correo en el DW")
    if f["correo_repetido"]:
        m.append("correo repetido con otro promotor")
    if f["motivo_exclusion"]:
        m.append(f["motivo_exclusion"])
    return ", ".join(m)


def texto(fila, plantilla):
    """El mismo texto de la plantilla de WhatsApp (mockup.TEXTOS) con los valores ya formateados de whatsapp.payload."""
    from mockup import TEXTOS
    valores = [p["text"] for p in whatsapp.payload(fila, plantilla)["template"]["components"][0]["parameters"]]
    lineas = [re.sub(r"\{(\d+)\}", lambda m: valores[int(m.group(1)) - 1], l.replace("**", "")) for l in TEXTOS[plantilla]]
    return "\n".join(lineas)


def cuerpo_html(txt):
    """Una linea = un <br>. Outlook (motor de Word) ignora white-space:pre-line y mete sangrias; con <br> y margen 0
    el correo se ve igual que el mensaje de WhatsApp."""
    lineas = [html.escape(l.strip()) or "&nbsp;" for l in txt.splitlines()]
    estilo = "font-family:'Segoe UI',Arial,sans-serif;font-size:11pt;line-height:1.4;margin:0;padding:0;text-indent:0"
    nota = os.getenv("CORREO_DISCLAIMER", DISCLAIMER).strip()
    pie = (f"<ul style=\"{estilo};font-size:9pt;color:#666666;margin-top:14px;padding-left:18px\">"
           + "".join(f"<li style=\"margin-bottom:4px\">{html.escape(n.strip())}</li>" for n in nota.split("|") if n.strip())
           + "</ul>") if nota else ""
    return (f"<html><body style=\"margin:0;padding:12px 0 0 0\"><p style=\"{estilo}\">" + "<br>".join(lineas)
            + "</p>" + pie + "</body></html>")


def asunto(fc):
    return os.getenv("CORREO_ASUNTO", "").strip() or ASUNTO.format(fecha=f"{fc:%d/%m}")


def _app():
    global _outlook
    if _outlook is None:
        import win32com.client
        _outlook = win32com.client.Dispatch("Outlook.Application")
    return _outlook


def remitente():
    """Quien firma: CORREO_DESDE (buzon compartido, 'Enviar como') o la cuenta del Outlook."""
    if motor() == "flow":
        from alerta import correo_flow
        return correo_flow.remitente()
    if motor() == "graph":
        from alerta import correo_graph
        return correo_graph.remitente()
    desde = os.getenv("CORREO_DESDE", "").strip()
    if desde:
        return desde
    for intento in range(3):  # la primera llamada COM a veces da "Operacion anulada" mientras Outlook arranca
        try:
            cuenta = _app().Session.Accounts.Item(1)
            return f"{cuenta.DisplayName} <{cuenta.SmtpAddress}>"
        except Exception as e:  # Outlook cerrado o sin perfil
            error = e
            time.sleep(2)
    return f"(Outlook no responde: {error})"


def verificar():
    """Problemas que impiden enviar: Outlook sin perfil o sin conexion (o Graph sin variables/token)."""
    if motor() == "flow":
        from alerta import correo_flow
        return correo_flow.verificar()
    if motor() == "graph":
        from alerta import correo_graph
        return correo_graph.verificar()
    try:
        ns = _app().GetNamespace("MAPI")
        if ns.Offline:
            return ["Outlook esta en modo sin conexion"]
        if ns.Accounts.Count == 0:
            return ["Outlook no tiene ninguna cuenta configurada"]
    except Exception as e:
        return [f"No se pudo abrir Outlook: {e}"]
    return []


def enviar(destino, asunto_, cuerpo, cc="", adjunto=None):
    """Envia un correo por Outlook (cc opcional, usado por el resumen de equipo; adjunto = ruta de archivo opcional). Devuelve (estado, id, detalle) como whatsapp.enviar."""
    global _outlook
    if not str(destino or "").strip() or "@" not in str(destino):  # 02/11/2026: el resumen por coordinador salio sin destinatario (solo CC)
        return "ERROR", "", "sin destinatario principal: no se envia (revisar variables/secretos de destinatarios)"
    if motor() == "flow":
        from alerta import correo_flow
        return correo_flow.enviar(destino, asunto_, cuerpo, cc, adjunto)
    if motor() == "graph":
        from alerta import correo_graph
        return correo_graph.enviar(destino, asunto_, cuerpo, cc, adjunto)
    error = ""
    for intento in range(3):  # 30/10/2026: tras 142 envios Outlook se reinicio ("El servidor RPC no esta disponible"): se reconecta y reintenta
        try:
            m = _app().CreateItem(0)
            m.To = destino
            if cc:
                m.CC = cc
            m.Subject = asunto_
            m.HTMLBody = cuerpo
            if adjunto and Path(adjunto).exists():
                m.Attachments.Add(str(adjunto))
            desde = os.getenv("CORREO_DESDE", "").strip()
            if desde:
                m.SentOnBehalfOfName = desde
            m.Send()
            return "OK", "", ""
        except Exception as e:
            error = str(e).replace("\n", " ")[:300]
            _outlook = None  # proxima vuelta: nueva conexion a Outlook
            time.sleep(5 * (intento + 1))
    return "ERROR", "", error


def pausa():
    time.sleep(float(os.getenv("CORREO_PAUSA_SEG", "3") or 0))
