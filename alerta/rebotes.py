"""REBOTES: lee los avisos de "No se puede entregar" (ReportItem, Class 46) de la bandeja de entrada del Outlook del usuario
y devuelve una tabla hora | asunto | correo | motivo. Pedido 30/10/2026: "si hay algunos destinatarios que no se pudo me
pones el reporte". Los rebotes llegan minutos despues del envio: resumen_envio los lee al final de la corrida y los cruza
con el calculo por correo del promotor."""
import os
import re
from datetime import datetime, timedelta

import pandas as pd

MOTIVOS = ((r"mailbox is full|buz[oó]n.*lleno", "buzon lleno"), (r"no se encontr[oó]|couldn't be found|not found|doesn't exist|no existe", "correo no existe"),
           (r"rechaz|rejected|blocked|bloque", "rechazado por el servidor"))


def leer(desde=None, maximo=300):
    """Rebotes recibidos desde `desde` (por defecto ultimas 3 horas). Si Outlook no responde devuelve tabla vacia."""
    desde = desde or datetime.now() - timedelta(hours=3)
    filas = []
    if os.getenv("CORREO_MOTOR", "").strip().lower() == "flow":  # nube por Power Automate: no lee la bandeja (rebotes en la laptop)
        return pd.DataFrame(columns=["hora", "asunto", "correo", "motivo"])
    if os.getenv("CORREO_MOTOR", "").strip().lower() == "graph":  # nube: bandeja del buzon remitente por Graph
        try:
            from alerta import correo_graph
            for hora, asunto, cuerpo in correo_graph.rebotes(desde, maximo):
                filas.append(_fila(hora, asunto, cuerpo))
        except Exception:
            pass
        return pd.DataFrame(filas, columns=["hora", "asunto", "correo", "motivo"])
    try:
        import win32com.client
        items = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI").GetDefaultFolder(6).Items
        items.Sort("[ReceivedTime]", True)
        for i in range(1, min(items.Count, maximo) + 1):
            it = items.Item(i)
            try:
                if it.Class != 46:
                    continue
                hora = datetime(*it.CreationTime.timetuple()[:6])
                if hora < desde:
                    continue
                filas.append(_fila(hora, str(it.Subject), str(it.Body)[:4000]))
            except Exception:
                continue
    except Exception:
        pass
    return pd.DataFrame(filas, columns=["hora", "asunto", "correo", "motivo"])


def _fila(hora, asunto, cuerpo):
    correos = [m.lower().rstrip(".") for m in re.findall(r"[\w.+-]+@[\w-]+\.[\w.-]+", cuerpo)]
    correos = [m for m in dict.fromkeys(correos) if not any(x in m for x in ("postmaster", "microsoft", "outlook.com"))]
    motivo = next((m for pat, m in MOTIVOS if re.search(pat, cuerpo, re.I)), "no entregado")
    return (hora.strftime("%d/%m %H:%M"), asunto[:90], correos[0] if correos else "", motivo)


def cruzar(reb, r):
    """Rebotes de promotores (asunto del avance) cruzados por correo con el calculo r (columna correo)."""
    if not len(reb):
        return pd.DataFrame(columns=["nombre", "pdv", "correo", "motivo"])
    c = r.assign(c=r["correo"].astype(str).str.lower())
    m = reb.drop_duplicates("correo").merge(c[["c", "nombre", "pdv", "correo"]], left_on="correo", right_on="c", how="inner")
    return m[["nombre", "pdv", "correo_y", "motivo"]].rename(columns={"correo_y": "correo"}).drop_duplicates("correo")
