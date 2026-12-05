"""Hoja MOTOTALK desde el Data Warehouse de Mototalk (Microsoft Fabric), sin pegar nada a mano.

Reproduce exactamente la descarga "Ventas" de Mototalk que se pegaba en la hoja MOTOTALK de la maqueta: una fila por
encuesta y producto, con Ventas Online y Ventas Retroactivas. El filtro es estructural (no depende de nombres):
  1. project = Perú            2. preguntas 'Ventas Online' / 'Ventas Retroactivas'            3. fechas del mes
Quién recibe mensaje lo decide despues el pipeline (CUOTA, TELEFONOS, lista de marcha blanca), igual que hoy.

Tablas (esquema GLO_MOTOROLA_DW): surveys (respuestas) + employee/occupation + product/brand + pointOfSale/posAddress/
region/macroRegion, cruzadas por ID. Credenciales: FABRIC_SERVER, FABRIC_DATABASE y FABRIC_AUTH en .env (login con la
cuenta Microsoft de Windows; nada se guarda en archivos).
"""
import os
import re
import shutil
from datetime import datetime
from pathlib import Path

import pandas as pd

ESQUEMA = "GLO_MOTOROLA_DW"
PREGUNTAS = ("Ventas Online", "Ventas Retroactivas")
PROYECTO = "Perú"
# Columnas de la descarga de Mototalk, en el orden de la hoja MOTOTALK (A..AU); despues vienen las formulas de la maqueta
COLUMNAS = ["Id de encuesta", "Fecha de encuesta", "Tiempo de encuesta", "Día de la semana", "Día del mes",
            "Semana del mes", "Semana del año", "Mes", "Id de empleado", "Nombre del empleado",
            "Id del puesto del empleado", "Id externo del puesto del empleado", "Nombre del puesto del empleado",
            "Id del superior del empleado", "Nombre del superior del empleado", "Id del producto",
            "Id externo del producto", "Nombre del producto", "Puntos en las metas del produto",
            "Id categoría de producto", "Nombre categoría de producto", "Supercategory", "Product Category", "Origin",
            "Memoria/Capacidad", "Id de la marca", "Nombre de la marca", "Id del punto de venta",
            "Id externo del punto de venta", "Nombre del punto de venta", "Ciudad del punto de venta",
            "Estado del punto de venta", "Id de la región del punto de venta", "Nombre de la región del punto de venta",
            "Id de la macroregión del punto de venta", "Nombre de la macroregión del punto de venta",
            "Latitud del punto de venta", "Longitud del punto de venta", "Bandeira", "Rede", "Tipo do PDV",
            "Perfil do PDV", "Canal do PDV", "Centro Comercial", "Franquicia", "Ventas Online", "Ventas Retroactivas"]
CANALES = r"\s+(Movistar|Entel|Claro|Bitel|Resellers?|Retail)\s*$"


def categoria(nombre_producto):
    """'Product Category' como en la descarga de Mototalk: el nombre del producto sin el canal al final.
    (El maestro del DW cambio el formato de su columna Product Category el 22/10/2026; la descarga conserva el viejo,
    que es el que cruza con la hoja SEGMENTOS.)"""
    return re.sub(CANALES, "", str(nombre_producto or ""), flags=re.IGNORECASE).strip()


def consulta(inicio, fin):
    """SQL de la extraccion: una fila por encuesta y producto, con las dos preguntas de venta como columnas."""
    ini, fin = pd.Timestamp(inicio).strftime("%Y-%m-%d"), (pd.Timestamp(fin) + pd.Timedelta(days=1)).strftime("%Y-%m-%d")
    preguntas = ", ".join(f"'{p}'" for p in PREGUNTAS)
    return f"""
WITH v AS (
  SELECT surveyid, productid, pointofsaleid, employeeid, MIN(surveydate) AS surveydate,
         SUM(CASE WHEN questionname = '{PREGUNTAS[0]}' THEN TRY_CAST(answers AS float) END) AS online,
         SUM(CASE WHEN questionname = '{PREGUNTAS[1]}' THEN TRY_CAST(answers AS float) END) AS retro
  FROM {ESQUEMA}.surveys
  WHERE project = N'{PROYECTO}' AND questionname IN ({preguntas})
    AND surveydate >= '{ini}' AND surveydate < '{fin}'
  GROUP BY surveyid, productid, pointofsaleid, employeeid)
SELECT v.surveyid, v.surveydate, v.online, v.retro,
       v.employeeid, e.name AS empleado, e.occupationId AS puesto_id, o.externalId AS puesto_ext, o.name AS puesto,
       e.parentId AS superior_id, sup.name AS superior,
       v.productid, p.externalId AS producto_ext, p.name AS producto, p.Supercategory AS supercategoria,
       p.Origin AS origen, p.[Memoria/Capacidad] AS memoria, p.brandId AS marca_id, b.name AS marca,
       v.pointofsaleid, s.externalId AS pdv_ext, s.name AS pdv, a.city AS ciudad, a.state AS estado,
       s.regionId AS region_id, r.name AS region, r.macroRegionId AS macro_id, mr.name AS macro,
       a.coordinates AS coordenadas, s.Bandeira AS bandeira, s.Rede AS rede, s.[Tipo do PDV] AS tipo_pdv,
       s.[Canal do PDV] AS canal_pdv, s.[Centro Comercial] AS centro_comercial
FROM v
LEFT JOIN {ESQUEMA}.employee e ON e.id = v.employeeid
LEFT JOIN {ESQUEMA}.occupation o ON o.id = e.occupationId
LEFT JOIN {ESQUEMA}.employee sup ON sup.id = e.parentId
LEFT JOIN {ESQUEMA}.product p ON p.id = v.productid
LEFT JOIN {ESQUEMA}.brand b ON b.id = p.brandId
LEFT JOIN {ESQUEMA}.pointOfSale s ON s.id = v.pointofsaleid
LEFT JOIN {ESQUEMA}.posAddress a ON a.id = s.addressId
LEFT JOIN {ESQUEMA}.region r ON r.id = s.regionId
LEFT JOIN {ESQUEMA}.macroRegion mr ON mr.id = r.macroRegionId
ORDER BY v.surveydate, v.surveyid, v.productid"""


def consulta_conteo(inicio, fin):
    """Encuestas de venta por dia (para saber hasta que dia la data esta cerrada)."""
    ini, fin = pd.Timestamp(inicio).strftime("%Y-%m-%d"), (pd.Timestamp(fin) + pd.Timedelta(days=1)).strftime("%Y-%m-%d")
    preguntas = ", ".join(f"'{p}'" for p in PREGUNTAS)
    return f"""SELECT CAST(surveydate AS date) AS dia, COUNT(DISTINCT surveyid) AS encuestas
FROM {ESQUEMA}.surveys
WHERE project = N'{PROYECTO}' AND questionname IN ({preguntas}) AND surveydate >= '{ini}' AND surveydate < '{fin}'
GROUP BY CAST(surveydate AS date) ORDER BY 1"""


def ultimo_dia_cerrado(conteos, hoy, minimo=0.3):
    """Hasta que dia tomar la venta, mirando solo la data: el ultimo dia con encuestas. Si ese dia es hoy, cuenta solo
    cuando su volumen ya alcanza `minimo` de la mediana de los 7 dias previos; si no, el dia sigue en curso (p. ej. una
    corrida recuperada a la manana siguiente) y se toma el ultimo dia anterior con data. None si no hay data."""
    conteos = pd.Series(conteos).dropna().sort_index()
    if conteos.empty:
        return None
    hoy, ultimo = pd.Timestamp(hoy).normalize(), pd.Timestamp(conteos.index.max()).normalize()
    if ultimo < hoy:
        return ultimo
    previos = conteos[[pd.Timestamp(d) < hoy for d in conteos.index]].tail(7)
    if previos.empty or conteos.iloc[-1] >= minimo * previos.median():
        return ultimo
    return pd.Timestamp(previos.index.max()).normalize()


def conexion():
    import pyodbc  # solo aqui: las pruebas y la CI no necesitan el driver ODBC
    faltan = [v for v in ("FABRIC_SERVER", "FABRIC_DATABASE") if not os.getenv(v)]
    if faltan:
        raise ValueError(f"Faltan en .env: {faltan}")
    if os.getenv("FABRIC_REFRESH_TOKEN"):  # nube (31/10/2026): token del usuario renovado con MSAL, sin login de Windows (token_dw.py)
        return _conexion_token(pyodbc)
    cadena = (f"Driver={{ODBC Driver 18 for SQL Server}};Server={os.environ['FABRIC_SERVER']};"
              f"Database={os.environ['FABRIC_DATABASE']};Authentication={os.getenv('FABRIC_AUTH', 'ActiveDirectoryIntegrated')};"
              f"Encrypt=yes;TrustServerCertificate=no;Connection Timeout=60;")
    if os.getenv("FABRIC_UID"):  # usuario de servicio (Entra ID), si algun dia se corre sin sesion de Windows
        cadena += f"UID={os.environ['FABRIC_UID']};PWD={os.environ.get('FABRIC_PWD', '')};"
    return pyodbc.connect(cadena, timeout=120)


def _conexion_token(pyodbc):
    """Access token a partir de FABRIC_REFRESH_TOKEN (app publica de Azure CLI, scope database.windows.net)."""
    import struct
    import msal
    app = msal.PublicClientApplication("04b07795-8ddb-461a-bbee-02f9e1bf7b46", authority="https://login.microsoftonline.com/organizations")
    res = app.acquire_token_by_refresh_token(os.environ["FABRIC_REFRESH_TOKEN"], scopes=["https://database.windows.net//.default"])
    if "access_token" not in res:
        raise ConnectionError(f"FABRIC_REFRESH_TOKEN vencido o invalido ({res.get('error', '')}): correr token_dw.py de nuevo. {res.get('error_description', '')[:200]}")
    tok = res["access_token"].encode("utf-16-le")
    cadena = (f"Driver={{ODBC Driver 18 for SQL Server}};Server={os.environ['FABRIC_SERVER']};"
              f"Database={os.environ['FABRIC_DATABASE']};Encrypt=yes;TrustServerCertificate=no;Connection Timeout=60;")
    return pyodbc.connect(cadena, attrs_before={1256: struct.pack(f"<I{len(tok)}s", len(tok), tok)}, timeout=120)


def _leer(cn, sql):
    cur = cn.cursor().execute(sql)
    return pd.DataFrame.from_records(cur.fetchall(), columns=[c[0] for c in cur.description])


def conteos(cn, inicio, fin):
    """Serie fecha -> encuestas de venta, para decidir el ultimo dia cerrado."""
    c = _leer(cn, consulta_conteo(inicio, fin))
    return pd.Series(c["encuestas"].values, index=pd.to_datetime(c["dia"])) if len(c) else pd.Series(dtype=float)


def extraer(inicio, fin, cn=None):
    """Descarga el periodo del DW y devuelve la tabla en el formato de la hoja MOTOTALK (COLUMNAS)."""
    if cn is not None:
        return a_formato_mototalk(_leer(cn, consulta(inicio, fin)))
    with conexion() as cn:
        return a_formato_mototalk(_leer(cn, consulta(inicio, fin)))


def _coord(c, k):
    try:
        return float(str(c).split(",")[k])
    except (ValueError, IndexError, AttributeError):
        return None


def a_formato_mototalk(d):
    """Pasa el resultado de la consulta a las 47 columnas de la descarga de Mototalk (mismos nombres y formatos)."""
    f = pd.to_datetime(d["surveydate"])
    num = lambda s: pd.to_numeric(s, errors="coerce")
    m = pd.DataFrame({
        "Id de encuesta": d["surveyid"].astype(int),
        "Fecha de encuesta": f.dt.strftime("%m-%d-%Y"),  # texto, como la descarga (la maqueta usa RIGHT(fecha, 4))
        "Tiempo de encuesta": f.dt.strftime("%H:%M"),
        "Día de la semana": (f.dt.dayofweek + 1) % 7 + 1,  # como WEEKDAY de Excel: domingo = 1
        "Día del mes": f.dt.day,
        "Semana del mes": (f.dt.day + (f.dt.normalize() - pd.to_timedelta(f.dt.day - 1, "D")).dt.dayofweek + 1 - 1) // 7 + 1,
        "Semana del año": f.dt.isocalendar().week.astype(int),
        "Mes": f.dt.month,
        "Id de empleado": d["employeeid"].astype(int),
        "Nombre del empleado": d["empleado"],
        "Id del puesto del empleado": num(d["puesto_id"]),
        "Id externo del puesto del empleado": d["puesto_ext"],
        "Nombre del puesto del empleado": d["puesto"],
        "Id del superior del empleado": num(d["superior_id"]),
        "Nombre del superior del empleado": d["superior"],
        "Id del producto": d["productid"].astype(int),
        "Id externo del producto": 0,
        "Nombre del producto": d["producto"],
        "Puntos en las metas del produto": 1,
        "Id categoría de producto": num(d["producto_ext"]),
        "Nombre categoría de producto": "Smartphones",
        "Supercategory": d["supercategoria"],
        "Product Category": d["producto"].map(categoria),
        "Origin": d["origen"],
        "Memoria/Capacidad": d["memoria"],
        "Id de la marca": num(d["marca_id"]),
        "Nombre de la marca": d["marca"].fillna("Motorola"),
        "Id del punto de venta": d["pointofsaleid"].astype(int),
        "Id externo del punto de venta": num(d["pdv_ext"]).fillna(0),
        "Nombre del punto de venta": d["pdv"],
        "Ciudad del punto de venta": d["ciudad"],
        "Estado del punto de venta": d["estado"],
        "Id de la región del punto de venta": num(d["region_id"]),
        "Nombre de la región del punto de venta": d["region"],
        "Id de la macroregión del punto de venta": num(d["macro_id"]),
        "Nombre de la macroregión del punto de venta": d["macro"],
        "Latitud del punto de venta": d["coordenadas"].map(lambda c: _coord(c, 0)),
        "Longitud del punto de venta": d["coordenadas"].map(lambda c: _coord(c, 1)),
        "Bandeira": d["bandeira"], "Rede": d["rede"], "Tipo do PDV": d["tipo_pdv"], "Perfil do PDV": "FISICO",
        "Canal do PDV": d["canal_pdv"], "Centro Comercial": d["centro_comercial"], "Franquicia": None,
        "Ventas Online": num(d["online"]), "Ventas Retroactivas": num(d["retro"]),
    })
    m = m[COLUMNAS]
    m = m[m["Nombre del empleado"].notna()]  # limpieza: sin empleado no hay a quien atribuir la venta
    return m.drop_duplicates(["Id de encuesta", "Id del producto"]).reset_index(drop=True)


def respaldar(ruta, carpeta=None, conservar=10):
    """Copia de la maqueta antes de tocarla (se conservan las ultimas `conservar`)."""
    ruta = Path(ruta)
    carpeta = Path(carpeta or ruta.parent / "respaldo" / "auto")
    carpeta.mkdir(parents=True, exist_ok=True)
    destino = carpeta / f"{ruta.stem}_{datetime.now():%Y%m%d_%H%M%S}{ruta.suffix}"
    shutil.copy2(ruta, destino)
    for viejo in sorted(carpeta.glob(f"{ruta.stem}_*{ruta.suffix}"))[:-conservar]:
        viejo.unlink()
    return destino


def escribir_mototalk(m, ruta, hoja="MOTOTALK"):
    """Reemplaza las filas de la hoja MOTOTALK de la maqueta con Excel (COM): la maqueta no se toca en nada mas.
    Las columnas de formulas de la hoja (ID, ventas totales, fecha_calculada, SEGMENTO...) se rellenan hacia abajo
    tomando la fila 2 como plantilla. Devuelve (filas escritas, ruta del respaldo)."""
    import pythoncom
    import win32com.client
    ruta = Path(ruta).resolve()
    if not ruta.exists():
        raise FileNotFoundError(ruta)
    if (ruta.parent / f"~${ruta.name}").exists():
        raise PermissionError(f"La maqueta esta abierta en Excel: cerrarla antes de actualizar ({ruta.name})")
    copia = respaldar(ruta)
    pythoncom.CoInitialize()
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.Visible, xl.DisplayAlerts = False, False
    try:
        wb = xl.Workbooks.Open(str(ruta), UpdateLinks=0)
        if wb.ReadOnly:
            raise PermissionError(f"La maqueta se abrio en solo lectura (¿esta abierta por otro usuario?): {ruta.name}")
        ws = wb.Worksheets(hoja)
        ncol = ws.UsedRange.Columns.Count
        enc = [str(c or "").strip() for c in ws.Range(ws.Cells(1, 1), ws.Cells(1, ncol)).Value2[0]]
        faltan = [c for c in COLUMNAS if c not in enc]
        if faltan:
            raise ValueError(f"La hoja {hoja} no tiene las columnas esperadas: {faltan}")
        if enc[:len(COLUMNAS)] != COLUMNAS:
            raise ValueError(f"La hoja {hoja} tiene las columnas en otro orden; no se toca")
        ultima = max(ws.Cells(ws.Rows.Count, 1).End(-4162).Row, 2)  # xlUp
        formulas = {c + 1: ws.Cells(2, c + 1).Formula for c in range(len(COLUMNAS), ncol)
                    if str(ws.Cells(2, c + 1).Formula).startswith("=")}
        n = len(m)
        ws.Range(ws.Cells(2, 1), ws.Cells(max(ultima, n + 1), ncol)).ClearContents()
        for nombre in ("Fecha de encuesta", "Tiempo de encuesta", "Memoria/Capacidad"):  # texto, como la descarga:
            c = COLUMNAS.index(nombre) + 1                                               # si no, Excel los vuelve fecha/hora
            ws.Range(ws.Cells(2, c), ws.Cells(n + 1, c)).NumberFormat = "@"
        valores = tuple(tuple(None if pd.isna(v) else (int(v) if isinstance(v, float) and v.is_integer() and k not in (36, 37) else v)
                              for k, v in enumerate(fila)) for fila in m.itertuples(index=False, name=None))
        ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, len(COLUMNAS))).Value2 = valores
        for c, formula in formulas.items():
            ws.Range(ws.Cells(2, c), ws.Cells(n + 1, c)).Formula = formula
        wb.Save()
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()
        pythoncom.CoUninitialize()
    return n, copia
