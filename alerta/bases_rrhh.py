"""Correos corporativos de las bases de RRHH (Headcount, nuevos ingresos), cruzados por DNI.

Pedido del usuario el 18/11/2026: "a nivel de extraccion de correos y cruce". El correo de un promotor se toma en este orden:
  1. C:/dev/fuentes/correos.xlsx: correcciones a mano y rebotes. Manda sobre todo.
  2. Mototalk: employee.email del DW.
  3. Bases de RRHH: todo .xlsx en FUENTES/bases_rrhh, cruzado por DNI con employee.documentNumber del DW.
     Hoy es NUEVOS INGRESOS MOTOROLA OFICIAL; despues, HC TOTAL ACTUAL.
En cada hoja se busca una fila de encabezado con una columna DNI y otra de correo. Se prefiere la columna "corporativo".
Solo vale un correo corporativo (@...heymarco.com): Gmail, AOL, etc. no cuentan.
"""
import os
import re
import unicodedata
from pathlib import Path

import pandas as pd

from alerta import rutas

CARPETA = rutas.FUENTES / "bases_rrhh"
DOMINIO = "heymarco.com"  # solo correo corporativo (xper-heymarco.com o heymarco.com); personales no cuentan


def _norm(s):
    return unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().upper().strip()


def _dni(v):
    s = re.sub(r"\D", "", str(v).split(".")[0])
    return s.zfill(8) if 6 <= len(s) <= 8 else ""


def _hoja(df):
    """{dni: correo} de una hoja leida sin encabezado (el encabezado puede no estar en la fila 1)."""
    for fila in range(min(len(df), 15)):
        cab = [_norm(x) for x in df.iloc[fila]]
        c_dni = next((i for i, c in enumerate(cab) if c in ("DNI", "DNI FORMATO TEXTO", "NRO DOCUMENTO", "DOCUMENTO", "N DOCUMENTO")), None)
        mails = [i for i, c in enumerate(cab) if "CORREO" in c or "EMAIL" in c or "MAIL" in c]
        if c_dni is None or not mails:
            continue
        mails.sort(key=lambda i: "CORPORATIVO" not in cab[i])  # primero la columna corporativa
        out = {}
        for _, r in df.iloc[fila + 1:].iterrows():
            d = _dni(r.iloc[c_dni])
            if not d:
                continue
            for i in mails:
                m = str(r.iloc[i]).strip().lower()
                if "@" in m and m.endswith(DOMINIO):
                    out.setdefault(d, m)
                    break
        return out
    return {}


def leer(carpeta=None):
    """{dni: correo corporativo} de todas las bases de la carpeta. Si un DNI esta en varias, gana el primer archivo
    en orden alfabetico. Si no hay carpeta o un archivo falla, devuelve lo que pudo leer."""
    carpeta = Path(carpeta or CARPETA)
    out = {}
    for f in sorted(carpeta.glob("*.xlsx")) if carpeta.exists() else []:
        if f.name.startswith("~$"):
            continue
        try:
            for df in pd.read_excel(f, sheet_name=None, header=None, dtype=str).values():
                for d, m in _hoja(df.fillna("")).items():
                    out.setdefault(d, m)
        except Exception as e:
            print(f"  bases_rrhh: no se pudo leer {f.name} ({type(e).__name__})")
    return out


# 23/11/2026: base viva de Talent (Geraldine): HC TOTAL ACTUAL.xlsx, hoja Data, sincronizada por OneDrive (SharePoint Celula22 / 3. HC).
# Trae columnas sensibles (CLAVE, SUELDO, telefonos): NUNCA se copia entera; se deja un extracto con lo minimo en bases_rrhh/.
HC_TALENT = Path(os.getenv("ALERTA_HC_TALENT", "").strip() or Path.home() / "OneDrive - MARCO Marketing" / "Celula 2 - 3. HC" / "HC TOTAL ACTUAL.xlsx")
EXTRACTO = CARPETA / "HC_TALENT.xlsx"  # "H" < "N": en leer() gana sobre la copia vieja de NUEVOS INGRESOS
COLUMNAS_TALENT = ["DNI", "PROMOTOR", "ESTADO", "CARGO", "SUPERVISOR", "COORDINADOR", "FECHA DE INICIO", "FECHA DE CESE", "CORREO CORPORATIVO", "CARGO MARCO"]  # CARGO MARCO: PROMOTORES u OTROS (26/11)


def extraer_talent(origen=None, destino=None):
    """Copia reducida de la hoja Data de HC TOTAL ACTUAL (solo COLUMNAS_TALENT; correo solo corporativo).
    Solo rehace el extracto si el origen cambio. Devuelve (filas, ruta) o (0, None) si no hay origen."""
    origen, destino = Path(origen or HC_TALENT), Path(destino or EXTRACTO)
    if not origen.exists():
        return 0, None
    if destino.exists() and destino.stat().st_mtime >= origen.stat().st_mtime and list(pd.read_excel(destino, nrows=0).columns) == COLUMNAS_TALENT:
        return -1, destino  # al dia
    d = pd.read_excel(origen, sheet_name="Data", dtype=str, usecols=lambda c: _norm(c) in COLUMNAS_TALENT).fillna("")
    d.columns = [_norm(c) for c in d.columns]
    d = d.reindex(columns=COLUMNAS_TALENT, fill_value="")
    d = d[d["DNI"].map(_dni) != ""].copy()
    d["DNI"] = d["DNI"].map(_dni)
    d.loc[~d["CORREO CORPORATIVO"].str.strip().str.lower().str.endswith(DOMINIO), "CORREO CORPORATIVO"] = ""
    for c in ("FECHA DE INICIO", "FECHA DE CESE"):
        d[c] = d[c].str[:10]
    destino.parent.mkdir(parents=True, exist_ok=True)
    d.to_excel(destino, index=False)
    return len(d), destino


def talent(destino=None):
    """{dni: {nombre, estado, supervisor, correo}} del extracto de Talent (ultima fila por DNI = la mas reciente). Sin extracto -> {}."""
    f = Path(destino or EXTRACTO)
    if not f.exists():
        return {}
    d = pd.read_excel(f, dtype=str).fillna("")
    d = d.iloc[d["ESTADO"].str.upper().eq("CESADO").argsort(kind="stable")[::-1]]  # 26/11: si hay reingreso (2 filas), gana la no cesada (Farje)
    return {r["DNI"]: {"nombre": r["PROMOTOR"], "estado": r["ESTADO"], "supervisor": r["SUPERVISOR"], "correo": r["CORREO CORPORATIVO"], "cargo": r["CARGO"], "cargo_marco": r.get("CARGO MARCO", ""), "coordinador": r["COORDINADOR"], "inicio": r["FECHA DE INICIO"],
                       "cese": r["FECHA DE CESE"]} for _, r in d.iterrows()}


def cesados(destino=None, hoy=None):
    """26/11/2026 (usuario: "si ya esta cesada no deberia recibir"): claves (nombre normalizado y correo en minusculas) de quienes
    en Talent estan CESADO con fecha de cese ya pasada. Si la persona tiene otra fila no cesada (reingreso, p. ej. Chahuara), no cuenta.
    Solo ceses de los ultimos 90 dias: un cese viejo con ventas hoy es Talent desactualizado (p. ej. Diaz Lopez Amnilet, cese 2024), no se bloquea."""
    from alerta.fuente_maqueta import _clave
    f = Path(destino or EXTRACTO)
    if not f.exists():
        return set()
    d = pd.read_excel(f, dtype=str).fillna("")
    hoy = pd.Timestamp(hoy or pd.Timestamp.now().normalize())
    d["k"] = d["PROMOTOR"].map(_clave)
    vivos = set(d.loc[d["ESTADO"].str.upper() != "CESADO", "k"]) | set(d.loc[d["ESTADO"].str.upper() != "CESADO", "DNI"].map(_dni))
    cese = pd.to_datetime(d["FECHA DE CESE"], errors="coerce")
    c = d[(d["ESTADO"].str.upper() == "CESADO") & (cese <= hoy) & (cese >= hoy - pd.Timedelta(days=90)) & ~d["k"].isin(vivos) & ~d["DNI"].map(_dni).isin(vivos)]
    vivo_mail = set(d.loc[d["ESTADO"].str.upper() != "CESADO", "CORREO CORPORATIVO"].str.strip().str.lower())  # correos reciclados
    return set(c["k"]) | {m.strip().lower() for m in c["CORREO CORPORATIVO"] if "@" in m and m.strip().lower() not in vivo_mail}


def no_promotores(destino=None):
    """26/11/2026 (usuario: "no es promotora"): nombres normalizados de quienes estan ACTIVOS en Talent con CARGO MARCO = OTROS
    (Moto Xpert, Xperts, trainers, supervisores...). No son promotores: nunca son pendiente. Promotor = CARGO MARCO PROMOTORES."""
    from alerta.fuente_maqueta import _clave
    t = list(talent(destino).values())
    prom = {_clave(x["nombre"]) for x in t if x["estado"].upper().startswith("ACTIVO") and x.get("cargo_marco", "").upper() == "PROMOTORES"}
    return {_clave(x["nombre"]) for x in t if x["estado"].upper().startswith("ACTIVO") and x.get("cargo_marco", "").upper() == "OTROS"} - prom
