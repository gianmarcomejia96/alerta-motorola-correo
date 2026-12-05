"""Lee los archivos de la operacion y los valida contra contrato_datos.yaml."""
import re
from pathlib import Path

import pandas as pd
import yaml

RAIZ = Path(__file__).resolve().parent.parent
CONTRATO = yaml.safe_load(open(RAIZ / "contrato_datos.yaml", encoding="utf-8"))


class ErrorContrato(Exception):
    pass


def _leer(base: Path):
    """Lee base.xlsx o base.csv (el primero que exista)."""
    for ext in ("xlsx", "csv"):
        f = base.with_suffix(f".{ext}")
        if f.exists():
            df = pd.read_excel(f, dtype=object) if ext == "xlsx" else pd.read_csv(f, dtype=object, encoding="utf-8")
            df.columns = [str(c).strip().lower() for c in df.columns]
            return df, f
    return None, None


def _texto(s):
    return s.map(lambda v: None if pd.isna(v) or str(v).strip() == "" else
                 (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()))


def _tipar(s, tipo):
    if tipo == "string":
        return _texto(s)
    if tipo == "date":
        return pd.to_datetime(s, errors="coerce", dayfirst=False).dt.normalize()
    if tipo == "time":
        t = pd.to_datetime(s.astype(str), errors="coerce", format="mixed")
        return t.dt.hour * 60 + t.dt.minute  # minutos desde medianoche
    if tipo in ("int", "decimal"):
        return pd.to_numeric(s, errors="coerce")
    return s


def cargar_tabla(nombre: str, base: Path):
    """Devuelve (df, errores, advertencias). df=None si el archivo no existe."""
    spec = CONTRATO["tablas"][nombre]
    df, archivo = _leer(base)
    if df is None:
        return None, [], []
    err, adv = [], []
    cols = spec["columnas"]
    faltan = [c for c, r in cols.items() if r.get("requerido") and c not in df.columns]
    if faltan:
        return None, [f"{archivo.name}: faltan columnas {faltan}"], []
    for c in cols:
        if c not in df.columns:
            df[c] = None
    df = df[list(cols)].dropna(how="all").copy()
    for c, r in cols.items():
        crudo = df[c]
        df[c] = _tipar(crudo, r["tipo"])
        malos = df[c].isna() & crudo.notna() & (crudo.astype(str).str.strip() != "")
        if malos.any():
            err.append(f"{archivo.name}.{c}: {malos.sum()} valores con tipo invalido (ej. fila {malos.idxmax() + 2})")
        if r.get("requerido") and df[c].isna().any():
            err.append(f"{archivo.name}.{c}: {df[c].isna().sum()} vacios en campo obligatorio")
        if "valores" in r:
            fuera = df[c].notna() & ~df[c].isin(r["valores"])
            if fuera.any():
                err.append(f"{archivo.name}.{c}: valores no permitidos {sorted(df.loc[fuera, c].unique())[:5]}")
        if "patron" in r:
            fuera = df[c].notna() & ~df[c].astype(str).str.match(r["patron"])
            if fuera.any():
                err.append(f"{archivo.name}.{c}: {fuera.sum()} no cumplen formato {r['patron']}")
        if "min" in r and (df[c] < r["min"]).any():
            err.append(f"{archivo.name}.{c}: valores menores a {r['min']}")
        if "max" in r and (df[c] > r["max"]).any():
            err.append(f"{archivo.name}.{c}: valores mayores a {r['max']}")
        if r.get("unico") and df[c].duplicated().any():
            err.append(f"{archivo.name}.{c}: duplicados {df.loc[df[c].duplicated(), c].head(5).tolist()}")
    return df, err, adv


def validar_referencias(tablas: dict):
    """Claves foraneas: avisa (no bloquea) ids que no existen en los maestros."""
    adv = []
    for nombre, df in tablas.items():
        if df is None:
            continue
        for c, r in CONTRATO["tablas"][nombre]["columnas"].items():
            ref = r.get("referencia")
            if not ref:
                continue
            t, col = ref.split(".")
            if tablas.get(t) is None:
                continue
            huerfanos = set(df[c].dropna()) - set(tablas[t][col])
            if huerfanos:
                adv.append(f"{nombre}.{c}: {len(huerfanos)} ids no existen en {t} (ej. {sorted(huerfanos)[:3]})")
    return adv
