"""Jerarquia de cada promotor (superior directo, supervisor, coordinador) desde la tabla employee/occupation del DW.

La hoja MOTOTALK solo trae el id y el nombre del superior directo, sin su puesto; el DW si lo tiene. Se sube la cadena
de superiores (parentId) hasta encontrar el primer "GRUPO DE SUPERVISORES" y el primer "GRUPO DE COORDINADORES".
La corrida nocturna (actualizar_mototalk.py) la guarda en ALERTA_DATA/jerarquia.csv; el calculo (salida_excel) la
agrega como columnas de CALCULOS sin necesitar conexion. Pedido por el usuario el 29/10/2026 (resumen por
supervisores y coordinadores).
"""
import os

import pandas as pd

SUPERVISOR, COORDINADOR = "GRUPO DE SUPERVISORES", "GRUPO DE COORDINADORES"
COLUMNAS = ["id_promotor", "superior_directo", "puesto_superior", "supervisor", "coordinador", "alta", "origen_jerarquia"]


def cadenas(empleados, superior_reciente=None):
    """empleados: DataFrame id, name, puesto, parentId -> dict id -> lista [(id, nombre, puesto), ...] de abajo hacia arriba.
    superior_reciente: {id_promotor: id_superior} tomado de la ULTIMA encuesta del mes en MOTOTALK (regla del usuario,
    29/10/2026: si una persona tuvo 2 supervisores o coordinadores en el mes, vale el ultimo por fecha). Reemplaza el
    primer salto (parentId actual del DW) para ese promotor."""
    by = empleados.drop_duplicates("id").set_index("id")  # un id repetido devolveria un DataFrame en .loc
    superior_reciente = superior_reciente or {}
    out = {}
    for i in by.index:
        cadena, visto, k = [], set(), i
        while pd.notna(k) and k in by.index and k not in visto and len(cadena) < 10:
            visto.add(k)
            f = by.loc[k]
            cadena.append((int(k), f["name"], f["puesto"]))
            k = superior_reciente.get(int(k), f["parentId"]) if not cadena[1:] else f["parentId"]
        out[int(i)] = cadena
    return out


def ultimo_superior(mototalk):
    """{id_promotor: id_superior} segun la encuesta mas reciente de cada promotor (columnas en formato MOTOTALK)."""
    m = mototalk[["Fecha de encuesta", "Id de empleado", "Id del superior del empleado"]].dropna()
    f = pd.to_datetime(m["Fecha de encuesta"], format="%m-%d-%Y", errors="coerce")
    if f.isna().all():
        f = pd.to_datetime(m["Fecha de encuesta"], errors="coerce")
    m = m.assign(_f=f).dropna(subset=["_f"]).sort_values("_f")
    ult = m.groupby("Id de empleado")["Id del superior del empleado"].last()
    return {int(k): int(v) for k, v in ult.items() if pd.notna(v)}


def resolver(empleados, ids=None, superior_reciente=None, mapa=None):
    """Tabla COLUMNAS para los ids pedidos (o todos). Sin mapa: primer supervisor y primer coordinador de la cadena del
    DW. Con mapa (hoja JERARQUIAS_PROMOTORES): supervisor = superior directo; coordinador = el de la hoja para ese
    supervisor (si el superior directo es un coordinador de la hoja, supervisor = coordinador, como Mayta/Mayta)."""
    cad = cadenas(empleados, superior_reciente)
    mapa = mapa or {}
    coordinadores = {_norm(v) for v in mapa.values()}
    filas = []
    for i in (ids if ids is not None else cad):
        c = cad.get(int(i), [])
        sup = next((n for _, n, p in c[1:] if p == SUPERVISOR), "")
        coo = next((n for _, n, p in c[1:] if p == COORDINADOR), "")
        if mapa and len(c) > 1:
            directo = c[1][1]
            if _norm(directo) in mapa:
                sup, coo = directo, mapa[_norm(directo)]
            elif _norm(directo) in coordinadores:
                sup = coo = directo
            else:  # el superior directo no esta en la hoja: se sube la cadena hasta uno que si este
                arriba = next((n for _, n, _p in c[2:] if _norm(n) in mapa), None)
                if arriba:
                    sup, coo = arriba, mapa[_norm(arriba)]
        filas.append({"id_promotor": int(i), "superior_directo": c[1][1] if len(c) > 1 else "",
                      "puesto_superior": c[1][2] if len(c) > 1 else "", "supervisor": sup, "coordinador": coo,
                      "alta": "", "origen_jerarquia": ""})
    return pd.DataFrame(filas, columns=COLUMNAS)


HOJA_JERARQUIA = "JERARQUIAS_PROMOTORES"
# Maqueta donde Peter mantiene la hoja JERARQUIAS_PROMOTORES (COORDINADOR | SUPERVISOR). Es la copia de OneDrive del
# usuario, distinta del archivo que usa el pipeline en C:/dev/fuentes; se lee por copia temporal (puede estar abierta).
MAQUETA_JERARQUIA = os.getenv("ALERTA_JERARQUIA_XLSX",
                              os.path.expanduser("~/OneDrive - MARCO Marketing/Maqueta_alertas_motorola_v2.xlsx"))


def _norm(x):
    return " ".join(str(x or "").upper().split())


def mapa_hoja(ruta=None):
    """{SUPERVISOR normalizado: COORDINADOR} desde la hoja JERARQUIAS_PROMOTORES de la maqueta (copia temporal).
    Devuelve ({}, motivo) si no existe. Fuente definida por el usuario el 29/10/2026 ("se actualizara de vez en cuando")."""
    import shutil
    import tempfile
    import openpyxl
    ruta = ruta or MAQUETA_JERARQUIA
    if not ruta or not os.path.exists(ruta):
        return {}, f"sin archivo de jerarquia ({ruta})"
    tmp = os.path.join(tempfile.gettempdir(), "_jerarquia_maqueta.xlsx")
    try:
        shutil.copyfile(ruta, tmp)
        wb = openpyxl.load_workbook(tmp, read_only=True)
        if HOJA_JERARQUIA not in wb.sheetnames:
            return {}, f"la maqueta no tiene la hoja {HOJA_JERARQUIA}"
        filas = list(wb[HOJA_JERARQUIA].iter_rows(min_row=2, values_only=True))
        wb.close()
    except Exception as e:  # bloqueado, corrupto, etc.: se sigue con el DW
        return {}, f"no se pudo leer {HOJA_JERARQUIA}: {type(e).__name__}: {e}"
    m = {_norm(f[1]): " ".join(str(f[0]).split()) for f in filas if f and f[0] and f[1]}
    return m, f"hoja {HOJA_JERARQUIA} de {os.path.basename(ruta)} ({len(m)} supervisores)"


def extraer(cn, esquema, superior_reciente=None, mapa=None):
    sql = (f"SELECT e.id, e.name, o.name AS puesto, e.parentId, e.createdAt FROM {esquema}.employee e "
           f"LEFT JOIN {esquema}.occupation o ON o.id = e.occupationId")
    cur = cn.cursor()
    cur.execute(sql)
    e = pd.DataFrame.from_records(cur.fetchall(), columns=["id", "name", "puesto", "parentId", "createdAt"])
    e["id"] = pd.to_numeric(e["id"], errors="coerce").astype("Int64")
    e["parentId"] = pd.to_numeric(e["parentId"], errors="coerce").astype("Int64")
    mapa, origen = (mapa if mapa is not None else mapa_hoja())
    j = resolver(e.dropna(subset=["id"]), superior_reciente=superior_reciente, mapa=mapa)
    altas = dict(zip(e["id"], pd.to_datetime(e["createdAt"], errors="coerce").dt.strftime("%Y-%m-%d")))
    j["alta"] = j["id_promotor"].map(altas).fillna("")
    j["origen_jerarquia"] = "superior directo: DW Mototalk (ultima encuesta del mes) | coordinador: " + (origen if mapa else "cadena del DW (" + origen + ")")
    return j


def guardar(j, ruta):
    ruta.parent.mkdir(parents=True, exist_ok=True)
    j.to_csv(ruta, index=False, encoding="utf-8-sig")


def cargar(ruta):
    if not ruta.exists():
        return None
    j = pd.read_csv(ruta, encoding="utf-8-sig", dtype=str).fillna("")
    j["id_promotor"] = pd.to_numeric(j["id_promotor"], errors="coerce").astype("Int64")
    for c in COLUMNAS:
        if c not in j.columns:
            j[c] = ""
    return ajustar(j[COLUMNAS], ruta.parent / "jerarquia_ajustes.csv")


def ajustar(j, ruta_ajustes):
    """Ajustes manuales con rastro (jerarquia_ajustes.csv junto a jerarquia.csv): columnas id_promotor, supervisor,
    coordinador, motivo, fecha, quien. Una celda vacia no cambia nada. origen_jerarquia queda como "AJUSTE: motivo"."""
    if not ruta_ajustes.exists():
        return j
    aj = pd.read_csv(ruta_ajustes, encoding="utf-8-sig", dtype=str).fillna("")
    if aj.empty or "id_promotor" not in aj.columns:
        return j
    aj["id_promotor"] = pd.to_numeric(aj["id_promotor"], errors="coerce").astype("Int64")
    j = j.copy().set_index("id_promotor")
    for _, f in aj.dropna(subset=["id_promotor"]).iterrows():
        if f["id_promotor"] not in j.index:
            continue
        cambio = []
        for c in ("supervisor", "coordinador", "superior_directo"):
            if c in aj.columns and f[c].strip():
                j.loc[f["id_promotor"], c] = f[c].strip()
                cambio.append(c)
        if cambio:
            j.loc[f["id_promotor"], "origen_jerarquia"] = (f"AJUSTE {f.get('fecha', '')} {f.get('quien', '')}: "
                                                          f"{', '.join(cambio)} | {f.get('motivo', '')}").strip()
    return j.reset_index()


def agregar(a, j):
    """Agrega las columnas de jerarquia a la tabla de calculo (por id_promotor). Sin jerarquia -> columnas vacias."""
    if j is None or j.empty:
        for c in COLUMNAS[1:]:
            a[c] = ""
        return a
    ids = pd.to_numeric(a["id_promotor"], errors="coerce").astype("Int64")
    m = j.drop_duplicates("id_promotor").set_index("id_promotor")
    for c in COLUMNAS[1:]:
        a[c] = ids.map(m[c]).fillna("").astype(str).values
    return a
