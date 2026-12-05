"""Fuente piloto: el archivo de comisiones "Alcances Motorola AAAA MM.xlsx" -> una fila por promotor con las 15 variables
de las plantillas aprobadas reporte_promotor (v1, dia de corte) y reporte_promotor_v2 (semana). Replica las formulas del Excel; no recalcula la comision (la toma de
Resumen Pago). Detalle de columnas y decisiones: docs/FUENTE_ALCANCES_MOTOROLA.md.

Grano del Excel: Detalle Ventas = 1 fila por promotor x PDV. Por promotor se suman sus filas.
"""
import re
import unicodedata
import warnings
from collections import defaultdict
from datetime import date
from difflib import SequenceMatcher

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

from .calculo import semana

GRUPOS = ["G06 - G17", "G47", "G67 - G MAX", "EDGE 70 FUSION", "EDGE 70+"]
NOMBRE_GRUPO = {"G06 - G17": "G06 a G17", "G47": "G47", "G67 - G MAX": "G67 a G MAX",
                "EDGE 70 FUSION": "Edge 70 Fusion", "EDGE 70+": "Edge 70+"}
PREMIUM = ["G67 - G MAX", "EDGE 70 FUSION", "EDGE 70+"]  # PROPUESTA v3: grupos que cuentan como Premium (por confirmar)
UMBRAL_GRUPO = 0.695  # el Excel usa 69.5% (redondeo a 70%). Pendiente de confirmar contra la PPT (70%)


def _c(letra):
    return column_index_from_string(letra) - 1


def _num(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


def _nombre_clave(s):
    return " ".join(str(s or "").upper().split())


def _tokens(s):
    """Nombre sin tildes, signos ni orden: 'Pérez Gómez, Ana' y 'ANA PEREZ GOMEZ' dan lo mismo."""
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().upper()
    return sorted(t for t in re.split(r"[^A-Z]+", s) if t)


def _similitud(a, b):
    """0 a 1, sin importar el orden de nombres y apellidos. Un nombre incompleto ('Ana Perez' vs 'Ana Maria Perez Gomez')
    cuenta como parecido solo si todas sus palabras estan en el otro."""
    ta, tb = _tokens(a), _tokens(b)
    if not ta or not tb:
        return 0.0
    if ta == tb:
        return 1.0
    corto, largo = sorted((ta, tb), key=len)
    if len(corto) >= 2 and set(corto) <= set(largo):
        return 0.95
    return SequenceMatcher(None, " ".join(ta), " ".join(tb)).ratio()


SIMILITUD_MIN = 0.90  # fuzzy: por debajo no se cruza (mejor sin telefono que el reporte de otro)
MARGEN_MIN = 0.05     # y el mejor candidato debe ganarle al segundo por al menos esto


CELULAR = re.compile(r"^519\d{8}$")


def _telefono(v):
    """Normaliza lo que escriban: '987 654 321', '+51 987-654-321', 987654321 (numero), 987654321.0, "'987654321".
    Devuelve (telefono 519XXXXXXXX o NaN, texto original si no es valido)."""
    s = str(v if v is not None else "").strip()
    if not s or s.lower() in ("nan", "none"):
        return np.nan, ""
    s = re.sub(r"\.0+$", "", s)  # celda numerica leida como 987654321.0
    d = re.sub(r"\D", "", s)
    if len(d) == 9 and d.startswith("9"):
        d = "51" + d
    return (d, "") if CELULAR.match(d) else (np.nan, s)


# Encabezados que se esperan (hoja, celda) -> texto. Si el Excel cambia de estructura (p. ej. octubre), se detiene.
ESPERADO = {("Detalle Ventas", "D5"): "NOMBRE DEL EMPLEADO", ("Detalle Ventas", "CB5"): "CUOTA TOTAL",
            ("Detalle Ventas", "CJ5"): "CUOTA TOTAL", ("Detalle Ventas", "CK5"): "CUOTA FOCO",
            ("Detalle Ventas", "CR5"): "VENTA", ("Detalle Ventas", "CS5"): "VENTA FOCO",
            **{("Detalle Ventas", f"{c}5"): g for c, g in zip(["CE", "CF", "CG", "CH", "CI"], GRUPOS)},
            **{("Detalle Ventas", f"{c}5"): g for c, g in zip(["CM", "CN", "CO", "CP", "CQ"], GRUPOS)},
            ("Resumen Pago", "D4"): "NOMBRE DEL EMPLEADO", ("Resumen Pago", "H4"): "VARIABLE", ("Resumen Pago", "K4"): "PAGO",
            ("Planilla", "B4"): "APELLIDOS Y NOMBRES", ("Consumo", "B4"): "OPERADOR", ("Consumo", "E4"): "PDV MOTOTALK",
            ("Consumo", "AO4"): "GRUPO", ("VsComp", "J6"): "MARCA",
            ("Tareo", "B4"): "NOMBRE Y APELLIDO REP", ("Tareo", "AJ2"): "BINARIO", ("Tareo", "BP4"): "TOTAL"}


def _validar(wb):
    """Estructura y valores guardados. Lanza ValueError con todos los problemas (no adivina)."""
    faltan = [h for h in ("Resumen", "Consumo", "VsComp", "Detalle Ventas", "Planilla", "Resumen Pago", "Tareo")
              if h not in wb.sheetnames]
    if faltan:
        raise ValueError(f"Faltan hojas en el Excel de Alcances: {faltan}")
    problemas = []
    for (hoja, celda), texto in ESPERADO.items():
        ws = wb[hoja]
        col, fila = re.match(r"([A-Z]+)(\d+)", celda).groups()
        v = next(ws.iter_rows(min_row=int(fila), max_row=int(fila), min_col=_c(col) + 1, max_col=_c(col) + 1, values_only=True))[0]
        if " ".join(str(v or "").upper().split()) != texto:
            problemas.append(f"{hoja}!{celda} dice {v!r}, se esperaba {texto!r}")
    sin_valor = total = 0
    for r in wb["Detalle Ventas"].iter_rows(min_row=6, values_only=True):
        if r[_c("D")]:
            total += 1
            sin_valor += sum(r[_c(c)] is None for c in ("CJ", "CR", "CS", "CK"))
    if total == 0:
        problemas.append("Detalle Ventas no tiene promotores (columna D desde la fila 6)")
    elif sin_valor:
        problemas.append(f"Detalle Ventas tiene {sin_valor} celdas de formula sin valor guardado (CJ/CR/CS/CK): "
                         "abrir el Excel, recalcular (F9) y guardar")
    if problemas:
        raise ValueError("El Excel de Alcances no tiene la estructura esperada:\n  - " + "\n  - ".join(problemas))


def leer(ruta, telefonos=None):
    """Devuelve (fecha_corte, DataFrame por promotor). telefonos: CSV/XLSX con columnas nombre o dni, y telefono."""
    warnings.filterwarnings("ignore")
    wb = load_workbook(ruta, data_only=True, read_only=True)
    _validar(wb)

    # Periodo (hoja Resumen: INICIO / FIN)
    periodo = {}
    for r in wb["Resumen"].iter_rows(values_only=True):
        vals = [v for v in r if v is not None]
        if len(vals) >= 2 and str(vals[0]).strip().upper() in ("INICIO", "FIN"):
            periodo[str(vals[0]).strip().upper()] = pd.Timestamp(vals[1])
    inicio, fin = periodo["INICIO"], periodo["FIN"]
    dias_mes = fin.day

    # Consumo: venta diaria por (operador, PDV, grupo)
    consumo = defaultdict(lambda: np.zeros(31))
    for r in wb["Consumo"].iter_rows(min_row=5, values_only=True):
        if not r[1] or len(r) <= _c("AO") or r[_c("AO")] not in GRUPOS:
            continue
        consumo[(r[_c("B")], r[_c("E")], r[_c("AO")])] += np.array([_num(v) for v in r[_c("H"):_c("AL") + 1]])
    # Fecha de corte (GM 21/10): ultimo dia con venta en VsComp (todas las marcas: dice hasta cuando esta cargada la data
    # aunque Motorola no venda ese dia), sin pasar de los dias del mes (sep-26 trae un "dia 31"). Respaldo: Consumo.
    vs = np.zeros(31)
    for r in wb["VsComp"].iter_rows(min_row=7, values_only=True):
        if len(r) > _c("AO") and r[_c("J")]:
            vs += [_num(v) for v in r[_c("K"):_c("AO") + 1]]
    dias_con_venta = [d for d in range(dias_mes) if vs[d]] or [d for d in range(dias_mes) if any(v[d] for v in consumo.values())]
    dia = (max(dias_con_venta) + 1) if dias_con_venta else dias_mes
    fecha_corte = pd.Timestamp(date(inicio.year, inicio.month, dia))
    # Semana (plantilla v2): lunes a la fecha de corte, sin salir del mes. sep-26: lun 28 a mie 30
    d0 = semana(fecha_corte)[0].day - 1
    sem = slice(d0, dia)

    # Tareo: dia a dia si estaba programado (AJ:BN "BINARIO" = 1, 2 o D; su suma es BP = Detalle Ventas E)
    tareo = {}
    for r in wb["Tareo"].iter_rows(min_row=5, values_only=True):
        if r[_c("B")]:
            tareo[_nombre_clave(r[_c("B")])] = np.array([_num(v) for v in r[_c("AJ"):_c("BN") + 1]])

    # Detalle Ventas: acumula por promotor
    acc = {}
    for r in wb["Detalle Ventas"].iter_rows(min_row=6, values_only=True):
        if not r[_c("D")]:
            continue
        k = _nombre_clave(r[_c("D")])
        a = acc.setdefault(k, {"nombre": str(r[_c("D")]).strip(), "supervisor": str(r[_c("C")] or "").strip(),
                               "dias_tareo": _num(r[_c("E")]), "pdv": 0,
                               "CR": 0.0, "CJ": 0.0, "CS": 0.0, "CK": 0.0, "venta_g": np.zeros(5), "cuota_g": np.zeros(5),
                               "venta_dia": 0.0, "cuota_dia": 0.0, "venta_sem": 0.0, "cuota_sem": 0.0, "premium_sem": 0.0, "premium_dia": 0.0,
                               "marcados": np.zeros(31, bool)})
        marc = np.array([_num(v) for v in r[_c("K"):_c("AO") + 1]])
        a["pdv"] += 1
        for col in ("CR", "CJ", "CS", "CK"):
            a[col] += _num(r[_c(col)])
        a["venta_g"] += [_num(v) for v in r[_c("CM"):_c("CQ") + 1]]
        a["cuota_g"] += [_num(v) for v in r[_c("CE"):_c("CI") + 1]]
        a["marcados"] |= marc > 0
        # Dia de corte: venta del PDV ese dia x marcacion de ese dia (misma logica que CM:CQ, para un solo dia)
        venta_pdv = sum(consumo[(r[_c("I")], r[_c("J")], g)] for g in GRUPOS)
        a["venta_dia"] += venta_pdv[dia - 1] * marc[dia - 1]
        a["cuota_dia"] += _num(r[_c("CB")]) / dias_mes * marc[dia - 1]  # el Excel prorratea por dias calendario
        # Semana: lo mismo sumando los dias de la semana (venta y cuota solo de los dias que marco en ese PDV)
        a["venta_sem"] += float((venta_pdv[sem] * marc[sem]).sum())
        a["cuota_sem"] += _num(r[_c("CB")]) / dias_mes * float(marc[sem].sum())
        a["premium_sem"] += sum(float((consumo[(r[_c("I")], r[_c("J")], g)][sem] * marc[sem]).sum()) for g in PREMIUM)
        a["premium_dia"] += sum(consumo[(r[_c("I")], r[_c("J")], g)][dia - 1] for g in PREMIUM) * marc[dia - 1]

    # Planilla (DNI) y Resumen Pago (variable y pago)
    dni = {_nombre_clave(r[_c("B")]): r[_c("C")] for r in wb["Planilla"].iter_rows(min_row=5, values_only=True) if r[_c("B")]}
    pago = {_nombre_clave(r[_c("D")]): (r[_c("H")], r[_c("K")])
            for r in wb["Resumen Pago"].iter_rows(min_row=5, values_only=True) if r[_c("D")]}

    filas = []
    for k, a in acc.items():
        alc_g = np.divide(a["venta_g"], a["cuota_g"], out=np.zeros(5), where=a["cuota_g"] > 0)
        bajos = [NOMBRE_GRUPO[g] for g, cu, al in zip(GRUPOS, a["cuota_g"], alc_g) if cu > 0 and al < UMBRAL_GRUPO]
        variable, pag = pago.get(k, (np.nan, np.nan))
        avance = a["CR"] / a["CJ"] if a["CJ"] else 0.0
        filas.append({
            "id_promotor": str(dni.get(k) or k), "nombre": a["nombre"].title(), "fecha_corte": fecha_corte,
            "pdv": a["pdv"], "supervisor": a["supervisor"],
            "avance_total": avance, "venta_total": a["CR"], "cuota_total": a["CJ"],
            "avance_foco": a["CS"] / a["CK"] if a["CK"] else 0.0, "segmentos_bajo_70": ", ".join(bajos) or "Ninguno",
            "venta_dia": a["venta_dia"], "cuota_diaria_total": a["cuota_dia"],
            "alcance_dia": a["venta_dia"] / a["cuota_dia"] if a["cuota_dia"] else 0.0,
            # dias distintos con marcacion (sumar G de cada PDV cuenta 2 veces el mismo dia en promotores con varios PDV)
            "dias_asistidos": int(a["marcados"][:dia].sum()), "dias_programados": int(a["dias_tareo"]),
            "inicio_semana": semana(fecha_corte)[0], "venta_semana": a["venta_sem"], "cuota_semana_total": a["cuota_sem"],
            "alcance_semana": a["venta_sem"] / a["cuota_sem"] if a["cuota_sem"] else 0.0,
            "dias_asistidos_semana": int(a["marcados"][sem].sum()), "premium_semana": a["premium_sem"],
            # v3 diaria: el dia de corte
            "premium_dia": float(a["premium_dia"]), "marco_dia": bool(a["marcados"][dia - 1]),
            "programado_dia": bool(tareo[k][dia - 1] > 0) if k in tareo else True,
            "dias_programados_semana": int(tareo[k][sem].sum()) if k in tareo else np.nan,
            "tardanzas_mes": np.nan,  # no esta en el archivo: sale "-" hasta definir la fuente
            # la cuota ya esta prorrateada a los dias cubiertos: a ritmo constante, el cierre proyectado = alcance actual
            "avance_proyectado": avance,
            "variable_soles": _num(variable) if variable is not None else np.nan,
            "comision_proyectada": round(_num(pag), 2) if pag is not None else np.nan,
            "comision": round(_num(pag), 2) if pag is not None else np.nan,
        })
    r = pd.DataFrame(filas)

    r["telefono"] = pd.Series([np.nan] * len(r), index=r.index, dtype="object")  # texto: 519XXXXXXXX
    r["telefono_invalido"], r["telefono_repetido"], r["cruce"] = "", False, ""
    if telefonos:
        r = _cruzar_telefonos(r, telefonos)
    return fecha_corte, r


def _cruzar_telefonos(r, telefonos):
    """Cruza por DNI y, si no, por nombre. Lo invalido o repetido queda marcado (y --solo-completos lo excluye con motivo)."""
    if str(telefonos).lower().endswith(("xlsx", "xlsm")):
        hojas = pd.ExcelFile(telefonos).sheet_names  # la maqueta trae "instrucciones" primero
        t = pd.read_excel(telefonos, dtype=str, sheet_name="telefonos" if "telefonos" in hojas else 0)
    else:
        t = pd.read_csv(telefonos, dtype=str, sep=None, engine="python")
    t.columns = [str(c).strip().lower() for c in t.columns]
    cols = [c for c in t.columns if any(k in c for k in ("telefono", "teléfono", "celular"))]
    if not cols or not ({"dni", "nombre"} & set(t.columns)):
        raise ValueError(f"El archivo de telefonos debe tener una columna de telefono y 'dni' o 'nombre'. Columnas: {list(t.columns)}")
    col = cols[0]
    t = t[t[col].notna() & (t[col].astype(str).str.strip() != "")].copy()
    norm = [_telefono(v) for v in t[col]]  # lista y no apply: con 0 filas apply no devuelve 2 columnas
    t["tel"], t["invalido"] = [n[0] for n in norm], [n[1] for n in norm]
    t = t.reset_index(drop=True)
    dni_t = {re.sub(r"\.0+$", "", str(x).strip()).lstrip("0"): j for j, x in t.get("dni", pd.Series(dtype=str)).items()
             if pd.notna(x) and str(x).strip()}
    nom_t = defaultdict(list)  # nombre sin orden ni tildes -> filas del Excel de telefonos
    for j, x in t.get("nombre", pd.Series(dtype=str)).items():
        if pd.notna(x):
            nom_t[" ".join(_tokens(x))].append(j)
    usados = set()

    def asignar(i, j, como):
        r.at[i, "telefono"], r.at[i, "telefono_invalido"], r.at[i, "cruce"] = t.at[j, "tel"], t.at[j, "invalido"], como
        usados.add(j)

    pend = []
    for i, f in r.iterrows():  # 1) DNI  2) nombre exacto en cualquier orden y sin tildes (si es unico)
        d = str(f["id_promotor"]).lstrip("0")
        exactos = nom_t.get(" ".join(_tokens(f["nombre"])), [])
        if d in dni_t:
            asignar(i, dni_t[d], "dni")
        elif len(exactos) == 1:
            asignar(i, exactos[0], "nombre")
        else:
            pend.append(i)
    # 3) parecido (fuzzy): solo si es claro, no hay empate y el supervisor coincide cuando ambos lo traen
    for i in pend:
        f = r.loc[i]
        cand = sorted(((_similitud(f["nombre"], t.at[j, "nombre"]), j) for j in t.index
                       if j not in usados and "nombre" in t and pd.notna(t.at[j, "nombre"])), reverse=True)
        if not cand:
            continue
        s, j = cand[0]
        segundo = cand[1][0] if len(cand) > 1 else 0.0
        sup_t = t.at[j, "supervisor"] if "supervisor" in t and pd.notna(t.at[j, "supervisor"]) else ""
        sup_ok = not sup_t or not f.get("supervisor") or _similitud(sup_t, f["supervisor"]) >= 0.85
        if s >= SIMILITUD_MIN and s - segundo >= MARGEN_MIN and sup_ok:
            asignar(i, j, f"parecido {s:.0%}: '{' '.join(str(t.at[j, 'nombre']).split())}'")
    rep = r["telefono"].notna() & r["telefono"].duplicated(keep=False)  # mismo celular en 2+ promotores
    r["telefono_repetido"] = rep
    return r
