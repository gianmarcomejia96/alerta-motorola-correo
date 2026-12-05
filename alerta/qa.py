"""Quality assurance de la data de MOTOTALK antes de enviar (pedido por el usuario el 29/10/2026 tras la auditoria).

Controles sobre las encuestas de venta del mes (hoja MOTOTALK de la maqueta):
  DUPLICADO_RETRO_ONLINE  misma persona + PDV + producto + cantidad, una como retroactiva y otra online, con pocos
                          dias de diferencia (caso real 18/10 y 21/10: 212 unidades cargadas dos veces)   -> ALTO
  DIA_ATIPICO             un promotor suma en un solo dia QA_MAX_UNIDADES_DIA unidades o mas (50)           -> ALTO
  ENCUESTA_ATIPICA        una sola encuesta con QA_MAX_UNIDADES_ENCUESTA unidades o mas (20)                -> MEDIO
  FECHA_FUERA_DE_RANGO    venta con fecha posterior al corte o anterior al mes                               -> MEDIO
Resultado: hoja QA en el Excel de calculo + columna alerta_qa en CALCULOS. Es informativo: no frena el envio.
"""
import os

import pandas as pd

NIVELES = {"DUPLICADO_RETRO_ONLINE": "ALTO", "DIA_ATIPICO": "ALTO", "ENCUESTA_ATIPICA": "MEDIO", "FECHA_FUERA_DE_RANGO": "MEDIO"}
COLS = ["Nivel", "Control", "Promotor", "PDV", "Fecha", "Detalle", "Unidades"]
ORDEN_NIVEL = {"ALTO": 0, "MEDIO": 1}


def _param(nombre, defecto):
    try:
        return float(os.getenv(nombre, defecto))
    except ValueError:
        return float(defecto)


def _fmt(d):
    return d.strftime("%d/%m/%Y") if pd.notna(d) else ""


def leer_mototalk(maqueta):
    m = pd.read_excel(maqueta, sheet_name="MOTOTALK",
                      usecols=["Fecha de encuesta", "Nombre del empleado", "Nombre del punto de venta",
                               "Nombre del producto", "Ventas Online", "Ventas Retroactivas"])
    return m.rename(columns={"Fecha de encuesta": "fecha", "Nombre del empleado": "promotor",
                             "Nombre del punto de venta": "pdv", "Nombre del producto": "producto",
                             "Ventas Online": "online", "Ventas Retroactivas": "retro"})


def revisar(m, fc=None):
    """m: columnas fecha (mm-dd-aaaa o datetime), promotor, pdv, producto, online, retro. Devuelve DataFrame COLS."""
    m = m.copy()
    if m["fecha"].dtype == object:
        m["fecha"] = pd.to_datetime(m["fecha"], format="%m-%d-%Y", errors="coerce")
    else:
        m["fecha"] = pd.to_datetime(m["fecha"])
    for c in ("online", "retro"):
        m[c] = pd.to_numeric(m[c], errors="coerce").fillna(0)
    m["ventas"] = m["online"] + m["retro"]
    m["promotor"] = m["promotor"].astype(str).str.split().str.join(" ")
    hallazgos = []

    # 1) retroactiva y online iguales (misma cantidad) a pocos dias
    min_dup, dias_dup = _param("QA_MIN_UNIDADES_DUP", 5), _param("QA_DIAS_DUP", 7)
    k = ["promotor", "pdv", "producto"]
    retro = m[m["retro"] >= min_dup][k + ["fecha", "retro"]].rename(columns={"retro": "cant"})
    onl = m[m["online"] >= min_dup][k + ["fecha", "online"]].rename(columns={"online": "cant"})
    j = retro.merge(onl, on=k + ["cant"], suffixes=("_retro", "_online"))
    j = j[(j["fecha_online"] - j["fecha_retro"]).dt.days.abs() <= dias_dup]
    for _, x in j.iterrows():
        hallazgos.append(("DUPLICADO_RETRO_ONLINE", x["promotor"], x["pdv"], _fmt(x["fecha_online"]),
                          f"{x['producto']}: {x['cant']:.0f} retroactivas el {_fmt(x['fecha_retro'])} y "
                          f"{x['cant']:.0f} online el {_fmt(x['fecha_online'])}", x["cant"]))

    # 2) dia atipico por promotor
    max_dia = _param("QA_MAX_UNIDADES_DIA", 50)
    d = m.groupby(["promotor", "fecha"], as_index=False)["ventas"].sum()
    for _, x in d[d["ventas"] >= max_dia].iterrows():
        pdvs = ", ".join(sorted(m[(m["promotor"] == x["promotor"]) & (m["fecha"] == x["fecha"])]["pdv"].dropna().unique()))
        hallazgos.append(("DIA_ATIPICO", x["promotor"], pdvs, _fmt(x["fecha"]),
                          f"{x['ventas']:.0f} unidades en un solo dia (tope {max_dia:.0f})", x["ventas"]))

    # 3) encuesta atipica
    max_enc = _param("QA_MAX_UNIDADES_ENCUESTA", 20)
    for _, x in m[m["ventas"] >= max_enc].iterrows():
        hallazgos.append(("ENCUESTA_ATIPICA", x["promotor"], x["pdv"], _fmt(x["fecha"]),
                          f"{x['producto']}: {x['ventas']:.0f} unidades en una encuesta (tope {max_enc:.0f})", x["ventas"]))

    # 4) fecha fuera de rango
    if fc is not None:
        fc = pd.Timestamp(fc).normalize()
        inicio = fc.replace(day=1)
        fuera = m[(m["ventas"] > 0) & ((m["fecha"] > fc) | (m["fecha"] < inicio) | m["fecha"].isna())]
        for _, x in fuera.iterrows():
            hallazgos.append(("FECHA_FUERA_DE_RANGO", x["promotor"], x["pdv"], _fmt(x["fecha"]),
                              f"{x['producto']}: fecha fuera de {_fmt(inicio)} a {_fmt(fc)}", x["ventas"]))

    q = pd.DataFrame(hallazgos, columns=COLS[1:])
    q.insert(0, "Nivel", q["Control"].map(NIVELES))
    q["_o"] = q["Nivel"].map(ORDEN_NIVEL)
    return q.sort_values(["_o", "Control", "Promotor", "Fecha"]).drop(columns="_o").reset_index(drop=True)


def resumen(q):
    if q.empty:
        return "QA: sin hallazgos"
    por = q.groupby("Control")["Promotor"].nunique().to_dict()
    return "QA: " + " | ".join(f"{k}: {v} promotor(es)" for k, v in por.items())


def _clave(s):
    return s.astype(str).str.upper().str.split().str.join(" ")


def marcar(a, q):
    """Columna alerta_qa en la tabla de calculo: controles que tocan a cada promotor (por nombre normalizado)."""
    if q.empty:
        a["alerta_qa"] = ""
        return a
    por = q.assign(k=_clave(q["Promotor"])).groupby("k")["Control"].apply(lambda s: ", ".join(sorted(set(s))))
    a["alerta_qa"] = _clave(a["nombre"]).map(por).fillna("").values
    return a


def hoja(xl, q):
    """Escribe la hoja QA (o 'Sin hallazgos') en el ExcelWriter abierto."""
    tabla = q if not q.empty else pd.DataFrame([["", "", "Sin hallazgos", "", "", "", ""]], columns=COLS)
    tabla.to_excel(xl, sheet_name="QA", index=False)
    ws = xl.sheets["QA"]
    ws.freeze_panes, ws.auto_filter.ref = "A2", ws.dimensions
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col[:300]) + 2, 70)
