"""Fuente "Maqueta_alertas_motorola.xlsx" (27/10/2026): arma las 9 variables de la plantilla avance_acumulado,
replicando la hoja `mapping` para cada promotor fijo (un solo PDV).

No depende de que Excel recalcule: las columnas con formula de la maqueta (XLOOKUP, SUMIFS, concatenaciones) se
rehacen aqui desde los datos crudos, para que el pipeline corra en local o en GitHub sin abrir Excel.
  MOTOTALK   crudo (export Mototalk). Se rehacen: ID = Bandeira & PDV, ventas = Ventas Online + Retroactivas,
             fecha = DATE(año de 'Fecha de encuesta', Mes, Día del mes), SEGMENTO/SEGMENTO_ESP = SEGMENTOS[Product Category]
  CUOTA      crudo A:G + variable_fija (K). Se rehacen: ID = OPERADOR & DICCIONARIO PDVS[SUB-OPERADOR & PDV] (no SUB-OPERADOR: retail no cruzaba),
             SEGMENTO/SEGMENTO_ESP = SEGMENTOS[MODELO], cuota_total_premium = suma de CUOTA PREMIUM del mismo PDV
  CONTROL_VENTA_CERRADA  fecha de corte = max(ultima fecha Mototalk, FECHA_ULTIMA_DATA) (= CONTROL_VENTA_DIARIA)
  ESCALAS, borrador_pesos  variable por rango; pesos por grupo (tabla "sobre 85%") y topes de cobro
  Promotor -> PDV: combinaciones empleado/Bandeira/PDV de MOTOTALK (= tabla dinamica COBERTURA)
XLOOKUP devuelve la primera coincidencia: aqui tambien (drop_duplicates keep="first").
"""
import math
import os
import re
import unicodedata

import numpy as np
import openpyxl
import pandas as pd

UMBRAL = 0.70           # mapping!Q16: comision del grupo solo si avance general y del grupo >= 70%
VARIABLE_DEFECTO = 500  # mapping!G12: si no hay escala ni variable fija
# Tiendas DUAL (lista del usuario, 29/10/2026): 5 TPF de Entel con 2 promotores asignados, se pagan las 2 comisiones
DUALES = {"TPF MALL DEL SUR ENTEL", "TPF PLAZA LIMA NORTE ENTEL", "TPF MEGAPLAZA ENTEL", "TPF CENTRO CIVICO ENTEL",
          "TPF PLAZA SAN MIGUEL ENTEL"}
# Dias que quedan para la meta, desde el corte hasta fin de mes (ambos incluidos): lunes a domingo (GM 27/10/2026)
DIAS_LABORABLES = os.getenv("ALERTA_DIAS_LABORABLES", "1111111")
# Peso y tope de cobro por grupo = los de mapping!K16:L20 (validados por GM 27/10/2026: caso de control = S/ 1,539).
# La base vive en la hoja PESOS_ALERTA de la maqueta (MES | GRUPO | PESO | TOPE); esto es solo el respaldo.
PESOS = {"G06 - G17": (0.10, 1.0), "G47": (0.20, 1.5), "G67 - G MAX": (0.20, 1.0),
         "EDGE 70 FUSION": (0.20, 1.5), "EDGE 70+": (0.15, 1.5)}  # pesos/topes del usuario 30/10/2026 = PPT de Peter (respaldo de PESOS_ALERTA)
# Hoja VENTA_OPERADOR (venta cerrada que manda cada operador). PDV con el nombre del operador (se cruza con
# DICCIONARIO PDVS), MODELO como en SEGMENTOS, FECHA del dia y CANTIDAD de equipos. Propuesta: confirmar con GM.
COLUMNAS_OPERADOR = ["OPERADOR", "PDV", "MODELO", "FECHA", "CANTIDAD"]
PARTICULAS = {"DE", "DEL", "LA", "LAS", "LOS", "Y", "SAN", "SANTA", "MC", "VON", "VAN", "DA", "DI"}


# 27/11/2026 (usuario): PDV de operadores con escala que igual van por CLUSTER (hoja Cluster del archivo final de Peter, oct-2026)
CLUSTER_CON_ESCALA = {"KONECTA CAEQ PHOENIX CHICLAYO": 1500, "KONECTA CAEQ PHOENIX TRUJILLO": 1500}


def nombre_pila(completo):
    """'PEREZ GOMEZ JUAN CARLOS' -> 'Juan'. Formato del Excel: 2 apellidos y luego nombres
    (los apellidos compuestos 'DE LA CRUZ' cuentan como uno)."""
    t = str(completo or "").split()
    i, apellidos = 0, 0
    while i < len(t) and apellidos < 2:
        while i < len(t) - 1 and t[i].upper() in PARTICULAS:
            i += 1
        i += 1
        apellidos += 1
    pila = t[i] if i < len(t) else (t[-1] if t else "")
    return pila.capitalize()


def _clave(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", s).strip().upper()


def clave_producto(s):
    """Clave tolerante para cruzar productos: sin '5G', sin 'GB', sin espacios ni signos, en mayusculas."""
    return re.sub(r"(5G|GB|[^A-Z0-9])", "", str(s or "").upper())


def clave_modelo(s):
    """clave_producto sin la marca al inicio: 'MOTOROLA G17 4/128' (DICCIONARIO PRODUCTOS) = 'Moto G17 4/128' (SEGMENTOS)."""
    t = " ".join(str(s or "").upper().split())
    t = re.sub(r"^(MOTOROLA|MOTO)\s*(MOTO\s*)?", "", t)
    return clave_producto(t)


def _filas(ws, desde):
    return ws.iter_rows(min_row=desde, values_only=True)


def _tabla(ws, fila_encabezado):
    filas = list(_filas(ws, fila_encabezado))
    return filas[0], filas[1:]



def cantidad_operador(v):
    """Cantidad de VENTA_OPERADOR estandarizada: numero, o texto numerico ("1", "2,0", " 3 "); lo demas = 0."""
    if isinstance(v, bool) or v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return 0.0 if pd.isna(v) else float(v)
    try:
        return float(str(v).strip().replace(",", "."))
    except ValueError:
        return 0.0


def fecha_operador(v):
    """Fecha de VENTA_OPERADOR. Acepta fecha real, texto dd/mm/aaaa o SERIAL de Excel (30/10/2026: Claro pego
    PERIODO como numero 46297..46320 = 02/10..25/10/2026; sin esto caia en 1970 y se sumaba encima de Mototalk)."""
    if isinstance(v, bool) or v is None:
        return pd.NaT
    if isinstance(v, (int, float)) and not pd.isna(v):
        return pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(v)) if 20000 <= v <= 80000 else pd.NaT
    return pd.to_datetime(v, errors="coerce", dayfirst=True)

def pdvs_vigentes(mt, pdvs):
    """Saca de cada promotor las tiendas que dejo (ultima marca < primera marca de otra tienda suya).
    Devuelve (pdvs, dejados) con dejados = {nombre: ["OPERADOR PDV (hasta dd/mm)", ...]} como rastro."""
    if mt.empty:
        return pdvs, {}
    r = mt.groupby(["nombre", "operador", "pdv"])["fecha"].agg(["min", "max"])
    nuevos, dejados = {}, {}
    for nombre, lista in pdvs.items():
        rangos = {k: r.loc[(nombre,) + k] for k in set(lista) if (nombre,) + k in r.index}
        if not 2 <= len(rangos) <= 3:  # 4+ tiendas = itinerante (ruta/CROSS): no se toca
            nuevos[nombre] = lista
            continue
        ultimo_inicio = max(v["min"] for v in rangos.values())
        fuera = {k for k, v in rangos.items() if v["max"] < ultimo_inicio}
        nuevos[nombre] = [k for k in lista if k not in fuera] or lista
        if fuera and len(nuevos[nombre]) < len(lista):
            dejados[nombre] = [f"{op} {pv} (hasta {rangos[(op, pv)]['max']:%d/%m})" for op, pv in sorted(fuera)]
    return nuevos, dejados


def leer(ruta, telefonos=None, corte=None, mototalk_df=None, solo_operador=False, cambio_tienda=False):
    """corte (AAAA-MM-DD o Timestamp, o env ALERTA_CORTE): recalcula como si el corte fuera ese dia (solo ventas <= corte).
    Sirve para auditar un corte anterior con la misma maqueta (30/10/2026).
    mototalk_df (o env ALERTA_MOTOTALK_PARQUET): la descarga de Mototalk en el formato de la hoja (fuente_dw.COLUMNAS) en vez de
    leer la hoja MOTOTALK. Es lo que usa la nube (31/10/2026): el DW va a parquet y nunca se escribe la maqueta con Excel."""
    if mototalk_df is None and os.getenv("ALERTA_MOTOTALK_PARQUET", "").strip():
        mototalk_df = pd.read_parquet(os.environ["ALERTA_MOTOTALK_PARQUET"].strip())
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    corte = corte or os.getenv("ALERTA_CORTE", "").strip() or None
    falta = {"MOTOTALK", "CUOTA", "DICCIONARIO PDVS", "SEGMENTOS", "CONTROL_VENTA_CERRADA", "ESCALAS"} - set(wb.sheetnames)
    if falta:
        raise ValueError(f"Faltan hojas en la maqueta: {sorted(falta)}")
    txt = lambda v: "" if v is None else str(v)  # concatenacion de Excel (&)

    # SEGMENTOS: PRODUCTO -> (SEGMENTO_ESPE, SEGMENTO_GEN). Primero cruce exacto (como XLOOKUP); si no cruza, por
    # clave normalizada ('Moto Razr 60 Ultra 5G 16/1TB' = 'Moto Razr 60 Ultra 16GB/1TB'): el DW escribe algunos
    # productos distinto a la hoja y asi no se pierden del segmento
    seg, seg_flex, ultra = {}, {}, set()
    for f in _filas(wb["SEGMENTOS"], 2):
        if f and f[0] is not None:
            seg.setdefault(txt(f[0]), (f[1], f[2]))
            seg_flex.setdefault(clave_producto(f[0]), (f[1], f[2]))
            if len(f) > 3 and txt(f[3]).strip().upper() == "ULTRA PREMIUM":  # columna SEGMENTO_NIVEL (usuario 30/10/2026)
                ultra.add(clave_producto(f[0]))
    es_ultra = lambda prod: clave_producto(prod) in ultra

    # MOTOTALK crudo (hoja de la maqueta, o la descarga del DW ya en memoria)
    if mototalk_df is not None:
        enc = [str(c) for c in mototalk_df.columns]
        filas = list(mototalk_df.astype(object).where(mototalk_df.notna(), None).itertuples(index=False, name=None))
        mototalk_origen = f"parquet del DW ({len(filas)} filas)"
    else:
        enc, filas = _tabla(wb["MOTOTALK"], 1)
        mototalk_origen = "hoja MOTOTALK de la maqueta"
    i = {n: enc.index(n) for n in ("Fecha de encuesta", "Día del mes", "Mes", "Id de empleado", "Nombre del empleado",
                                   "Product Category", "Nombre del punto de venta", "Bandeira", "Ventas Online",
                                   "Ventas Retroactivas")}
    reg = []
    for f in filas:
        if not f or f[i["Nombre del empleado"]] is None:
            continue
        try:
            fecha = pd.Timestamp(int(txt(f[i["Fecha de encuesta"]]).strip()[-4:]), int(f[i["Mes"]]), int(f[i["Día del mes"]]))
        except (TypeError, ValueError):
            continue
        num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0  # SUM ignora texto y vacios
        cat = txt(f[i["Product Category"]])
        esp, gen = seg.get(cat) or seg_flex.get(clave_producto(cat), (None, "NO APLICA"))
        reg.append((f[i["Id de empleado"]], " ".join(txt(f[i["Nombre del empleado"]]).split()),
                    txt(f[i["Bandeira"]]), txt(f[i["Nombre del punto de venta"]]),
                    num(f[i["Ventas Online"]]) + num(f[i["Ventas Retroactivas"]]), fecha, gen, esp,
                    txt(f[i["Product Category"]])))
    mt = pd.DataFrame(reg, columns=["id_empleado", "nombre", "operador", "pdv", "ventas", "fecha", "segmento", "grupo",
                                    "producto"])
    if mt.empty:
        raise ValueError("MOTOTALK sin filas")
    ids_empleado = dict(zip(mt["nombre"].map(_clave), mt["id_empleado"]))
    # Fuera de alcance (usuario, 29/10/2026): todo lo que en MOTOTALK tenga Bandeira RESELLER no entra en la alerta.
    # Las personas que solo venden ahi quedan listadas con motivo "fuera de alcance" (rastro), sin cuota ni comision.
    fuera_alcance = {x.strip().upper() for x in os.getenv("ALERTA_FUERA_ALCANCE", "RESELLER").split(",") if x.strip()}
    es_fuera = mt["operador"].str.upper().isin(fuera_alcance)
    solo_fuera = sorted(set(mt.loc[es_fuera, "nombre"]) - set(mt.loc[~es_fuera, "nombre"]))
    ventas_fuera = float(mt.loc[es_fuera, "ventas"].sum())
    mt = mt[~es_fuera].copy()
    if mt.empty:
        raise ValueError("MOTOTALK sin filas dentro del alcance")
    mt["ID"] = mt["operador"] + mt["pdv"]
    mt["fuente"] = "Mototalk"  # rastro: de donde sale cada fila de venta (Mototalk u operador)

    # Fecha de corte (CONTROL_VENTA_DIARIA = MAX(Mototalk) vs MAX(FECHA_ULTIMA_DATA))
    cerradas = [f[1] for f in _filas(wb["CONTROL_VENTA_CERRADA"], 2) if f and hasattr(f[1], "year")]
    fc = pd.Timestamp(max([mt["fecha"].max()] + [pd.Timestamp(x) for x in cerradas])).normalize()
    if corte is not None:
        fc = min(fc, pd.Timestamp(corte).normalize())
    # (ids_empleado se calcula antes del filtro de alcance)
    # Promotor -> PDV (tabla dinamica COBERTURA): todas sus combinaciones operador/PDV del mes
    pdvs = mt.drop_duplicates(["nombre", "operador", "pdv"]).groupby("nombre")[["operador", "pdv"]] \
             .apply(lambda d: list(zip(d["operador"], d["pdv"]))).to_dict()
    # 18/11/2026 (caso Peter Zambrano: marco 1 dia en Angamos y desde el 5/11 en Puruchuco; la alerta le sumaba las dos tiendas):
    # CAMBIO DE TIENDA = una tienda cuya ultima marca es anterior a la primera marca de otra tienda del mismo promotor. Esa tienda
    # ya no es suya y sale de su alerta. Los rotativos que alternan tiendas (rangos de fechas que se cruzan) no cambian.
    # Solo la alerta diaria (main.py, explicar_comision.py) lo activa; el cierre de mes no cambia.
    pdvs, dejados = pdvs_vigentes(mt[mt["fecha"] <= fc], pdvs) if cambio_tienda else (pdvs, {})
    # 27/11/2026 (usuario, caso Calle): "no se considera la tienda donde fue SOPORTE" = tienda con <= 20% de sus dias marcados,
    # si tiene tienda principal (>= 50%). Si rota (sin principal), cuentan todas. Misma regla que cierre_dias.
    if cambio_tienda and not mt.empty:
        dm_ = mt[mt["fecha"] <= fc].groupby(["nombre", "operador", "pdv"])["fecha"].nunique()
        for nombre, lista in list(pdvs.items()):
            u = sorted(set(lista))
            if len(u) < 2:
                continue
            nd = {k: int(dm_.get((nombre,) + k, 0)) for k in u}
            tot, mayor = sum(nd.values()), max(u, key=lambda k: nd[k])
            if tot and nd[mayor] >= 0.5 * tot:
                fuera = {k for k in u if k != mayor and nd[k] <= 0.2 * tot}
                if fuera:
                    pdvs[nombre] = [k for k in lista if k not in fuera]
                    dejados.setdefault(nombre, []).extend(f"{op} {pv} (soporte, {nd[(op, pv)]} dias)" for op, pv in sorted(fuera))

    # DICCIONARIO PDVS: SUB OPERADOR & PDV OPERADOR -> PDV MOTOTALK
    dic, dic_op, dic_n, dic_ci = {}, {}, {}, {}  # SUB OPERADOR + PDV OPERADOR (como la maqueta), OPERADOR + PDV OPERADOR (retail) y normalizado
    for f in _filas(wb["DICCIONARIO PDVS"], 2):
        if f and f[2] is not None:
            dic.setdefault(txt(f[1]) + txt(f[2]), txt(f[4]))
            dic_ci.setdefault(_clave(f[1]) + "|" + _clave(f[2]), txt(f[4]))  # CUOTA: igual que dic, sin mayusculas (XLOOKUP)
            dic_op.setdefault(txt(f[0]) + txt(f[2]), txt(f[4]))
            for a in (txt(f[1]), txt(f[0])):  # VENTA_OPERADOR: sin distinguir mayusculas ni espacios, y tambien por nombre Mototalk
                dic_n.setdefault(_clave(a) + "|" + _clave(f[2]), txt(f[4]))
                if f[4] and "NO REGISTRADO" not in txt(f[4]).upper():
                    dic_n.setdefault(_clave(a) + "|" + _clave(f[4]), txt(f[4]))

    # Venta CERRADA del operador (hoja VENTA_OPERADOR): reemplaza a Mototalk hasta su FECHA_ULTIMA_DATA
    # (CONTROL_VENTA_CERRADA); desde el dia siguiente manda Mototalk. Solo para los operadores que traen datos.
    cierre = {txt(f[0]).upper(): pd.Timestamp(f[1]) for f in _filas(wb["CONTROL_VENTA_CERRADA"], 2)
              if f and f[0] and hasattr(f[1], "year")}
    mt_crudo, op_df = mt.copy(), None  # rastro para reporte_mototalk_vs_operador.py (31/10/2026): Mototalk completo y venta del operador, antes del reemplazo
    fuente_ventas = "Mototalk (VENTA_OPERADOR sin datos)"
    venta_operador_info = {"filas": 0, "unidades": 0.0, "cierres": {}, "sin_pdv": {}, "sin_modelo": {}, "avisos": []}
    # 13/11/2026: la hoja VENTA_OPERADOR es la venta CERRADA del operador y manda en sus meses. Otras pestanas cuyo nombre empiece
    # con VENTA_OPERADOR (p. ej. VENTA_OPERADOR_MES) traen la venta del mes en curso: entran solo en meses que la cerrada no tiene.
    # Columnas como las manda el operador (29/10/2026): OPERADOR, MODELO, PDV, Ventas, PERIODO, SUB-OPERADOR (o sinonimos)
    sinon = {"OPERADOR": ["OPERADOR"], "PDV": ["PDV", "TIENDA", "PUNTO DE VENTA"], "MODELO": ["MODELO", "PRODUCTO"],
             "FECHA": ["FECHA", "PERIODO", "DIA"], "CANTIDAD": ["CANTIDAD", "VENTAS", "UNIDADES", "CANT"],
             "SUB-OPERADOR": ["SUB-OPERADOR", "SUB OPERADOR", "SUBOPERADOR", "CADENA"]}
    hojas_vo = sorted((n for n in wb.sheetnames if n.strip().upper().startswith("VENTA_OPERADOR")),
                      key=lambda n: n.strip().upper() != "VENTA_OPERADOR")  # la cerrada primero
    vo, meses_cerrados = [], set()  # vo = [(columnas, fila, fecha)] de todas las pestanas
    for hoja in hojas_vo:
        filas = [f for f in _filas(wb[hoja], 1) if f and any(v is not None for v in f)]
        if len(filas) < 2:
            continue
        enc = [txt(c).strip().upper() for c in filas[0]]
        k = {c: next((enc.index(n) for n in nombres if n in enc), None) for c, nombres in sinon.items()}
        falta_col = [c for c in COLUMNAS_OPERADOR if k[c] is None]
        if falta_col:
            raise ValueError(f"{hoja}: faltan columnas {falta_col} (se esperan {COLUMNAS_OPERADOR} o sinonimos PERIODO/Ventas)")
        cerrada = hoja.strip().upper() == "VENTA_OPERADOR"
        for f in filas[1:]:
            fecha = fecha_operador(f[k["FECHA"]])
            if pd.isna(fecha):
                continue
            if cerrada:
                meses_cerrados.add((fecha.year, fecha.month))
            elif (fecha.year, fecha.month) in meses_cerrados:
                continue
            vo.append((k, f, fecha))
    if vo:
        # DICCIONARIO PRODUCTOS (hoja opcional): nombre del operador -> producto homologado -> SEGMENTOS por clave de modelo
        homol = {}
        if "DICCIONARIO PRODUCTOS" in wb.sheetnames:
            homol = {" ".join(txt(f[0]).upper().split()): txt(f[1]) for f in _filas(wb["DICCIONARIO PRODUCTOS"], 2) if f and f[0] and f[1]}
        seg_modelo = {clave_modelo(p): (esp, gen) for p, (esp, gen) in seg.items()}
        seg_nombre = {clave_modelo(p): p for p in seg}
        reg, sin_pdv, sin_modelo, ultima = [], {}, {}, {}
        for k, f, fecha in vo:
            op = txt(f[k["OPERADOR"]]).strip().upper()
            cant = cantidad_operador(f[k["CANTIDAD"]])
            if not op or not cant:
                continue
            ultima[op] = max(ultima.get(op, fecha), fecha)
            sub = txt(f[k["SUB-OPERADOR"]]).strip() if k["SUB-OPERADOR"] is not None and f[k["SUB-OPERADOR"]] else op
            pdv_txt = txt(f[k["PDV"]]).strip()
            pdv_mt = (dic.get(sub + pdv_txt) or dic.get(op + pdv_txt) or dic_op.get(op + pdv_txt)
                      or dic_n.get(_clave(sub) + "|" + _clave(pdv_txt)) or dic_n.get(_clave(op) + "|" + _clave(pdv_txt)))
            if pdv_mt is None or "NO REGISTRADO" in pdv_mt.upper():
                sin_pdv[(sub, pdv_txt)] = sin_pdv.get((sub, pdv_txt), 0) + cant
                continue
            modelo_txt = txt(f[k["MODELO"]]).strip()
            homologado = homol.get(" ".join(modelo_txt.upper().split()), modelo_txt)
            km = clave_modelo(homologado)
            if km not in seg_modelo:
                km2 = clave_modelo(modelo_txt)
                if km2 in seg_modelo:
                    km = km2
                else:  # accesorio, otra marca o edicion especial: no entra en vendidos ni en grupos
                    sin_modelo[homologado] = sin_modelo.get(homologado, 0) + cant
                    continue
            esp, gen = seg_modelo[km]
            reg.append((None, "", op, pdv_mt, cant, fecha.normalize(), gen, esp, seg_nombre[km]))
        op_df = pd.DataFrame(reg, columns=[c for c in mt.columns if c not in ("ID", "fuente")])
        op_df["fuente"] = "operador " + op_df["operador"] if len(op_df) else ""
        # Regla del usuario (29/10/2026): POR TIENDA, lo que el operador reporta (campo fecha) es la verdad; despues de la
        # ultima fecha reportada para esa tienda manda Mototalk. No hay fechas de corte por operador:
        # CONTROL_VENTA_CERRADA es solo registro.
        partes = []
        if len(op_df):
            op_df["ID"] = op_df["operador"] + op_df["pdv"]
            ultima_tienda = op_df.groupby("ID")["fecha"].max()
            mt_id = mt["operador"].str.upper() + mt["pdv"]
            reemplazada = mt_id.map(ultima_tienda)
            quitadas = mt[reemplazada.notna() & (mt["fecha"] <= reemplazada)]
            venta_operador_info["mototalk_reemplazado"] = {"filas": int(len(quitadas)), "unidades": float(quitadas["ventas"].sum()),
                                                           "tiendas": int(ultima_tienda.size)}
            mt = mt[~(reemplazada.notna() & (mt["fecha"] <= reemplazada))]
            mt = pd.concat([mt, op_df], ignore_index=True)
            for op in sorted(op_df["operador"].unique()):
                u = ultima[op]
                partes.append(f"{op} por tienda hasta su ultima fecha reportada (max {u:%d/%m})")
                venta_operador_info["cierres"][op] = f"max {u:%Y-%m-%d}"
                control = cierre.get(op)
                if control is not None and control.normalize() != u.normalize():
                    venta_operador_info["avisos"].append(f"{op}: CONTROL_VENTA_CERRADA dice {control:%d/%m}; la data llega al {u:%d/%m} (solo registro)")
            fuente_ventas = ", ".join(partes) + "; Mototalk para lo demas"
        venta_operador_info.update({"filas": int(len(op_df)), "unidades": float(op_df["ventas"].sum()) if len(op_df) else 0.0,
                                    "sin_pdv": sin_pdv, "sin_modelo": sin_modelo})
    ini_mes = fc.replace(day=1)  # 11/11/2026: solo ventas del mes del corte (la VENTA_OPERADOR de octubre no entra en noviembre)
    if op_df is not None and len(op_df):
        del_mes = op_df[(op_df["fecha"] >= ini_mes) & (op_df["fecha"] <= fc)]
        venta_operador_info.update({"filas": int(len(del_mes)), "unidades": float(del_mes["ventas"].sum())})
        if del_mes.empty:
            venta_operador_info["avisos"].insert(0, f"VENTA_OPERADOR sin filas de {fc:%m/%Y}: el mes va solo con Mototalk")
            fuente_ventas = f"Mototalk (VENTA_OPERADOR sin datos de {fc:%m/%Y})"
    if solo_operador:  # 13/11/2026, cierre de mes (usuario): SOLO venta del operador; Mototalk no suma (tienda sin operador = 0)
        quitadas = mt[~mt["fuente"].astype(str).str.startswith("operador") & (mt["fecha"] >= ini_mes) & (mt["fecha"] <= fc)]
        venta_operador_info["mototalk_no_usado_cierre"] = {"filas": int(len(quitadas)), "unidades": float(quitadas["ventas"].sum())}
        mt = mt[mt["fuente"].astype(str).str.startswith("operador")]
        fuente_ventas = "SOLO venta cerrada del operador (cierre de mes); Mototalk no se usa"
    mt = mt[(mt["fecha"] >= ini_mes) & (mt["fecha"] <= fc)]
    mt["nivel"] = ["ULTRA PREMIUM" if es_ultra(p) else "" for p in mt["producto"]]
    ventas_rastro = mt.copy()  # r.attrs["ventas"]: fila a fila, con fuente (para explicar_comision.py)

    # CUOTA crudo: OPERADOR, MODELO, PDV, CUOTA, PERIOD START, PERIOD END, SUB-OPERADOR ... variable_fija (K)
    reg = []
    filas_cuota = [f for f in _filas(wb["CUOTA"], 2) if f and f[1] is not None and f[2] is not None]
    # 11/11/2026: la hoja CUOTA acumula meses (Peter agrega noviembre debajo de octubre): solo entran las del mes del corte
    # (PERIOD END, columna F). Filas sin fecha entran siempre (maquetas antiguas).
    filas_cuota = [f for f in filas_cuota if not hasattr(f[5], "year") or (f[5].year, f[5].month) == (fc.year, fc.month)]
    if not filas_cuota:
        raise ValueError(f"CUOTA no tiene filas para {fc:%m/%Y} (PERIOD END): pegar las cuotas del mes")
    for f in filas_cuota:
        # 23/11/2026: sin distinguir mayusculas ni espacios, como el XLOOKUP de Excel ('BLAZEL AM CC MEGAPLAZA' = 'Blazel Am Cc Megaplaza')
        pdv_mt = dic.get(txt(f[6]) + txt(f[2])) or dic_ci.get(_clave(f[6]) + "|" + _clave(f[2]))
        esp, gen = seg.get(txt(f[1]), (None, None))
        # Llave = OPERADOR (columna A) + PDV MOTOTALK, igual que el ID de MOTOTALK (Bandeira + PDV). La maqueta usaba
        # SUB-OPERADOR y por eso RETAIL ("PLAZA VEA" + PDV) nunca cruzaba con "RETAIL" + PDV: 50 tiendas, 50 promotores
        # sin cuota (hallazgo 29/10/2026; el usuario confirmo que la alerta es para todos los que tienen cobertura).
        reg.append((txt(f[0]) + pdv_mt if pdv_mt is not None else None, txt(f[2]),
                    float(f[3]) if isinstance(f[3], (int, float)) else 0.0, f[10], gen, esp, txt(f[6]), txt(f[1])))
    cu = pd.DataFrame(reg, columns=["id", "pdv_cuota", "cuota", "variable_fija", "segmento", "grupo", "sub_operador", "modelo"])
    sin_cruce_filas = cu[cu["id"].isna()].groupby(["sub_operador", "pdv_cuota"])["cuota"].sum().reset_index().values
    prem = cu[cu["segmento"] == "PREMIUM"].groupby("pdv_cuota")["cuota"].sum()  # SUMIFS por PDV (columna C)
    cu["cuota_premium"] = cu["pdv_cuota"].map(prem).fillna(0)
    ult = cu[[es_ultra(m) for m in cu["modelo"]]].groupby("pdv_cuota")["cuota"].sum()
    cu["cuota_ultra"] = cu["pdv_cuota"].map(ult).fillna(0)
    sin_cruce = int(cu["id"].isna().sum())
    cu = cu[cu["id"].notna()]

    # ESCALAS y borrador_pesos
    # 11/11/2026: estructural. Si el mes del corte no tiene filas propias en ESCALAS / PESOS_ALERTA, hereda el ultimo mes cargado
    # anterior (p. ej. noviembre usa las de octubre) y lo deja en PARAMETROS. Si el mes trae sus filas, mandan esas.
    ym = lambda m: (m.year, m.month) if hasattr(m, "year") else None
    vigente = lambda meses: max((m for m in meses if m and m <= (fc.year, fc.month)), default=None)
    rastro = lambda m: "sin columna MES" if m is None else (f"{m[1]:02d}/{m[0]}" + ("" if m == (fc.year, fc.month) else f" (heredadas: {fc:%m/%Y} no tiene filas propias)"))
    esc = [f for f in _filas(wb["ESCALAS"], 2) if f and f[4] is not None and f[5]]
    mes_esc = vigente({ym(f[6]) for f in esc if len(f) > 6})  # columna MES (G)
    escalas = [(str(f[5]).upper(), f[2] or 0, f[3] if f[3] is not None else math.inf, f[4]) for f in esc
               if ym(f[6] if len(f) > 6 else None) in (None, mes_esc)]
    if not escalas:  # 02/11/2026: sin escalas la comision saldria 0 y se enviaria mal; se frena el calculo (y el envio)
        raise ValueError(f"ESCALAS no tiene filas para {fc:%m/%Y} ni de un mes anterior (columna MES)")
    pesos, mes_pesos = dict(PESOS), None
    if "PESOS_ALERTA" in wb.sheetnames:  # MES | GRUPO | PESO | TOPE: filas del mes del corte o, si no hay, del ultimo mes anterior
        filas_p = [f for f in _filas(wb["PESOS_ALERTA"], 2)
                   if f and ym(f[0]) and f[1] and isinstance(f[2], (int, float)) and isinstance(f[3], (int, float))]
        mes_pesos = vigente({ym(f[0]) for f in filas_p})
        pesos = {txt(f[1]): (float(f[2]), float(f[3])) for f in filas_p if ym(f[0]) == mes_pesos}
        if not pesos:
            raise ValueError(f"PESOS_ALERTA no tiene pesos para {fc:%m/%Y} ni de un mes anterior")
    grupos = list(pesos)
    tel_hoja = None  # hoja TELEFONOS de la maqueta (nombre del empleado | telefono): reemplaza a telefonos.xlsx
    if "TELEFONOS" in wb.sheetnames:
        tel_hoja = {_clave(f[0]): f[1] for f in _filas(wb["TELEFONOS"], 2) if f and f[0] and f[1] not in (None, "")}
    wb.close()

    dias = max(int(np.busday_count(fc.date(), (fc + pd.offsets.MonthEnd(0) + pd.Timedelta(days=1)).date(),
                                   weekmask=DIAS_LABORABLES)), 1)
    venta_grupo = mt.groupby(["ID", "grupo"])["ventas"].sum()
    venta_pdv = mt.groupby("ID")["ventas"].sum()
    premium_pdv = mt[mt["segmento"] == "PREMIUM"].groupby("ID")["ventas"].sum()
    ultra_pdv = mt[mt["nivel"] == "ULTRA PREMIUM"].groupby("ID")["ventas"].sum()
    cuota_grupo = cu.groupby(["id", "grupo"])["cuota"].sum()
    cuota_pdv = cu.groupby("id")["cuota"].sum()
    primero = cu.drop_duplicates("id").set_index("id")

    def variable_de(clave, operador, vend):
        """mapping!G11/G12: escala del operador por rango de venta; si no, variable fija de CUOTA; si no, 500.
        27/11/2026 (usuario): las 2 KONECTA de Movistar estan CLUSTERIZADAS (hoja Cluster de Peter): van con su variable de
        cluster aunque Movistar tenga escala; "lo demas si aplica Movistar"."""
        op = operador.upper()
        cl = next((v for k, v in CLUSTER_CON_ESCALA.items() if k in str(clave).upper()), None)
        if cl:
            return float(cl), "cluster (hoja Cluster de Peter)"
        escala = next(((d, h, v) for o, d, h, v in escalas if o == op and d <= vend <= h), None)
        if escala:
            return escala[2], f"escala {op} {escala[0]}-{escala[1]}"
        fija = pd.to_numeric(primero["variable_fija"].get(clave), errors="coerce") if clave in primero.index else None
        ok_fija = fija is not None and not pd.isna(fija) and fija > 0
        return (float(fija), "variable fija (CUOTA)") if ok_fija else (VARIABLE_DEFECTO, "por defecto 500")

    def calcular_pdv(nombre, clave, pdv, variable, peso_pdv):
        """Una tienda con la escala completa (filas 16-20 de mapping). peso_pdv = cuota de la tienda / cuota total del
        promotor (1 para un fijo): la comision de la tienda entra ponderada por su cuota (regla de rotativos, 29/10/2026)."""
        cuota, vend = float(cuota_pdv.get(clave, 0)), float(venta_pdv.get(clave, 0))           # mapping!E5, G5
        c_prem = float(primero["cuota_premium"].get(clave, 0) or 0) if clave in primero.index else 0.0  # E6
        v_prem = float(premium_pdv.get(clave, 0))                                               # G6
        c_ult = float(primero["cuota_ultra"].get(clave, 0) or 0) if clave in primero.index else 0.0
        v_ult = float(ultra_pdv.get(clave, 0))
        avance = vend / cuota if cuota else 0.0                                                  # H5
        comision = 0.0
        for g in grupos:                                                                         # filas 16-20
            cg, vg = float(cuota_grupo.get((clave, g), 0)), float(venta_grupo.get((clave, g), 0))
            peso, tope = pesos[g]
            n = min(vg / cg, tope) if cg else None                                               # N
            q = n * peso * variable if n is not None and avance >= UMBRAL and n >= UMBRAL else 0.0  # Q
            comision += q * peso_pdv
            if cg or vg:
                detalle.append({"id_promotor": None, "nombre": nombre, "pdv": pdv, "peso_pdv": round(peso_pdv, 4),
                                "grupo": g, "venta": vg, "cuota": cg, "tope": tope, "peso": peso, "cumplimiento": n,
                                "comision_base": n * peso * variable if n is not None else 0.0,
                                "comision_proyectada": q * peso_pdv,
                                "nota": "" if cg else "venta sin cuota del grupo (Excel: #DIV/0!)"})
        return cuota, vend, c_prem, v_prem, avance, comision, c_ult, v_ult

    # DUAL (usuario, 29/10/2026): 5 tiendas Entel con 2 promotores asignados (uno es soporte; la tienda esta cubierta si
    # esta al menos uno). Ambos cobran lo mismo y se pagan las dos comisiones: la venta siempre es el total de la
    # tienda, asi que el calculo por tienda ya da el mismo resultado a los dos. Lista en DUALES (o env ALERTA_DUALES).
    duales = {x.strip().upper() for x in os.getenv("ALERTA_DUALES", "").split(",") if x.strip()} or DUALES
    fijos_por_tienda = {}
    for lista in pdvs.values():
        u = sorted(set(lista))
        if len(u) == 1:
            fijos_por_tienda[u[0][0] + u[0][1]] = fijos_por_tienda.get(u[0][0] + u[0][1], 0) + 1

    out, detalle = [], []
    for nombre, lista in sorted(pdvs.items()):
        unicos = sorted(set(lista))
        # Tiendas con cuota del promotor; la principal es la de mayor cuota (desempate alfabetico)
        con_cuota = sorted([(op, pv) for op, pv in unicos if float(cuota_pdv.get(op + pv, 0)) > 0],
                           key=lambda x: (-float(cuota_pdv.get(x[0] + x[1], 0)), x))
        operador, pdv = con_cuota[0] if con_cuota else unicos[0]
        clave = operador + pdv
        cuota_total = sum(float(cuota_pdv.get(op + pv, 0)) for op, pv in con_cuota)
        vend_principal = float(venta_pdv.get(clave, 0))
        variable, origen = variable_de(clave, operador, vend_principal)
        # 27/11/2026 (usuario, caso Juan Huaman): varias tiendas de su cobertura, mismo operador con escala -> "se le mide por el
        # acumulado": escala con la venta de todas sus tiendas (como el archivo final de Peter, "escala por venta acumulada").
        ops_c = {op for op, _ in con_cuota}
        if len(con_cuota) > 1 and len(ops_c) == 1 and origen.startswith("escala"):
            vend_acum = sum(float(venta_pdv.get(op + pv, 0)) for op, pv in con_cuota)
            variable, origen = variable_de(clave, operador, vend_acum)
            origen += f" | venta acumulada de {len(con_cuota)} PDV ({vend_acum:,.0f})"
        if len(con_cuota) <= 1:                                                                  # fijo (o sin cuota)
            cuota, vend, c_prem, v_prem, avance, comision, c_ult, v_ult = calcular_pdv(nombre, clave, pdv, variable, 1.0)
        else:                                                                                    # rotativo: promedio ponderado por cuota
            cuota = vend = c_prem = v_prem = comision = c_ult = v_ult = 0.0
            for op, pv in con_cuota:
                w = float(cuota_pdv.get(op + pv, 0)) / cuota_total
                c, v, cp, vp, _, com, cu_, vu_ = calcular_pdv(nombre, op + pv, pv, variable, w)
                cuota, vend, c_prem, v_prem, comision = cuota + c, vend + v, c_prem + cp, v_prem + vp, comision + com
                c_ult, v_ult = c_ult + cu_, v_ult + vu_
            avance = vend / cuota if cuota else 0.0
            origen += f" | ponderado por cuota en {len(con_cuota)} PDV"
        motivo = []
        if not cuota:
            motivo.append("cuota 0 o PDV sin cruce en CUOTA")
        # Tipos de cobertura (usuario, 29/10/2026): FIJO = 1 tienda; HALF = 2 tiendas, 1 promotor; CROSS = ruta, 3 o mas
        en_dual = [pv for op, pv in unicos if op.upper() == "ENTEL" and pv.upper() in duales]
        if len(unicos) <= 1:
            n_fijos = fijos_por_tienda.get(unicos[0][0] + unicos[0][1], 1)
            if en_dual:
                cobertura = "DUAL"
            elif n_fijos >= 2:
                cobertura = f"FIJO (comparte tienda con {n_fijos - 1})"
            else:
                cobertura = "FIJO"
        else:
            tipo = "HALF" if len(unicos) == 2 else "CROSS"
            cobertura = f"{tipo} ({len(unicos)} PDV, {len(con_cuota)} con cuota)" + (f" + soporte DUAL en {', '.join(en_dual)}" if en_dual else "")
        if nombre in dejados:
            cobertura += f" | cambio de tienda, ya no cuenta: {', '.join(dejados[nombre])}"
        resto = max(cuota - vend, 0) / dias, max(c_prem - v_prem, 0) / dias                      # E8, G8
        idp = str(ids_empleado.get(_clave(nombre), "")) or _clave(nombre)
        for d in detalle:
            if d["id_promotor"] is None:
                d["id_promotor"] = idp
        out.append({
            "id_promotor": idp, "nombre": nombre,
            "nombre_pila": nombre_pila(nombre), "operador": operador, "pdv": pdv, "fecha_corte": fc,
            "cobertura": cobertura, "pdvs": " | ".join(f"{op} {pv}" for op, pv in unicos),
            "cuota_pdv": int(round(cuota)), "vendidos_pdv": int(round(vend)),
            "cuota_premium": int(round(c_prem)), "vendido_premium": int(round(v_prem)),
            "cuota_ultra": int(round(c_ult)), "vendido_ultra": int(round(v_ult)),
            "avance_pdv": avance, "variable_soles": float(variable), "origen_variable": origen,
            "comision_acum": round(comision, 2), "comision_acum_txt": f"{comision:,.0f}", "dias_restantes": dias,
            "ratio_gen_exacto": round(resto[0], 4), "ratio_premium_exacto": round(resto[1], 4),
            "ratio_proy_gen": math.ceil(resto[0]), "ratio_proy_premium": math.ceil(resto[1]),
            "motivo_exclusion": ", ".join(motivo),
        })
    for nombre in solo_fuera:
        idp = str(ids_empleado.get(_clave(nombre), "")) or _clave(nombre)
        out.append({"id_promotor": idp, "nombre": nombre, "nombre_pila": nombre_pila(nombre), "operador": "RESELLER",
                    "pdv": "", "fecha_corte": fc, "cobertura": "FUERA DE ALCANCE (RESELLER)", "pdvs": "",
                    "cuota_pdv": 0, "vendidos_pdv": 0, "cuota_premium": 0, "vendido_premium": 0, "cuota_ultra": 0, "vendido_ultra": 0, "avance_pdv": 0.0,
                    "variable_soles": 0.0, "origen_variable": "fuera de alcance", "comision_acum": 0.0,
                    "comision_acum_txt": "0", "dias_restantes": dias, "ratio_gen_exacto": 0.0, "ratio_premium_exacto": 0.0,
                    "ratio_proy_gen": 0, "ratio_proy_premium": 0,
                    "motivo_exclusion": "fuera de alcance: " + "/".join(sorted(fuera_alcance))})
    r = pd.DataFrame(out)
    r.attrs["fuente_ventas"] = fuente_ventas
    r.attrs["venta_operador"] = venta_operador_info
    r.attrs["mototalk_crudo"] = mt_crudo
    r.attrs["venta_operador_df"] = op_df
    r.attrs["fuera_alcance"] = {"bandeiras": sorted(fuera_alcance), "personas": solo_fuera, "ventas": ventas_fuera}
    r.attrs["cuota_sin_cruce"] = sin_cruce  # filas de CUOTA cuyo PDV no esta en DICCIONARIO PDVS (#N/A en Excel)
    # Lo que por diseño no cruza (para la hoja NO_CRUZA de la salida)
    con_cuota = set(cuota_pdv.index)
    no_cruza = [{"tipo": "VENTA_OPERADOR PDV sin DICCIONARIO PDVS", "detalle": f"{s} | {p}", "valor": c}
                for (s, p), c in sorted(venta_operador_info["sin_pdv"].items(), key=lambda x: -x[1])]
    no_cruza += [{"tipo": "VENTA_OPERADOR modelo fuera de SEGMENTOS (accesorio/otra marca): no cuenta", "detalle": m, "valor": c}
                 for m, c in sorted(venta_operador_info["sin_modelo"].items(), key=lambda x: -x[1])]
    no_cruza += [{"tipo": "CUOTA sin PDV en DICCIONARIO PDVS", "detalle": f"{s} | {p}", "valor": c}
                for s, p, c in sin_cruce_filas]
    no_cruza += [{"tipo": "PDV con ventas y sin cuota", "detalle": k, "valor": v}
                 for k, v in venta_pdv.items() if k not in con_cuota]
    sin_seg = mt[mt["grupo"].isna() & (mt["segmento"] != "NO APLICA")].groupby("producto")["ventas"].sum()
    no_cruza += [{"tipo": "Producto PREMIUM/VOLUMEN sin grupo", "detalle": k, "valor": v} for k, v in sin_seg.items()]
    nap = mt[mt["segmento"] == "NO APLICA"].groupby("producto")["ventas"].sum()
    no_cruza += [{"tipo": "Producto fuera de SEGMENTOS (cuenta en vendidos, no en grupos)", "detalle": k, "valor": v}
                 for k, v in nap.items() if v]
    r.attrs["detalle"] = pd.DataFrame(detalle)
    r.attrs["ventas"] = ventas_rastro
    r.attrs["cuota_detalle"] = cu
    r.attrs["escalas"] = pd.DataFrame(escalas, columns=["operador", "desde", "hasta", "variable"])
    # 27/11/2026: variable de CADA PDV (misma regla que la del promotor), para el cierre con cambio de tienda
    ops_esc = {e[0] for e in escalas}  # la llave es OPERADOR + PDV pegados
    r.attrs["variable_pdv"] = {k: variable_de(k, next((o for o in ops_esc if str(k).upper().startswith(o)), ""), float(venta_pdv.get(k, 0)))[0]
                               for k in primero.index}
    r.attrs["pesos"] = pesos
    r.attrs["no_cruza"] = pd.DataFrame(no_cruza, columns=["tipo", "detalle", "valor"])
    r.attrs["parametros"] = pd.DataFrame(
        [("fecha_corte", f"{fc:%d/%m/%Y}"), ("fuente de ventas", fuente_ventas), ("origen de MOTOTALK", mototalk_origen),
         ("fuera de alcance (Bandeira)", ", ".join(sorted(fuera_alcance)) + f" | personas solo ahi: {len(solo_fuera)} | ventas excluidas: {ventas_fuera:.0f}"),
         ("tiendas DUAL", ", ".join(sorted(duales))),
         ("venta operador (filas | unidades que entran)", f"{venta_operador_info['filas']} | {venta_operador_info['unidades']:.0f}"),
         ("venta operador: regla", "por tienda: hasta la ultima fecha reportada por el operador manda el operador; despues, Mototalk"),
         ("venta operador: ultima fecha reportada por operador", ", ".join(f"{k} {v}" for k, v in venta_operador_info["cierres"].items()) or "sin datos"),
         ("venta operador: Mototalk reemplazado (filas | unidades | tiendas)", " | ".join(f"{v:.0f}" if isinstance(v, float) else str(v) for v in venta_operador_info.get("mototalk_reemplazado", {}).values()) or "0"),
         ("venta operador: avisos", " / ".join(venta_operador_info["avisos"]) or "ninguno"),
         ("venta operador: unidades sin PDV | sin modelo", f"{sum(venta_operador_info['sin_pdv'].values()):.0f} | {sum(venta_operador_info['sin_modelo'].values()):.0f}"),("dias_restantes (lunes a domingo, corte y fin de mes incluidos)", dias),
         ("umbral avance general y por grupo", UMBRAL), ("variable por defecto", VARIABLE_DEFECTO),
         ("escalas: mes usado", rastro(mes_esc)),
         ("pesos: mes usado", rastro(mes_pesos) if mes_pesos else "respaldo del codigo (sin hoja PESOS_ALERTA)")]
        + [(f"peso | tope {g}", f"{p} | {t}") for g, (p, t) in pesos.items()], columns=["parametro", "valor"])
    r["telefono"] = pd.Series([np.nan] * len(r), index=r.index, dtype="object")
    r["telefono_invalido"], r["telefono_repetido"], r["cruce"] = "", False, ""
    if tel_hoja is not None:
        from alerta.fuente_alcances import _telefono
        for i, f in r.iterrows():
            v = tel_hoja.get(_clave(f["nombre"]))
            if v is not None:
                tel, inval = _telefono(v)
                r.at[i, "telefono"], r.at[i, "telefono_invalido"], r.at[i, "cruce"] = tel, inval, "hoja TELEFONOS"
        r["telefono_repetido"] = r["telefono"].notna() & r["telefono"].duplicated(keep=False)
    elif telefonos:
        from alerta.fuente_alcances import _cruzar_telefonos
        r = _cruzar_telefonos(r, telefonos)
    return fc, r


def completos(r):
    """Con telefono valido y unico, promotor fijo y cuota > 0."""
    return r["telefono"].notna() & ~r["telefono_repetido"] & (r["motivo_exclusion"] == "")


def motivos(f):
    m = [f["motivo_exclusion"]] if f["motivo_exclusion"] else []
    if f["telefono_invalido"]:
        m.append("telefono invalido")
    elif pd.isna(f["telefono"]):
        m.append("sin telefono")
    if f["telefono_repetido"]:
        m.append("telefono repetido con otro promotor")
    return ", ".join(m)
