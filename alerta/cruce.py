"""Cruce simple entre bases de la maqueta: MOTOTALK (DW) vs TELEFONOS (personas) y MOTOTALK vs CUOTA + DICCIONARIO
PDVS (tiendas). Alimenta la hoja INCONSISTENCIAS del Excel entregable y el reporte_cruce.py. No pasa por el calculo."""
import pandas as pd

from alerta import fuente_maqueta


def cesados_limpios(fechas):
    """30/11/2026 (usuario, caso Vasquez Reyes Jeancarlos, cese 29/10): cesados (HC TOTAL) cuyo ultimo registro es de su fecha de
    cese o de antes: ya no son una inconsistencia. Si registro DESPUES del cese, o alguna fecha no se puede leer, se sigue mostrando.
    fechas = {persona: [fecha de cada registro]}."""
    from alerta import bases_rrhh
    ces = bases_rrhh.cesados()
    fin = {}
    for v in bases_rrhh.talent().values():
        n, f = fuente_maqueta._clave(v["nombre"]), pd.to_datetime(v["cese"], errors="coerce")
        if n in ces and not pd.isna(f):
            fin[n] = max(f, fin.get(n, f)).normalize()

    def fecha(x):
        return pd.to_datetime(x, format="%m-%d-%Y", errors="coerce") if isinstance(x, str) else pd.to_datetime(x, errors="coerce")

    return {pe for pe, fs in fechas.items()
            if pe in fin and fs and all(not pd.isna(d) and d.normalize() <= fin[pe] for d in map(fecha, fs))}


def cruce_bases(maqueta):
    """Cruce simple entre bases: MOTOTALK (DW) vs TELEFONOS (personas) y MOTOTALK vs CUOTA/DICCIONARIO (tiendas).
    Devuelve (conteos, inconsistencias) sin pasar por el calculo."""
    from openpyxl import load_workbook
    wb = load_workbook(maqueta, read_only=True, data_only=True)
    k = fuente_maqueta._clave

    def filas(hoja, fila_cab=1):
        ws = wb[hoja]
        it = ws.iter_rows(min_row=fila_cab, values_only=True)
        cab = [k(c) for c in next(it)]
        for f in it:
            if f and any(v not in (None, "") for v in f):
                yield dict(zip(cab, f))

    # MOTOTALK: personas y tiendas con registros en el mes
    mt_pers, mt_pdv, mt_pers_pdv, mt_fechas = {}, {}, {}, {}
    for f in filas("MOTOTALK"):
        pe, pd_ = k(f.get("NOMBRE DEL EMPLEADO")), k(f.get("NOMBRE DEL PUNTO DE VENTA"))
        if pe:
            mt_pers[pe] = mt_pers.get(pe, 0) + 1
            mt_fechas.setdefault(pe, []).append(f.get("FECHA DE ENCUESTA"))
        if pd_:
            mt_pdv[pd_] = mt_pdv.get(pd_, 0) + 1
        if pe and pd_:
            mt_pers_pdv.setdefault(pe, set()).add(pd_)
    # COBERTURA: tabla dinamica promotor x PDV (base de cobertura). CONTROL PRINCIPAL: no debe alejarse de MOTOTALK
    cob_pers, cob_pdv = set(), set()
    for f in filas("COBERTURA", 3):
        pe, pd_ = k(f.get("NOMBRE DEL EMPLEADO")), k(f.get("NOMBRE DEL PUNTO DE VENTA"))
        if pe and pe != "TOTAL GENERAL":
            cob_pers.add(pe)
        if pd_:
            cob_pdv.add(pd_)
    # solo si tampoco esta en COBERTURA (si esta en las dos, cruza y no se toca); sus PDV siguen en el control de tiendas
    limpios = cesados_limpios(mt_fechas) - cob_pers
    for pe in limpios:
        mt_pers.pop(pe), mt_pers_pdv.pop(pe, None)
    principal = []  # (Base, Tipo, Nombre, Detalle)
    for pe in sorted(set(mt_pers) - cob_pers):
        principal.append(("MOTOTALK", "Promotor en MOTOTALK que NO esta en COBERTURA", pe, f"registros: {mt_pers[pe]} | PDV: {', '.join(sorted(mt_pers_pdv.get(pe, [])))[:120]}"))
    for pe in sorted(cob_pers - set(mt_pers)):
        principal.append(("COBERTURA", "Promotor en COBERTURA sin registros en MOTOTALK", pe, ""))
    for pdv in sorted(set(mt_pdv) - cob_pdv):
        principal.append(("MOTOTALK", "PDV en MOTOTALK que NO esta en COBERTURA", pdv, f"registros: {mt_pdv[pdv]}"))
    for pdv in sorted(cob_pdv - set(mt_pdv)):
        principal.append(("COBERTURA", "PDV en COBERTURA sin registros en MOTOTALK", pdv, ""))
    control = [
        ("CONTROL PRINCIPAL: MOTOTALK vs COBERTURA", ""),
        ("Promotores en MOTOTALK", len(mt_pers)),
        ("Promotores en COBERTURA", len(cob_pers)),
        ("   Diferencia (solo en MOTOTALK / solo en COBERTURA)", f"{len(set(mt_pers) - cob_pers)} / {len(cob_pers - set(mt_pers))}"),
        ("PDV en MOTOTALK", len(mt_pdv)),
        ("PDV en COBERTURA", len(cob_pdv)),
        ("   Diferencia (solo en MOTOTALK / solo en COBERTURA)", f"{len(set(mt_pdv) - cob_pdv)} / {len(cob_pdv - set(mt_pdv))}"),
    ]
    # TELEFONOS: base de personas (talent manager)
    tel = {k(f.get("NOMBRE DEL EMPLEADO")): f.get("TELEFONO") for f in filas("TELEFONOS")
           if k(f.get("NOMBRE DEL EMPLEADO")) and k(f.get("NOMBRE DEL EMPLEADO")) not in limpios}
    # DICCIONARIO PDVS: (SUB OPERADOR, PDV OPERADOR) -> PDV MOTOTALK
    dic = {}
    for f in filas("DICCIONARIO PDVS"):
        dic[(k(f.get("SUB OPERADOR")), k(f.get("PDV OPERADOR")))] = k(f.get("PDV MOTOTALK"))
    # CUOTA: tiendas de retail con cuota en el mes
    cuota_pdv = {}
    for f in filas("CUOTA"):
        clave = (k(f.get("SUB-OPERADOR") or f.get("OPERADOR")), k(f.get("PDV")))
        if clave[1]:
            cuota_pdv[clave] = cuota_pdv.get(clave, 0) + (float(f.get("CUOTA") or 0))

    inc = []  # (Base, Tipo, Nombre, Detalle)
    for pe in sorted(set(mt_pers) - set(tel)):
        inc.append(("MOTOTALK", "Persona en MOTOTALK que no esta en TELEFONOS", pe, f"registros en el mes: {mt_pers[pe]} | PDV: {', '.join(sorted(mt_pers_pdv.get(pe, [])))[:120]}"))
    for pe in sorted(set(tel) - set(mt_pers)):
        inc.append(("TELEFONOS", "Persona en TELEFONOS sin registros en MOTOTALK este mes", pe, f"telefono: {tel[pe] or '-'}"))
    cuota_mt = set()
    for (op, pdv), c in sorted(cuota_pdv.items()):
        m = dic.get((op, pdv))
        if m is None:
            inc.append(("CUOTA", "Tienda de retail (CUOTA) que no esta en DICCIONARIO PDVS", f"{op} | {pdv}", f"cuota: {c:g}"))
        elif m == "" or m.startswith("NO REGISTRADO"):
            inc.append(("CUOTA", "Tienda de retail marcada NO REGISTRADO EN MOTOTALK en el diccionario", f"{op} | {pdv}", f"cuota: {c:g}"))
        elif m not in mt_pdv:
            inc.append(("CUOTA", "Nombre de tienda que NO CRUZA: el diccionario la manda a un PDV sin registros en MOTOTALK", f"{op} | {pdv}", f"diccionario -> '{m}' | cuota: {c:g}"))
            cuota_mt.add(m)
        else:
            cuota_mt.add(m)
    for pdv in sorted(set(mt_pdv) - cuota_mt):
        inc.append(("MOTOTALK", "Tienda con registros en MOTOTALK sin cuota en retail (CUOTA)", pdv, f"registros en el mes: {mt_pdv[pdv]}"))

    conteos = [
        ("Promotores segun MOTOTALK (con registros en el mes)", len(mt_pers)),
        ("Promotores segun TELEFONOS (base de personas)", len(tel)),
        ("   En MOTOTALK y no en TELEFONOS", len(set(mt_pers) - set(tel))),
        ("   En TELEFONOS y no en MOTOTALK", len(set(tel) - set(mt_pers))),
        ("Tiendas segun MOTOTALK (con registros en el mes)", len(mt_pdv)),
        ("Tiendas segun retail (CUOTA, operador + PDV)", len(cuota_pdv)),
        ("   Tiendas de CUOTA que cruzan con una tienda de MOTOTALK", len(cuota_mt & set(mt_pdv))),
        ("   Tiendas de CUOTA que NO cruzan (sin diccionario, NO REGISTRADO o nombre sin registros)", sum(1 for b, t, _, _ in inc if b == "CUOTA")),
        ("   Tiendas de MOTOTALK sin cuota en retail", len(set(mt_pdv) - cuota_mt)),
    ]
    cols = ["Base", "Tipo", "Nombre", "Detalle"]
    return control + [("", "")] + conteos, pd.DataFrame(principal, columns=cols), pd.DataFrame(inc, columns=cols)



def hoja_inconsistencias(xl, maqueta):
    """Hoja INCONSISTENCIAS del Excel entregable: SOLO el control COBERTURA vs MOTOTALK (promotores y PDV).
    Semaforo: OK si la diferencia no supera CRUCE_TOLERANCIA (por defecto 5%) de la cobertura; si no, REVISAR."""
    import os
    conteos, principal, _ = cruce_bases(maqueta)
    tol = float(os.getenv("CRUCE_TOLERANCIA", "0.05"))
    d = dict((k, v) for k, v in conteos if k)
    prom_mt, prom_cob = d["Promotores en MOTOTALK"], d["Promotores en COBERTURA"]
    pdv_mt, pdv_cob = d["PDV en MOTOTALK"], d["PDV en COBERTURA"]
    dif_prom, dif_pdv = abs(prom_mt - prom_cob), abs(pdv_mt - pdv_cob)
    ok = dif_prom <= tol * max(prom_cob, 1) and dif_pdv <= tol * max(pdv_cob, 1)
    cuadro = pd.DataFrame([
        ("CONTROL DE COBERTURA: lo coberturado (hoja COBERTURA) no debe alejarse de MOTOTALK", ""),
        ("Estado", "OK" if ok else "REVISAR"),
        (f"Tolerancia", f"{tol:.0%} de la cobertura"),
        ("", ""),
        ("Promotores en COBERTURA", prom_cob),
        ("Promotores en MOTOTALK", prom_mt),
        ("Diferencia de promotores", dif_prom),
        ("", ""),
        ("PDV en COBERTURA", pdv_cob),
        ("PDV en MOTOTALK", pdv_mt),
        ("Diferencia de PDV", dif_pdv),
    ], columns=["Control", "Valor"])
    cuadro.to_excel(xl, sheet_name="INCONSISTENCIAS", index=False)
    fila = len(cuadro) + 3
    pd.DataFrame([["DETALLE: quien o que PDV esta en una base y no en la otra"]]).to_excel(
        xl, sheet_name="INCONSISTENCIAS", index=False, header=False, startrow=fila)
    principal.to_excel(xl, sheet_name="INCONSISTENCIAS", index=False, startrow=fila + 1)
    ws = xl.sheets["INCONSISTENCIAS"]
    ws.freeze_panes = "A2"
    for col, ancho in zip("ABCD", (14, 80, 60, 90)):
        ws.column_dimensions[col].width = ancho
    return ok, dif_prom, dif_pdv, principal
