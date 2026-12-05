"""Cuota comparable con la venta de Mototalk: CADA TIENDA UNA SOLA VEZ (30/11/2026).

Error del 27/11: se sumaba la cuota por promotor y las tiendas con 2 promotores contaban doble (1,048 por dia en vez de 847);
Evelyn vio 86% cuando era 106%. La usan intradia.py y resumen_bf_tiendas.py. Si algo no cuadra, da error y el correo NO sale."""


class CuotaNoCuadra(Exception):
    pass


def por_tienda(r):
    """r = resultado de fuente_maqueta.leer. Devuelve (filas de CUOTA de las tiendas con promotor, {id de tienda: operador})."""
    op = {}
    for pdvs in r["pdvs"]:
        for par in str(pdvs).split(" | "):
            o, _, pdv = par.partition(" ")
            op[o + pdv] = o
    hoja = r.attrs["cuota_detalle"]
    cu = hoja[hoja["id"].isin(op)]
    validar(cu, hoja, cu.groupby(cu["id"].map(op))["cuota"].sum(), cu.groupby("grupo")["cuota"].sum())
    return cu, op


def validar(cu, hoja, q_cuenta, q_seg):
    total = cu["cuota"].sum()
    if total <= 0:
        raise CuotaNoCuadra("la cuota es 0")
    if cu.index.duplicated().any():
        raise CuotaNoCuadra("hay filas de la hoja CUOTA repetidas")
    if total > hoja["cuota"].sum() + 0.5:
        raise CuotaNoCuadra(f"la cuota usada ({total:,.0f}) supera la de la hoja CUOTA ({hoja['cuota'].sum():,.0f})")
    for nombre, q in (("cuenta", q_cuenta), ("segmento", q_seg)):
        if abs(q.sum() - total) > 0.5:
            raise CuotaNoCuadra(f"la cuota por {nombre} ({q.sum():,.0f}) no suma el total por tienda ({total:,.0f})")
