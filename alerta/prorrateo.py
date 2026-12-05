"""Prorrateo por dias efectivos para quien entra a mitad de mes (reemplazo). Regla del usuario, 29/10/2026:
"si uno renuncia y entra otro promotor, al segundo se le paga por los dias efectivos"; aprobado con la condicion de
trazabilidad total.

Regla aplicada (razonable y auditable):
  - Solo prorratea quien tiene ALTA en Mototalk (employee.createdAt, guardada en jerarquia.csv) dentro del mes del corte
    y no antes del dia 1. Quien ya existia (vacaciones, descanso medico, cambio de tienda) NO se prorratea.
  - dias_efectivos = del dia de alta al ultimo dia del mes, ambos incluidos. factor = dias_efectivos / dias_mes.
  - comision_acum = comision calculada x factor. Cuota, vendidos y proyeccion diaria no cambian (son de la tienda).
Rastro en CALCULOS: fecha_alta, dias_mes, dias_efectivos, factor_prorrateo, comision_sin_prorrateo.
"""
import pandas as pd

COLUMNAS = ["fecha_alta", "dias_mes", "dias_efectivos", "factor_prorrateo", "comision_sin_prorrateo"]


def factor(alta, fc):
    """(dias_mes, dias_efectivos, factor) para una fecha de alta y un corte. Sin alta en el mes -> factor 1."""
    fc = pd.Timestamp(fc).normalize()
    inicio, fin = fc.replace(day=1), fc + pd.offsets.MonthEnd(0)
    dias_mes = int((fin - inicio).days) + 1
    alta = pd.to_datetime(alta, errors="coerce")
    if pd.isna(alta):
        return dias_mes, dias_mes, 1.0
    alta = alta.normalize()
    if alta <= inicio or alta > fin:
        return dias_mes, dias_mes, 1.0
    efectivos = int((fin - alta).days) + 1
    return dias_mes, efectivos, round(efectivos / dias_mes, 4)


def aplicar(r, jer, fc):
    """Agrega las columnas de rastro y ajusta comision_acum / comision_acum_txt. jer: tabla de jerarquia con id_promotor y alta."""
    r = r.copy()
    altas = {}
    if jer is not None and "alta" in jer.columns:
        j = jer.dropna(subset=["id_promotor"])
        altas = dict(zip(j["id_promotor"].astype("Int64").astype(str), pd.to_datetime(j["alta"], errors="coerce")))
    ids = pd.to_numeric(r["id_promotor"], errors="coerce").astype("Int64").astype(str)
    filas = [factor(altas.get(i), fc) for i in ids]
    r["fecha_alta"] = [a.strftime("%Y-%m-%d") if pd.notna(a) else "" for a in (altas.get(i) for i in ids)]
    r["dias_mes"] = [f[0] for f in filas]
    r["dias_efectivos"] = [f[1] for f in filas]
    r["factor_prorrateo"] = [f[2] for f in filas]
    r["comision_sin_prorrateo"] = r["comision_acum"]
    # fraccion exacta de dias (el factor de la columna es solo informativo, redondeado a 4 decimales)
    r["comision_acum"] = (r["comision_sin_prorrateo"] * r["dias_efectivos"] / r["dias_mes"]).round(2)
    if "comision_acum_txt" in r.columns:
        r["comision_acum_txt"] = r["comision_acum"].map(lambda v: f"{v:,.0f}")
    return r


def resumen(r):
    n = int((r["factor_prorrateo"] < 1).sum())
    if not n:
        return "Prorrateo: ningun promotor con alta en el mes"
    dif = float((r["comision_sin_prorrateo"] - r["comision_acum"]).sum())
    return f"Prorrateo: {n} promotor(es) con alta en el mes | comision ajustada en S/ {dif:,.2f}"
