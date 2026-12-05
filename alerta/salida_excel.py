"""Salida del pipeline.

    Base (fuente de verdad, versionada):  ALERTA_DATA/calculos/fecha=AAAA-MM-DD/corrida=AAAAMMDD_HHMMSS.parquet
        cada corrida queda guardada y no se pisa: mismas columnas + archivo de entrada, su huella y el commit
    Vista para el flujo:  <carpeta>/Alerta_calculo_AAAA-MM-DD.xlsx, hoja CALCULOS (la ultima corrida de esa fecha)
    Log:  ALERTA_DATA/logs/corrida_*.txt (main.py), con lo que no cruza
"""
import os
import re
from datetime import datetime
from pathlib import Path

import pandas as pd

from alerta import jerarquia, qa, whatsapp

DATA = Path(os.getenv("ALERTA_DATA", Path(__file__).resolve().parent.parent / "data"))

COLUMNAS = ["id_promotor", "nombre", "operador", "pdv", "cobertura", "telefono", "fecha_corte",
            "cuota_pdv", "vendidos_pdv", "cuota_premium", "vendido_premium", "cuota_ultra", "vendido_ultra", "comision_acum",
            "ratio_proy_gen", "ratio_proy_premium", "estado"]
# Rastro (auditoria): se incluyen si la fuente las trae (flujo --maqueta)
RASTRO = ["pdvs", "variable_soles", "origen_variable", "avance_pdv", "dias_restantes",
          "fecha_alta", "dias_mes", "dias_efectivos", "factor_prorrateo", "comision_sin_prorrateo"]


def mensaje(fila, plantilla):
    from mockup import TEXTOS
    params = [x["text"] for x in whatsapp.payload(fila, plantilla)["template"]["components"][0]["parameters"]]
    return re.sub(r"\{(\d+)\}", lambda m: params[int(m.group(1)) - 1], "\n".join(TEXTOS[plantilla]).replace("**", ""))


def escribir(fc, r, plantilla, carpeta, estado, maqueta=None):
    """estado: Serie con "LISTO" o el motivo de exclusion por promotor. maqueta: ruta, para la hoja INCONSISTENCIAS."""
    carpeta = Path(carpeta)
    carpeta.mkdir(parents=True, exist_ok=True)
    a = r.assign(estado=estado, fecha_corte=pd.to_datetime(r["fecha_corte"]).dt.date)[COLUMNAS + [c for c in RASTRO if c in r.columns]]
    det = r.attrs.get("detalle")
    if det is not None and len(det):  # comision por grupo, una columna por grupo (suma = comision_acum)
        g = det.pivot_table(index="id_promotor", columns="grupo", values="comision_proyectada", aggfunc="sum")
        a = a.join(g.round(2).add_prefix("comision_").fillna(0), on="id_promotor")
    a = jerarquia.agregar(a, jerarquia.cargar(DATA / "jerarquia.csv"))  # superior_directo, supervisor, coordinador
    q = None
    if maqueta:  # QA de la data (duplicados retro/online, dias y encuestas atipicas, fechas): informativo, nunca frena
        try:
            q = qa.revisar(qa.leer_mototalk(maqueta), fc)
            qa.marcar(a, q)
            print(qa.resumen(q))
        except Exception as e:
            print(f"QA: no se pudo revisar ({type(e).__name__}: {e}). El calculo sigue.")
            a["alerta_qa"] = ""
    a["mensaje"] = [mensaje(f, plantilla) for _, f in r.iterrows()]
    a = a.sort_values(["estado", "nombre"], key=lambda s: s.ne("LISTO") if s.name == "estado" else s)
    ruta = carpeta / f"Alerta_calculo_{fc:%Y-%m-%d}.xlsx"
    try:
        open(ruta, "ab").close()
    except PermissionError:  # abierto en Excel: no se pisa, se guarda otra copia con la hora
        ruta = carpeta / f"Alerta_calculo_{fc:%Y-%m-%d}_{datetime.now():%H%M%S}.xlsx"
    with pd.ExcelWriter(ruta, engine="openpyxl") as xl:
        a.to_excel(xl, sheet_name="CALCULOS", index=False)
        ws = xl.sheets["CALCULOS"]
        ws.freeze_panes, ws.auto_filter.ref = "C2", ws.dimensions
        for col in ws.columns:
            ancho = max(len(str(c.value or "").split("\n")[0]) for c in col[:200])
            ws.column_dimensions[col[0].column_letter].width = min(max(ancho + 2, 10), 45)
        det = r.attrs.get("detalle")
        if det is not None and len(det):  # DETALLE: cada comision tienda por tienda y grupo por grupo (auditoria)
            try:
                cols = [c for c in ["id_promotor", "nombre", "pdv", "peso_pdv", "grupo", "cuota", "venta", "cumplimiento",
                                    "peso", "tope", "comision_base", "comision_proyectada", "nota"] if c in det.columns]
                det[cols].to_excel(xl, sheet_name="DETALLE", index=False)
                wsd = xl.sheets["DETALLE"]
                wsd.freeze_panes, wsd.auto_filter.ref = "C2", wsd.dimensions
                for col in wsd.columns:
                    wsd.column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col[:300]) + 2, 45)
            except Exception as e:
                print(f"DETALLE: no se pudo escribir ({type(e).__name__}: {e}).")
        par = r.attrs.get("parametros")
        if par is not None and len(par):  # PARAMETROS: corte, fuente, dias, pesos y topes usados
            try:
                par.to_excel(xl, sheet_name="PARAMETROS", index=False)
                for col in xl.sheets["PARAMETROS"].columns:
                    xl.sheets["PARAMETROS"].column_dimensions[col[0].column_letter].width = min(max(len(str(c.value or "")) for c in col[:100]) + 2, 70)
            except Exception as e:
                print(f"PARAMETROS: no se pudo escribir ({type(e).__name__}: {e}).")
        if q is not None:
            try:
                qa.hoja(xl, q)
            except Exception as e:
                print(f"QA: no se pudo escribir la hoja ({type(e).__name__}: {e}).")
        if maqueta:  # cruce simple entre bases (personas y tiendas), pedido por el usuario el 29/10/2026
            from alerta import cruce
            try:
                ok, dif_prom, dif_pdv, _ = cruce.hoja_inconsistencias(xl, maqueta)
                print(f"Control de cobertura: {'OK' if ok else 'REVISAR'} | diferencia promotores: {dif_prom} | PDV: {dif_pdv}")
            except Exception as e:  # el control es informativo: nunca debe frenar el calculo ni el envio (fallo real el 29/10 16:00)
                pd.DataFrame({"Control de cobertura": [f"NO SE PUDO CALCULAR: {type(e).__name__}: {e}"]}).to_excel(
                    xl, sheet_name="INCONSISTENCIAS", index=False)
                print(f"Control de cobertura: NO SE PUDO CALCULAR ({type(e).__name__}: {e}). El calculo sigue.")
    return ruta, a


def registrar(a, fc, base, archivo):
    """Version inmutable de cada corrida (la base de datos): base/calculos/fecha=AAAA-MM-DD/corrida=...parquet,
    con el archivo de entrada (nombre + huella sha256) y la version del codigo (commit de git)."""
    import hashlib
    import subprocess
    sha = hashlib.sha256(Path(archivo).read_bytes()).hexdigest()[:16]
    try:
        commit = subprocess.run(["git", "rev-parse", "--short", "HEAD"], capture_output=True, text=True,
                                cwd=Path(__file__).parent, timeout=10).stdout.strip()
    except (OSError, subprocess.SubprocessError):
        commit = ""
    corrida = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino = Path(base) / "calculos" / f"fecha={fc:%Y-%m-%d}"
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"corrida={corrida}.parquet"
    a.assign(corrida=corrida, archivo=Path(archivo).name, sha256_archivo=sha, commit=commit or "sin git") \
     .astype({"telefono": "string"}).to_parquet(ruta, index=False)
    return ruta
