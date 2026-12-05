"""Actualiza la hoja MOTOTALK de la maqueta desde el Data Warehouse de Mototalk (reemplaza el pegado manual).

    python actualizar_mototalk.py --maqueta C:\\dev\\fuentes\\Maqueta_alertas_motorola_v2.xlsx     # mes en curso, hasta el ultimo dia cerrado
    python actualizar_mototalk.py --maqueta ... --fin 2026-10-25                                # hasta un dia concreto
    python actualizar_mototalk.py --maqueta ... --mes 2026-10                                   # un mes completo
    python actualizar_mototalk.py --maqueta ... --ver                                           # solo muestra, no escribe

Hasta que dia se trae la venta lo decide la data, no la hora: el ultimo dia con encuestas en el DW; si ese dia es hoy y
todavia tiene poco volumen (el dia sigue en curso, p. ej. una corrida recuperada a la manana siguiente), se toma el dia
anterior con data. Pasos: consulta al DW (filtro estructural: Perú, preguntas de venta, periodo) -> formato de la descarga
de Mototalk -> respaldo de la maqueta -> reemplazo de las filas de MOTOTALK con Excel -> copia inmutable en
data/raw/mototalk.parquet (entrada de DVC). No toca ninguna otra hoja ni formula. Si la maqueta esta abierta, se detiene.

Anti-bucle: guarda en data/raw/mototalk_estado.json la huella de lo ultimo escrito; si el DW devuelve exactamente lo mismo,
no reescribe nada y termina con codigo 3 ("sin cambios"), asi la corrida nocturna no recalcula ni envia de nuevo.
"""
import argparse
import hashlib
import json
import os
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

from alerta import fuente_dw

RAIZ = Path(__file__).resolve().parent
DATA = Path(os.getenv("ALERTA_DATA", RAIZ / "data"))
LIMA = timezone(timedelta(hours=-5))
SIN_CAMBIOS = 3


def huella(m):
    return hashlib.sha256(pd.util.hash_pandas_object(m, index=False).values.tobytes()).hexdigest()[:16]


def mes_de_cuota(maqueta):
    """Primer dia del mes de las cuotas pegadas (max PERIOD END de la hoja CUOTA). None si no se puede leer."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(maqueta, read_only=True, data_only=True)
        filas = wb["CUOTA"].iter_rows(values_only=True)
        enc = [str(x or "").strip().upper() for x in next(filas)]
        i = enc.index("PERIOD END")
        fechas = [f[i] for f in filas if len(f) > i and hasattr(f[i], "year")]
        wb.close()
        return pd.Timestamp(max(fechas)).normalize().replace(day=1) if fechas else None
    except Exception as e:
        print(f"No se pudo leer el mes de CUOTA ({type(e).__name__}: {e}): se usa el mes en curso.")
        return None


def guardar_mes(m, inicio):
    """Archivo por mes (raw/mototalk_AAAA-MM.parquet) y acumulado de todos los meses (raw/mototalk_acumulado.parquet). Solo consulta:
    el calculo usa unicamente raw/mototalk.parquet (mes de las cuotas). Nunca frena la corrida."""
    try:
        raw = DATA / "raw"
        raw.mkdir(parents=True, exist_ok=True)
        m.to_parquet(raw / f"mototalk_{inicio:%Y-%m}.parquet", index=False)
        meses = sorted(raw.glob("mototalk_????-??.parquet"))
        acu = pd.concat([pd.read_parquet(f).assign(mes_archivo=f.stem[-7:]) for f in meses], ignore_index=True)
        acu.to_parquet(raw / "mototalk_acumulado.parquet", index=False)
        print(f"Acumulado: {', '.join(f.stem[-7:] for f in meses)} -> mototalk_acumulado.parquet ({len(acu):,} filas; solo consulta)")
    except Exception as e:
        print(f"Acumulado: no se pudo guardar ({type(e).__name__}: {e}); no afecta el calculo.")


def bajar_mes_nuevo(cn, inicio, hoy, ver):
    """Mes en curso sin cuotas todavia: se guarda en raw/mototalk_AAAA-MM.parquet (fuera del calculo). Nunca frena la corrida."""
    try:
        conteos = fuente_dw.conteos(cn, inicio, hoy)
        fin = fuente_dw.ultimo_dia_cerrado(conteos, hoy)
        if fin is None:
            print(f"Mes nuevo {inicio:%m/%Y}: el DW aun no tiene dias cerrados.")
            return
        m = fuente_dw.extraer(inicio, fin, cn)
        destino = DATA / "raw" / f"mototalk_{inicio:%Y-%m}.parquet"
        if not ver:
            guardar_mes(m, inicio)
        print(f"Mes nuevo {inicio:%m/%Y} BAJADO APARTE (no entra al calculo): {len(m):,} filas hasta el {fin:%d/%m} -> {destino.name}")
    except Exception as e:
        print(f"Mes nuevo {inicio:%m/%Y}: no se pudo bajar ({type(e).__name__}: {e}); no afecta el calculo.")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--maqueta", required=True, help="Maqueta_alertas_motorola*.xlsx cuya hoja MOTOTALK se reemplaza")
    ap.add_argument("--mes", help="AAAA-MM: mes completo (por defecto el mes en curso)")
    ap.add_argument("--fin", help="AAAA-MM-DD: ultimo dia a traer (por defecto lo decide la data: ultimo dia cerrado)")
    ap.add_argument("--ver", action="store_true", help="no escribe: muestra filas, fechas y totales")
    ap.add_argument("--solo-parquet", action="store_true", help="nube: deja data/raw/mototalk.parquet y el estado; NO escribe la hoja MOTOTALK (no hay Excel)")
    a = ap.parse_args()
    load_dotenv(RAIZ / ".env")
    hoy = pd.Timestamp(datetime.now(LIMA).date())
    t0 = datetime.now()
    with fuente_dw.conexion() as cn:
        if a.mes:
            inicio = pd.Timestamp(a.mes + "-01")
            fin = pd.Timestamp(a.fin) if a.fin else inicio + pd.offsets.MonthEnd(0)
        elif a.fin:
            fin = pd.Timestamp(a.fin)
            inicio = fin.replace(day=1)
        else:
            inicio = hoy.replace(day=1)
            mes_cuota = mes_de_cuota(a.maqueta)
            if mes_cuota is not None and mes_cuota < inicio:
                # 02/11/2026: el avance es del mes de las cuotas pegadas; el mes nuevo se baja aparte y NO entra al calculo
                bajar_mes_nuevo(cn, inicio, hoy, a.ver)
                print(f"Mes del calculo = mes de las CUOTAS de la maqueta ({mes_cuota:%m/%Y}); {inicio:%m/%Y} entra cuando se peguen sus cuotas.")
                inicio = mes_cuota
                hoy = min(hoy, inicio + pd.offsets.MonthEnd(0) + pd.Timedelta(days=1))
            conteos = fuente_dw.conteos(cn, inicio, hoy)
            fin = fuente_dw.ultimo_dia_cerrado(conteos, hoy)
            if fin is not None:
                fin = min(fin, inicio + pd.offsets.MonthEnd(0))
            if fin is None:
                sys.exit(f"El DW no tiene ventas desde el {inicio:%d/%m/%Y}: la maqueta no se toca.")
            if fin < hoy:
                print(f"Hoy ({hoy:%d/%m}) aun no esta cerrado en el DW ({int(conteos.get(hoy, 0))} encuestas): se toma hasta el {fin:%d/%m}.")
        m = fuente_dw.extraer(inicio, fin, cn)
        try:  # jerarquia (supervisor / coordinador) para el Excel de calculo; nunca frena la extraccion
            from alerta import jerarquia
            j = jerarquia.extraer(cn, fuente_dw.ESQUEMA, superior_reciente=jerarquia.ultimo_superior(m))  # ultimo superior del mes
            if not a.ver:
                jerarquia.guardar(j, DATA / "jerarquia.csv")
            print(f"Jerarquia: {len(j)} empleados | supervisores: {j['supervisor'].replace('', pd.NA).nunique()} | coordinadores: {j['coordinador'].replace('', pd.NA).nunique()}")
        except Exception as e:
            print(f"Jerarquia: no se pudo actualizar ({type(e).__name__}: {e}); se usa la guardada.")
    if m.empty:
        sys.exit(f"El DW no devolvio ventas entre {inicio:%d/%m/%Y} y {fin:%d/%m/%Y}: la maqueta no se toca.")
    fechas = pd.to_datetime(m["Fecha de encuesta"], format="%m-%d-%Y")
    estado = {"fin": f"{fin:%Y-%m-%d}", "filas": int(len(m)), "online": float(m["Ventas Online"].sum()),
              "retro": float(m["Ventas Retroactivas"].sum()), "huella": huella(m), "maqueta": Path(a.maqueta).name}
    print(f"DW: {len(m):,} filas | {fechas.min():%d/%m/%Y} a {fechas.max():%d/%m/%Y} | "
          f"Ventas Online {estado['online']:,.0f} | Retroactivas {estado['retro']:,.0f} | "
          f"empleados {m['Id de empleado'].nunique()} | {(datetime.now() - t0).seconds}s")
    if a.ver:
        return
    ruta_estado = DATA / "raw" / "mototalk_estado.json"
    previo = json.loads(ruta_estado.read_text(encoding="utf-8")) if ruta_estado.exists() else {}
    if {k: v for k, v in previo.items() if k != "escrito"} == estado and (a.solo_parquet or Path(a.maqueta).exists()):
        print(f"SIN CAMBIOS: la hoja MOTOTALK ya tiene exactamente esta data (hasta el {fin:%d/%m/%Y}). No se reescribe.")
        if not (DATA / "raw" / f"mototalk_{inicio:%Y-%m}.parquet").exists():  # primera vez: deja el archivo del mes y el acumulado
            guardar_mes(m, inicio)
        sys.exit(SIN_CAMBIOS)
    if a.solo_parquet:
        n, copia = len(m), Path("(sin respaldo: la maqueta no se escribe)")
    else:
        n, copia = fuente_dw.escribir_mototalk(m, a.maqueta)
    destino = DATA / "raw" / "mototalk.parquet"
    destino.parent.mkdir(parents=True, exist_ok=True)
    m.to_parquet(destino, index=False)
    guardar_mes(m, inicio)
    (DATA / "raw" / "mototalk_historial").mkdir(exist_ok=True)
    m.to_parquet(DATA / "raw" / "mototalk_historial" / f"mototalk_{datetime.now(LIMA):%Y%m%d_%H%M%S}.parquet", index=False)
    try:  # mapa de la carga retroactiva del DW (que dias/promotores cambiaron hacia atras); nunca frena la corrida
        from alerta import retroactivo
        linea = retroactivo.registrar(m, DATA, datetime.now(LIMA))
        if linea:
            print(linea)
    except Exception as e:
        print(f"Retroactivo: no se pudo comparar ({type(e).__name__}: {e})")
    estado["escrito"] = datetime.now(LIMA).isoformat(timespec="seconds")
    ruta_estado.write_text(json.dumps(estado, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"MOTOTALK actualizada: {n:,} filas {'en parquet (la hoja no se toca)' if a.solo_parquet else 'en ' + Path(a.maqueta).name} | respaldo {copia.name} | copia {destino}")


if __name__ == "__main__":
    main()
