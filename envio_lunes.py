"""ENVIO DEL LUNES (programado 31/10/2026: "dejemos programado todo"). Lo dispara la tarea "Alerta Motorola - lunes"
(lunes 10:00, reintenta cada 2 h hasta las 18:00). Solo envia cuando hay CORTE NUEVO DEL OPERADOR en la maqueta
(VENTA_OPERADOR con fecha mayor a la del ultimo envio del lunes); si Peter aun no pego la data, no manda nada y la
siguiente repeticion vuelve a mirar. Cada pieza se apaga con NO en .env:

  LUNES_EJECUTIVO=SI          resumen_ejecutivo.py --enviar              (Nico, Claudio; cc Peter, Geraldine, Giannina)
  LUNES_MOTOTALK_OPERADOR=SI  reporte + correo_mototalk_vs_operador.py --interno (solo al usuario: la limpieza la pasa el a Peter)

El resumen por coordinador es DIARIO (avance_envio_correo.bat, 11:00) y las alertas de variacion van en Control_calidad.xlsx.
Siempre: reporte de variacion (ultimo calculo vs anterior) y limpieza (Variacion_* > 30 dias, corrida_*.txt > 60 dias).
    python envio_lunes.py [--simular]   (--simular: muestra que haria, no envia ni registra)
"""
import argparse
import os
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
load_dotenv(RAIZ / ".env")
from alerta import rutas

DATA, SALIDA, MAQUETA = rutas.DATA, rutas.SALIDA, rutas.MAQUETA
REGISTRO = DATA / "logs" / "envios_lunes.csv"
PY = sys.executable  # el mismo interprete (venv en la laptop, el del runner en la nube)


def corte_operador():
    """Fecha maxima de VENTA_OPERADOR en la maqueta (la verdad del operador), leyendo solo esa hoja."""
    import openpyxl
    from alerta.fuente_maqueta import fecha_operador
    wb = openpyxl.load_workbook(MAQUETA, read_only=True, data_only=True)
    if "VENTA_OPERADOR" not in wb.sheetnames:
        return None
    ws = wb["VENTA_OPERADOR"]
    filas = ws.iter_rows(values_only=True)
    enc = [str(c or "").strip().upper() for c in next(filas)]
    col = next((enc.index(n) for n in ("FECHA", "PERIODO", "DIA") if n in enc), None)
    if col is None:
        return None
    mx = None
    for f in filas:
        if f and col < len(f):
            d = fecha_operador(f[col])
            if pd.notna(d):
                mx = d if mx is None or d > mx else mx
    wb.close()
    return pd.Timestamp(mx).normalize() if mx is not None else None


def ultimo_enviado():
    if not REGISTRO.exists():
        return None
    r = pd.read_csv(REGISTRO)
    r = r[r["estado"] == "OK"]
    return pd.Timestamp(r["corte_operador"].max()) if len(r) else None


def correr(nombre, args, simular, log):
    cmd = [PY] + args
    print(f"\n=== {nombre}: {' '.join(args)}", file=log, flush=True)
    if simular:
        print("  (simulado, no se corre)", file=log, flush=True)
        return 0
    p = subprocess.run(cmd, cwd=str(RAIZ), capture_output=True, text=True, encoding="utf-8", errors="replace")
    log.write(p.stdout[-6000:] + ("\n" + p.stderr[-3000:] if p.stderr else "") + "\n")
    log.flush()
    print(f"  -> codigo {p.returncode}", file=log, flush=True)
    return p.returncode


def limpieza(log):
    n = 0
    for pat, dias in (("Variacion_*.xlsx", 30), ("Mototalk_vs_operador_*.xlsx", 30), ("Resumen_coord_sup_*.html", 30)):
        for f in SALIDA.glob(pat):
            if time.time() - f.stat().st_mtime > dias * 86400:
                try:
                    f.unlink(); n += 1
                except OSError:
                    pass
    for f in (DATA / "logs").glob("corrida_*.txt"):
        if time.time() - f.stat().st_mtime > 60 * 86400:
            try:
                f.unlink(); n += 1
            except OSError:
                pass
    print(f"\nLimpieza: {n} archivos viejos borrados", file=log, flush=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--simular", action="store_true")
    ap.add_argument("--forzar", action="store_true", help="manda aunque no haya corte nuevo; SOLO en NUBE_MODO=prueba (prueba del ejecutivo en la nube)")
    a = ap.parse_args()
    if a.forzar and os.getenv("NUBE_MODO", "").strip().lower() != "prueba":
        sys.exit("--forzar solo vale con NUBE_MODO=prueba (nunca fuerza un envio real)")
    (DATA / "logs").mkdir(parents=True, exist_ok=True)
    log_path = DATA / "logs" / f"lunes_{datetime.now():%Y-%m-%d}.txt"
    with open(log_path, "a", encoding="utf-8") as log:
        class Tee:
            def write(self, s): log.write(s); sys.__stdout__.write(s)
            def flush(self): log.flush(); sys.__stdout__.flush()
        sys.stdout = Tee()
        print(f"\n===== {datetime.now():%d/%m/%Y %H:%M} envio del lunes {'(SIMULADO)' if a.simular else ''} =====")
        corte = corte_operador()
        previo = ultimo_enviado()
        print(f"Corte del operador en la maqueta: {corte:%d/%m/%Y}" if corte is not None else "Corte del operador: SIN DATA en VENTA_OPERADOR")
        print(f"Ultimo envio del lunes: corte {previo:%d/%m/%Y}" if previo is not None else "Ultimo envio del lunes: ninguno")
        if corte is None or (previo is not None and corte <= previo and not a.forzar):
            print("SIN CORTE NUEVO DEL OPERADOR: no se envia nada. La tarea vuelve a mirar en 2 horas (hasta las 18:00).")
            return 3
        if a.forzar:
            print("FORZADO (prueba): se manda aunque el corte ya se haya enviado; no se registra en el historial.")
        calcs = sorted(SALIDA.glob("Alerta_calculo_????-??-??.xlsx"), key=os.path.getmtime)
        if not calcs:
            print("No hay Alerta_calculo_*.xlsx: no se envia nada.")
            return 1
        actual = calcs[-1]
        fc = pd.Timestamp(actual.stem.replace("Alerta_calculo_", ""))
        if fc < corte:
            print(f"El calculo ({fc:%d/%m}) es anterior al corte del operador ({corte:%d/%m}): falta recalcular (corrida nocturna / 08:00). No se envia.")
            return 3
        print(f"Calculo: {actual.name} | corte operador {corte:%d/%m/%Y} -> SE ENVIA")
        si = lambda k: os.getenv(k, "SI").strip().upper() == "SI"
        res = {}
        if len(calcs) > 1:
            res["variacion"] = correr("Variacion vs calculo anterior", ["comparar_calculos.py", "--antes", str(calcs[-2]), "--despues", str(actual)], a.simular, log)
        # 31/10/2026: solo el resumen ejecutivo depende del corte del operador; el resumen por coordinador es diario (11:00).
        # La "limpieza" (Mototalk vs operador) va al usuario, que decide como pasarla a Peter en simple.
        prueba = os.getenv("NUBE_MODO", "").strip().lower() == "prueba"  # nube en prueba (fases 6 y 7): todo solo al usuario
        yo = os.getenv("CORREO_PRUEBA", "").strip()
        if prueba:
            print(f"MODO PRUEBA: todo va solo a {yo}")
        if si("LUNES_EJECUTIVO"):
            res["ejecutivo"] = correr("Resumen ejecutivo (Nico, Claudio)" + (" [PRUEBA]" if prueba else ""),
                                      ["resumen_ejecutivo.py"] + (["--a-correo", yo] if prueba else ["--enviar"]) + ["--calculo", str(actual)], a.simular, log)
        if si("LUNES_MOTOTALK_OPERADOR"):
            rc = correr("Reporte Mototalk vs operador", ["reporte_mototalk_vs_operador.py"], a.simular, log)
            res["mototalk_operador"] = rc if rc else correr("Correo Mototalk vs operador (INTERNO, al usuario)", ["correo_mototalk_vs_operador.py"] + (["--a", yo] if prueba else ["--interno"]), a.simular, log)
        limpieza(log)
        estado = "OK" if all(v == 0 for v in res.values()) else "ERROR"
        print(f"\nResultado: {estado} | " + ", ".join(f"{k}={v}" for k, v in res.items()))
        if not a.simular and not a.forzar:
            pd.DataFrame([{"hora": datetime.now().strftime("%Y-%m-%d %H:%M"), "corte_operador": f"{corte:%Y-%m-%d}", "calculo": actual.name,
                           "estado": estado, "detalle": "; ".join(f"{k}={v}" for k, v in res.items())}]).to_csv(
                REGISTRO, mode="a", index=False, header=not REGISTRO.exists(), encoding="utf-8")
        return 0 if estado == "OK" else 1


if __name__ == "__main__":
    try:
        rc = main()
    finally:
        sys.stdout = sys.__stdout__
    sys.exit(rc)
