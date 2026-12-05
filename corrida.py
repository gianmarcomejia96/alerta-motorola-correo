"""CORRIDA: un solo orquestador para la laptop y la nube (31/10/2026, fase 3 del roadmap, PLAN_NUBE.md).

Hace lo mismo que los .bat (ALERTA_DIA.bat, avance_envio_correo.bat, ALERTA_LUNES.bat) pero en Python, sin Excel ni
Outlook cuando corre en la nube (NUBE=SI o GitHub Actions): MOTOTALK va a parquet, el calculo lo lee de ahi y el correo
sale por Microsoft Graph (CORREO_MOTOR=graph).

    python corrida.py dia      # 08:00        sincronizar maqueta (solo laptop) -> MOTOTALK del DW -> calculo -> Control de calidad
    python corrida.py envio    # 11:00 L-S    candado OK -> correos a promotores -> resumen equipos -> resumen coordinador -> resumen al usuario
    python corrida.py lunes    # lunes 12:00  envio_lunes.py (solo con corte nuevo del operador)
    python corrida.py rutas    # muestra con que carpetas correria

Modo prueba (NUBE_MODO=prueba; es el valor por defecto en la nube hasta el corte, fases 6 y 7): TODO lo que sale va solo a
CORREO_PRUEBA, con [PRUEBA] en el asunto y pocos correos. Nada a promotores ni a responsables.
Candado en la nube: variable de repo ENVIO_OK (SI/NO) ademas de la celda OK de Control_calidad.xlsx.
Codigos de salida: 0 ok | 3 sin data nueva o sin corte nuevo (no es error) | 1 error. Log: ALERTA_DATA/logs/<paso>_<fecha>.txt.
"""
import os
import subprocess
import sys
from datetime import datetime
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
from alerta import rutas  # noqa: E402  (carga .env y fija DATA/SALIDA/FUENTES)

SIN_CAMBIOS = 3
PY = sys.executable


class Tee:
    def __init__(self, ruta):
        ruta.parent.mkdir(parents=True, exist_ok=True)
        self.f = open(ruta, "a", encoding="utf-8")

    def __call__(self, s=""):
        print(s, flush=True)
        self.f.write(s + "\n")
        self.f.flush()


def prueba():
    return os.getenv("NUBE_MODO", "prueba" if rutas.EN_NUBE else "real").strip().lower() == "prueba"


def correr(log, nombre, args, env=None):
    """Corre un script del repo con el mismo interprete; vuelca su salida al log; devuelve el codigo."""
    log(f"\n--- {nombre}: {' '.join(args)}")
    e = {**os.environ, **(env or {})}
    p = subprocess.run([PY] + args, cwd=str(RAIZ), capture_output=True, text=True, encoding="utf-8", errors="replace", env=e)
    if p.stdout.strip():
        log(p.stdout.rstrip()[-8000:])
    if p.stderr.strip():
        log("[stderr] " + p.stderr.rstrip()[-3000:])
    log(f"    -> codigo {p.returncode}")
    return p.returncode


def entorno_calculo():
    """En la nube el calculo lee MOTOTALK del parquet del DW (no hay Excel para escribir la hoja)."""
    return {"ALERTA_MOTOTALK_PARQUET": str(rutas.MOTOTALK_PARQUET)} if rutas.EN_NUBE else {}


def dia(log):
    if rutas.EN_WINDOWS and not rutas.EN_NUBE:
        log("[0/3] Sincronizar maqueta de OneDrive (hojas manuales de Peter) si es mas nueva")
        correr(log, "sincronizar_maqueta", ["sincronizar_maqueta.py"])
    if not rutas.MAQUETA.exists():
        log(f"ERROR: no existe la maqueta {rutas.MAQUETA}")
        return 1
    log("[1/3] MOTOTALK desde el DW")
    rc = correr(log, "actualizar_mototalk", ["actualizar_mototalk.py", "--maqueta", str(rutas.MAQUETA)] + (["--solo-parquet"] if rutas.EN_NUBE else []))
    if rc == SIN_CAMBIOS and os.getenv("RECALCULAR", "").strip().upper() == "SI":
        log("Sin data nueva en el DW, pero RECALCULAR=SI (corrida a mano: cambio la maqueta): se recalcula.")
        rc = 0
    elif rc == SIN_CAMBIOS:
        log("Sin data nueva en el DW: no se recalcula ni se envia.")
        return SIN_CAMBIOS
    if rc != 0:
        log(f"ERROR en la extraccion (codigo {rc}): no se calcula ni se envia.")
        return 1
    log("[2/3] Calculo")
    rc = correr(log, "main --solo-excel", ["main.py", "--maqueta", str(rutas.MAQUETA), "--plantilla", "avance_acumulado_v2", "--solo-excel",
                                           "--salida", str(rutas.SALIDA)], env=entorno_calculo())
    if rc != 0:
        log("ERROR en el calculo: no se envia.")
        return 1
    log("[2b] Control de calidad (Control_calidad.xlsx: variacion, ventas raras, correos, insights; celda OK)")
    correr(log, "control_calidad", ["control_calidad.py"])
    log("[3/3] El envio lo hace 'corrida.py envio' (11:00, lunes a sabado) con esta data, si el candado esta en OK.")
    return 0


def envio(log):
    candado = os.getenv("ENVIO_OK", "SI").strip().upper()
    if candado != "SI":
        log(f"ENVIO DETENIDO: la variable ENVIO_OK esta en '{candado}' (ponerla en SI cuando este revisado).")
        return 0
    if rutas.EN_NUBE:  # 02/11/2026: GitHub no disparo el cron de las 08:00; el envio no depende de que la corrida diurna haya corrido
        log("[0] Asegurar el calculo del dia (si la corrida diurna ya lo hizo, el DW dice SIN CAMBIOS y sigue)")
        rc = dia(log)
        if rc not in (0, SIN_CAMBIOS):
            log("ERROR al actualizar el calculo: no se envia.")
            return 1
    corte = _corte_actual()
    marca = rutas.LOGS / f"envio_real_{corte}.ok"
    if not prueba() and corte and marca.exists():
        log(f"YA SE ENVIO el corte {corte} ({marca.read_text(encoding='utf-8').strip()}): no se repite. Fin.")
        return 0
    rc = correr(log, "control_calidad --verificar-ok", ["control_calidad.py", "--verificar-ok"])
    if rc == 2:
        log("ENVIO DETENIDO por el usuario: falta OK en Control_calidad.xlsx")
        return 0
    env = {"ALERTA_MODO": "produccion", "WA_MAX_ENVIOS": "200", "WA_TEMPLATE_NAME": "avance_acumulado_v2", **entorno_calculo()}
    yo = os.getenv("CORREO_PRUEBA", "").strip()
    if prueba():
        if not yo:
            log("ERROR: modo prueba sin CORREO_PRUEBA: no se envia nada.")
            return 1
        log(f"MODO PRUEBA: todo va solo a {yo} (pocos correos, asunto [PRUEBA]).")
        log(f"Remitente: {_remitente()}")
        rcs = [correr(log, "main --canal correo (prueba)", ["main.py", "--maqueta", str(rutas.MAQUETA), "--canal", "correo", "--baja", str(rutas.BAJA),
                                                             "--solo-completos", "--a-correo", yo, "--limite", "2", "--salida", str(rutas.SALIDA)], env=env),
               correr(log, "enviar_resumen_equipo (prueba)", ["enviar_resumen_equipo.py", "--a-correo", yo, "--max", "2", "--salida", str(rutas.SALIDA)]),
               correr(log, "resumen_coordinador_supervisor (prueba)", ["resumen_coordinador_supervisor.py", "--a-correo", yo, "--salida", str(rutas.SALIDA)])]
    else:
        log(f"Remitente: {_remitente()}")
        rcs = [correr(log, "main --canal correo", ["main.py", "--maqueta", str(rutas.MAQUETA), "--canal", "correo", "--baja", str(rutas.BAJA), "--solo-completos", "--salida", str(rutas.SALIDA)], env=env),
               correr(log, "enviar_resumen_equipo", ["enviar_resumen_equipo.py", "--enviar", "--salida", str(rutas.SALIDA)]),
               correr(log, "resumen_coordinador_supervisor", ["resumen_coordinador_supervisor.py", "--enviar", "--salida", str(rutas.SALIDA)])]
    rcs.append(correr(log, "resumen_envio (al usuario)", ["resumen_envio.py", "--salida", str(rutas.SALIDA)]))
    if not prueba() and corte:  # 02/11/2026: una segunda corrida del mismo corte (doble cron, vigia, relanzar a mano) no repite
        marca.parent.mkdir(parents=True, exist_ok=True)
        marca.write_text(f"{datetime.now():%Y-%m-%d %H:%M} codigos {rcs}", encoding="utf-8")
    return 0 if all(r == 0 for r in rcs) else 1


def _corte_actual():
    """AAAA-MM-DD del ultimo Alerta_calculo en SALIDA ('' si no hay)."""
    calcs = sorted(rutas.SALIDA.glob("Alerta_calculo_????-??-??.xlsx"))
    return calcs[-1].stem.replace("Alerta_calculo_", "") if calcs else ""


def lunes(log):
    forzar = prueba() and os.getenv("LUNES_FORZAR", "").strip().upper() == "SI"  # workflow_dispatch con forzar=SI: prueba del ejecutivo sin corte nuevo
    rc = correr(log, "envio_lunes", ["envio_lunes.py"] + (["--forzar"] if forzar else []), env={"NUBE_MODO": "prueba"} if prueba() else {})
    return 0 if rc in (0, SIN_CAMBIOS) else 1


def _remitente():
    try:
        from alerta import correo
        return correo.remitente()
    except Exception as e:
        return f"(sin remitente: {e})"


def main():
    paso = sys.argv[1] if len(sys.argv) > 1 else ""
    if paso == "rutas":
        print(f"nube={rutas.EN_NUBE} windows={rutas.EN_WINDOWS} modo={'prueba' if prueba() else 'real'} motor={os.getenv('CORREO_MOTOR', 'outlook')}")
        print(rutas.resumen())
        return 0
    if paso not in ("dia", "envio", "lunes"):
        print(__doc__)
        return 2
    log = Tee(rutas.LOGS / f"{paso}_{datetime.now():%Y-%m-%d}.txt")
    log(f"\n===== {datetime.now():%d/%m/%Y %H:%M} corrida.py {paso} | nube={rutas.EN_NUBE} | modo={'PRUEBA' if prueba() else 'real'} | motor={os.getenv('CORREO_MOTOR', 'outlook')} =====")
    log(rutas.resumen())
    try:
        rc = {"dia": dia, "envio": envio, "lunes": lunes}[paso](log)
    except Exception as e:
        log(f"ERROR inesperado: {type(e).__name__}: {e}")
        rc = 1
    log(f"fin {datetime.now():%H:%M} -> codigo {rc}")
    return rc


if __name__ == "__main__":
    sys.exit(main())
