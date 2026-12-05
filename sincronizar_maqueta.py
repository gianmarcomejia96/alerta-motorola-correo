"""Sincroniza la maqueta que edita Peter (copia de OneDrive del usuario) con la que usa el pipeline (C:\\dev\\fuentes).

    python sincronizar_maqueta.py [--ver] [--forzar]

Regla (29/10/2026): la fuente de las hojas manuales (CUOTA, DICCIONARIO PDVS, DICCIONARIO PRODUCTOS, VENTA_OPERADOR,
CONTROL_VENTA_CERRADA, JERARQUIAS_PROMOTORES, PESOS_ALERTA, TELEFONOS, COBERTURA) es la maqueta de OneDrive. Si esa es mas
nueva que la local, se respalda la local y se copia entera; la hoja MOTOTALK la vuelve a escribir la corrida nocturna
desde el DW (se borra mototalk_estado.json para obligar la reescritura). Se copia aunque este abierta en Excel.
Rastro: respaldo en C:\\dev\\fuentes\\respaldo\\auto y linea en el log de la nocturna.
"""
import argparse
import os
import shutil
import sys
from datetime import datetime
from pathlib import Path

ONEDRIVE = Path(os.getenv("ALERTA_MAQUETA_ONEDRIVE", os.path.expanduser("~/OneDrive - MARCO Marketing/Maqueta_alertas_motorola_v2.xlsx")))
LOCAL = Path(os.getenv("ALERTA_MAQUETA", r"C:\dev\fuentes\Maqueta_alertas_motorola_v2.xlsx"))
DATA = Path(os.getenv("ALERTA_DATA", r"C:\dev\_alerta_piloto"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ver", action="store_true", help="solo informa, no copia")
    ap.add_argument("--forzar", action="store_true", help="copia aunque la local sea mas nueva")
    a = ap.parse_args()
    if "onedrive" in str(LOCAL).lower():  # 13/11/2026: ALERTA_MAQUETA apunta al archivo de OneDrive: no hay copia que sincronizar
        print(f"SIN SINCRONIZAR: el pipeline lee directo {LOCAL}")
        return 0
    if not ONEDRIVE.exists():
        print(f"SIN SINCRONIZAR: no existe {ONEDRIVE}")
        return 0
    t_one, t_loc = datetime.fromtimestamp(ONEDRIVE.stat().st_mtime), datetime.fromtimestamp(LOCAL.stat().st_mtime) if LOCAL.exists() else None
    print(f"OneDrive: {t_one:%d/%m/%Y %H:%M} ({ONEDRIVE.stat().st_size:,} bytes) | local: {t_loc:%d/%m/%Y %H:%M} " if t_loc else f"OneDrive: {t_one:%d/%m/%Y %H:%M} | local: no existe")
    if t_loc and t_one <= t_loc and not a.forzar:
        print("SIN SINCRONIZAR: la local es igual o mas nueva (la nocturna escribe MOTOTALK en la local; eso no cuenta como cambio de Peter).")
        return 0
    if a.ver:
        print("Se copiaria OneDrive -> local (--ver: no se hizo).")
        return 0
    if LOCAL.exists():
        resp = LOCAL.parent / "respaldo" / "auto"
        resp.mkdir(parents=True, exist_ok=True)
        copia = resp / f"{LOCAL.stem}_antes_sync_{datetime.now():%Y%m%d_%H%M%S}{LOCAL.suffix}"
        shutil.copy2(LOCAL, copia)
        print(f"Respaldo local: {copia}")
    tmp = LOCAL.with_suffix(".sync.tmp")
    shutil.copyfile(ONEDRIVE, tmp)
    os.replace(tmp, LOCAL)
    estado = DATA / "raw" / "mototalk_estado.json"
    if estado.exists():
        estado.unlink()
        print("mototalk_estado.json borrado: la proxima corrida reescribe MOTOTALK desde el DW.")
    print(f"SINCRONIZADO: {ONEDRIVE.name} -> {LOCAL}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
