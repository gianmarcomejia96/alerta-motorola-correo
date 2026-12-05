"""ESTADO DE LA NUBE (fase 4 del roadmap): la rama `nube-estado` del repo privado guarda lo que la nube necesita y produce:
fuentes (maqueta de Peter, correos.xlsx, baja.xlsx), data minima (jerarquia, parquet del DW, registros) y la ultima salida.
Los workflows la bajan a estado/ antes de correr y la suben al terminar (commit por corrida = rastro completo).

    python nube_subir.py            # laptop -> rama: SOLO las fuentes que pega el usuario (maqueta, correos.xlsx, baja.xlsx)
    python nube_subir.py --todo     # ademas data minima y ultima salida (solo para sembrar la rama; despues del corte la nube es la que manda)
    python nube_subir.py --ver      # muestra que subiria
    python nube_subir.py --bajar    # rama -> laptop: copia lo que la nube cambio a ALERTA_DATA/nube_bajado (no pisa nada)

La rama se maneja en un worktree aparte (ALERTA_DATA/nube_estado), nunca en la carpeta del codigo.
"""
import argparse
import shutil
import subprocess
import sys
from datetime import datetime
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
sys.path.insert(0, str(RAIZ))
from alerta import rutas  # noqa: E402

RAMA = "nube-estado"
WT = rutas.DATA / "nube_estado"
IGNORAR = "~$*\n*.tmp.xlsx\n*.sync.tmp\ndata/raw/mototalk_historial/\ndata/logs/corriendo.lock\n"


def git(*args, cwd=None, ok=True):
    p = subprocess.run(["git"] + list(args), cwd=str(cwd or RAIZ), capture_output=True, text=True, encoding="utf-8", errors="replace")
    if ok and p.returncode != 0:
        sys.exit(f"git {' '.join(args)} fallo: {p.stderr.strip()[:400]}")
    return p


def preparar_worktree():
    """Worktree de la rama nube-estado (se crea huerfana la primera vez)."""
    if WT.exists() and (WT / ".git").exists():
        if git("ls-remote", "--heads", "origin", RAMA).stdout.strip():
            git("pull", "--ff-only", "-q", cwd=WT, ok=False)
        return
    WT.parent.mkdir(parents=True, exist_ok=True)
    if git("ls-remote", "--heads", "origin", RAMA).stdout.strip():
        git("fetch", "-q", "origin", RAMA)
        git("worktree", "add", str(WT), RAMA)
        return
    git("worktree", "add", "--detach", str(WT), "HEAD")
    git("checkout", "-q", "--orphan", RAMA, cwd=WT)
    git("rm", "-rfq", ".", cwd=WT)
    (WT / ".gitignore").write_text(IGNORAR, encoding="utf-8")
    (WT / "README.md").write_text("# Estado de la nube (rama nube-estado)\n\nfuentes/ (maqueta, correos.xlsx, baja.xlsx) | data/ (jerarquia, raw del DW, logs y registros) | salida/ (calculo, Control_calidad, Pendientes).\nLa escriben nube_subir.py (laptop) y los workflows (cada corrida). No editar a mano.\n", encoding="utf-8")


def copiar(o, dest):
    """Copia aunque Excel tenga el archivo abierto (la maqueta de OneDrive suele estar abierta): si Python no puede leerla, lo hace
    Windows (Copy-Item lee con acceso compartido)."""
    try:
        shutil.copyfile(o, dest)
    except PermissionError:
        subprocess.run(["powershell", "-NoProfile", "-Command", f"Copy-Item -LiteralPath '{o}' -Destination '{dest}' -Force"], check=True)


def que_subir(todo=False):
    """[(origen, destino relativo)] solo de archivos que existen. Por defecto solo fuentes: desde el corte (31/10/2026) la data y la
    salida las produce la nube; subirlas desde la laptop pisaria su registro (p. ej. envios_lunes.csv) y repetiria envios."""
    pares = [(rutas.MAQUETA, "fuentes/Maqueta_alertas_motorola_v2.xlsx"), (rutas.CORREOS, "fuentes/correos.xlsx"), (rutas.BAJA, "fuentes/baja.xlsx"),
             (rutas.FUENTES / "promotores_mes.xlsx", "fuentes/promotores_mes.xlsx")]  # lista oficial del mes (pendientes)
    pares += [(f, f"fuentes/bases_rrhh/{f.name}") for f in sorted((rutas.FUENTES / "bases_rrhh").glob("*.xlsx")) if not f.name.startswith("~$")]  # HC / ingresos
    if not todo:
        return [(o, d) for o, d in pares if o.exists()]
    pares += [(rutas.DATA / "jerarquia.csv", "data/jerarquia.csv"), (rutas.MOTOTALK_PARQUET, "data/raw/mototalk.parquet"),
             (rutas.DATA / "raw" / "mototalk_estado.json", "data/raw/mototalk_estado.json"), (rutas.LOGS / "envios_lunes.csv", "data/logs/envios_lunes.csv"),
             (rutas.SALIDA / "Control_calidad.xlsx", "salida/Control_calidad.xlsx"), (rutas.SALIDA / "Pendientes_correo.xlsx", "salida/Pendientes_correo.xlsx")]
    for f in sorted(rutas.SALIDA.glob("Alerta_calculo_????-??-??.xlsx"))[-2:]:
        pares.append((f, f"salida/{f.name}"))
    for f in sorted(rutas.SALIDA.glob("baseline_sin_venta_operador/*.xlsx")):
        pares.append((f, f"salida/baseline_sin_venta_operador/{f.name}"))
    return [(o, d) for o, d in pares if o.exists()]


def subir(ver, todo=False):
    pares = que_subir(todo)
    for o, d in pares:
        print(f"  {o} -> {d} ({o.stat().st_size:,} bytes)")
    if ver:
        print(f"{len(pares)} archivos (--ver: no se subio nada)")
        return 0
    preparar_worktree()
    for o, d in pares:
        dest = WT / d
        dest.parent.mkdir(parents=True, exist_ok=True)
        copiar(o, dest)
    git("add", "-A", cwd=WT)
    if git("diff", "--cached", "--quiet", cwd=WT, ok=False).returncode == 0:
        print("SIN CAMBIOS: la rama ya tiene exactamente estos archivos.")
        return 0
    git("commit", "-qm", f"laptop -> nube {datetime.now():%Y-%m-%d %H:%M}", cwd=WT)
    git("push", "-q", "-u", "origin", RAMA, cwd=WT)
    print(f"SUBIDO a la rama {RAMA}: {len(pares)} archivos ({git('rev-parse', '--short', 'HEAD', cwd=WT).stdout.strip()})")
    return 0


def bajar():
    preparar_worktree()
    dest = rutas.DATA / "nube_bajado"
    n = 0
    for sub in ("fuentes", "salida", "data/logs"):
        for f in (WT / sub).rglob("*"):
            if f.is_file():
                d = dest / f.relative_to(WT)
                d.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(f, d)
                n += 1
    print(f"BAJADO: {n} archivos de la rama {RAMA} a {dest} (la laptop no se toca; comparar y copiar a mano lo que corresponda)")
    return 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ver", action="store_true")
    ap.add_argument("--bajar", action="store_true")
    ap.add_argument("--todo", action="store_true")
    a = ap.parse_args()
    return bajar() if a.bajar else subir(a.ver, a.todo)


if __name__ == "__main__":
    sys.exit(main())
