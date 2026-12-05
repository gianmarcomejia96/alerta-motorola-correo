"""Pipeline diario: Drive -> validacion -> parquet (data/silver) -> calculo (data/gold) -> WhatsApp.

    python main.py --entrada ejemplo_entrada --dry-run      # local, con la carpeta de ejemplo
    python main.py --dry-run                                # usa ./entrada (local) o Drive si hay GDRIVE_FOLDER_ID
    python main.py --telefono 51999888777                   # envia solo a ese numero
    python main.py                                          # corrida completa
"""
import argparse
import os
import re
import sys
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

import pandas as pd
from dotenv import load_dotenv

from alerta import calculo, contrato, seguridad, whatsapp

load_dotenv()
RAIZ = Path(__file__).resolve().parent
DATA = Path(os.getenv("ALERTA_DATA", RAIZ / "data"))  # en tests apunta a una carpeta temporal
SILVER, GOLD = DATA / "silver", DATA / "gold"
LIMA = timezone(timedelta(hours=-5))
DIARIAS, MENSUALES, MAESTROS = ["sell_out", "workday"], ["cuotas", "mensual"], ["promotores", "tiendas"]


LOG_CORRIDA = None  # copia de todo lo que se imprime (auditoria): DATA/logs/corrida_AAAAMMDD_HHMMSS.txt


def log(msg):
    print(msg, flush=True)
    if LOG_CORRIDA:
        with open(LOG_CORRIDA, "a", encoding="utf-8") as fh:
            fh.write(f"{msg}\n")


def ingestar(entrada: Path):
    """Valida cada archivo de la carpeta y lo guarda como particion parquet (idempotente)."""
    errores, avisos, cargado = [], [], {}
    trabajos = [(t, entrada / "maestros" / t, SILVER / t) for t in MAESTROS]
    for carpeta in sorted((entrada / "mensual").glob("*")):
        trabajos += [(t, carpeta / t, SILVER / t / f"mes={carpeta.name}") for t in MENSUALES]
    for carpeta in sorted((entrada / "diario").glob("*")):
        trabajos += [(t, carpeta / t, SILVER / t / f"fecha={carpeta.name}") for t in DIARIAS]
    for tabla, base, destino in trabajos:
        df, err, adv = contrato.cargar_tabla(tabla, base)
        if df is None and not err:
            continue
        errores += err; avisos += adv
        if df is not None and not err:
            destino.mkdir(parents=True, exist_ok=True)
            df.to_parquet(destino / "data.parquet", index=False)
            cargado.setdefault(tabla, 0)
            cargado[tabla] += len(df)
    return cargado, errores, avisos


def leer_silver(tabla, desde=None, hasta=None):
    ruta = SILVER / tabla
    if not ruta.exists():
        return None
    archivos = sorted(ruta.rglob("data.parquet"))
    if not archivos:
        return None
    df = pd.concat([pd.read_parquet(f) for f in archivos], ignore_index=True)
    if desde is not None and "fecha" in df:
        df = df[(df["fecha"] >= desde) & (df["fecha"] <= hasta)]
    return df


def leer_claves(ruta):
    """Claves (nombre o id_promotor normalizados) de una lista CSV/XLSX: marcha blanca o baja."""
    if ruta.lower().endswith(("xlsx", "xlsm")):
        sel = pd.read_excel(ruta, dtype=str)
    else:  # separador ; o , (con una sola columna, adivinar el separador lo rompe)
        linea = open(ruta, encoding="utf-8-sig").readline()
        sel = pd.read_csv(ruta, dtype=str, sep=";" if ";" in linea else ",", encoding="utf-8-sig")
    sel.columns = [str(c).strip().lower() for c in sel.columns]
    if not {"nombre", "id_promotor"} & set(sel.columns):
        sys.exit(f"{ruta} debe tener columna 'nombre' o 'id_promotor'. Columnas: {list(sel.columns)}")
    from alerta import fuente_maqueta
    return {fuente_maqueta._clave(v) for c in ("nombre", "id_promotor") if c in sel for v in sel[c].dropna()}


def completos(r):
    """--solo-completos: con telefono unico, variable y cuota, y asistencia que no supere al tareo (mes y semana)."""
    return r["telefono"].notna() & ~r["telefono_repetido"] & (r["variable_soles"].fillna(0) > 0) & \
        (r["cuota_total"] > 0) & (r["dias_asistidos"] <= r["dias_programados"]) & \
        ~(r["dias_asistidos_semana"] > r["dias_programados_semana"])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--entrada", help="carpeta local (si no se indica, se baja de Google Drive)")
    ap.add_argument("--fecha", help="fecha de corte AAAA-MM-DD (por defecto: ultimo dia con sell out)")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--limite", type=int, default=0)
    ap.add_argument("--telefono", default="")
    ap.add_argument("--a-numero", default="", help="PRUEBA: redirige los mensajes a este numero (por defecto solo 1; usar --limite)")
    ap.add_argument("--forzar", action="store_true", help="reenviar aunque ya se haya enviado esa fecha")
    ap.add_argument("--alcances", help="PILOTO: archivo 'Alcances Motorola AAAA MM.xlsx' como unica fuente (salta pasos 1-4)")
    ap.add_argument("--maqueta", help="Maqueta_alertas_motorola.xlsx como unica fuente (plantilla avance_acumulado)")
    ap.add_argument("--telefonos", help="con --alcances o --maqueta: CSV/XLSX con columnas dni o nombre, y telefono")
    ap.add_argument("--solo-excel", action="store_true", help="con --maqueta: solo genera el Excel de calculo (no envia)")
    ap.add_argument("--lista", help="con --maqueta: CSV/XLSX con columna nombre o id_promotor; solo envia a esos (marcha blanca)")
    ap.add_argument("--baja", help="con --maqueta: CSV/XLSX con columna nombre o id_promotor; nunca se les envia (se revisa en cada corrida)")
    ap.add_argument("--salida",help="carpeta del Excel de calculo e historial (por defecto ALERTA_DATA/salida)")
    ap.add_argument("--abrir", action="store_true", help="con --solo-excel: abre el Excel al terminar")
    ap.add_argument("--solo-completos", action="store_true",
                    help="con --alcances: envia solo a promotores con telefono, variable > 0 y cuota > 0 (lista los excluidos)")
    ap.add_argument("--canal", choices=["whatsapp", "correo"], default=os.getenv("ALERTA_CANAL", "whatsapp"),
                    help="correo = mismo calculo y texto, enviado por el Outlook del usuario (alerta/correo.py)")
    ap.add_argument("--a-correo", default="", help="PRUEBA (--canal correo): redirige los correos a esta direccion "
                                                   "(por defecto solo 1; usar --limite)")
    ap.add_argument("--plantilla", default=os.getenv("WA_TEMPLATE_NAME", "reporte_promotor_v2"),
                    help="plantilla de Meta (por defecto WA_TEMPLATE_NAME)")
    a = ap.parse_args()
    if a.alcances and a.plantilla == "hello_world":
        a.plantilla = "reporte_promotor_v2"
    if a.a_numero:
        a.a_numero = "".join(ch for ch in a.a_numero if ch.isdigit())
        if not re.fullmatch(r"519\d{8}", a.a_numero):
            sys.exit(f"--a-numero invalido: {a.a_numero} (formato 519XXXXXXXX)")
        a.limite = a.limite or 1
    if a.a_correo:
        if "@" not in a.a_correo or a.canal != "correo":
            sys.exit("--a-correo requiere --canal correo y una direccion valida")
        a.limite = a.limite or 1

    hoy = datetime.now(LIMA).date()
    mes = (a.fecha or hoy.isoformat())[:7]
    global LOG_CORRIDA
    LOG_CORRIDA = DATA / "logs" / f"corrida_{datetime.now(LIMA):%Y%m%d_%H%M%S}{'_dryrun' if a.dry_run else ''}.txt"
    LOG_CORRIDA.parent.mkdir(parents=True, exist_ok=True)
    log(f"Corrida {datetime.now(LIMA):%d/%m/%Y %H:%M} | args: {' '.join(sys.argv[1:])}")

    if a.maqueta:  # Fase 4: las formulas de la maqueta se rehacen en Python (alerta/fuente_maqueta.py)
        from alerta import fuente_maqueta
        try:
            fc, r = fuente_maqueta.leer(a.maqueta, a.telefonos, cambio_tienda=True)
            from alerta import jerarquia, prorrateo  # reemplazos a mitad de mes: comision x dias efectivos (29/10/2026)
            r = prorrateo.aplicar(r, jerarquia.cargar(DATA / "jerarquia.csv"), fc)
            print(prorrateo.resumen(r))
        except (ValueError, KeyError, FileNotFoundError, PermissionError) as e:
            sys.exit(f"No se pudo leer la maqueta: {e}\n(Si el archivo esta abierto en Excel, cerrarlo.) No se envio nada.")
        log(f"Maqueta: {len(r)} promotores al {fc:%d/%m/%Y} | fijos con cuota: {int((r['motivo_exclusion'] == '').sum())} | "
            f"sin telefono: {int(r['telefono'].isna().sum())} | filas de CUOTA sin PDV en el diccionario: "
            f"{r.attrs.get('cuota_sin_cruce', 0)}")
        log(f"Ventas: {r.attrs.get('fuente_ventas', '')}")
        destino = GOLD / "alerta" / f"fecha={fc:%Y-%m-%d}"
        destino.mkdir(parents=True, exist_ok=True)
        extras, r.attrs = dict(r.attrs), {}  # attrs (tablas de trazabilidad) no van al parquet
        r.to_parquet(destino / "data.parquet", index=False)
        r.attrs = extras
        canal = fuente_maqueta
        if a.canal == "correo":  # respaldo por correo: destinatario = employee.email del DW, no el telefono
            from alerta import correo as canal
            r = canal.agregar_correos(r)
            r.attrs = extras
            log(f"Correo: {int(r['correo'].notna().sum())} de {len(r)} promotores con correo en el DW | "
                f"repetidos: {int(r['correo_repetido'].sum())} | remitente: {canal.remitente()}")
        from alerta import salida_excel
        ok = canal.completos(r)
        estado = pd.Series(["LISTO" if o else canal.motivos(f) for o, (_, f) in zip(ok, r.iterrows())], index=r.index)
        xlsx, tabla = salida_excel.escribir(fc, r, a.plantilla, a.salida or (DATA / "salida"), estado, maqueta=a.maqueta)
        try:  # Resumen_mes_acumulado.xlsx (archivo fijo): totales y variacion vs la corrida anterior (pedido 29/10/2026)
            import comparar_calculos
            # Variacion ENTRE CORTES (usuario 29/10): la ultima corrida del corte anterior vs esta corrida
            previos = sorted((p for p in (DATA / "calculos").glob("fecha=*/corrida=*.parquet")
                              if p.parent.name.split("fecha=")[-1] < f"{fc:%Y-%m-%d}"),
                             key=lambda p: (p.parent.name, p.name.split("corrida=")[-1]))
            antes = pd.read_parquet(previos[-1]) if previos else None
            ruta_res = comparar_calculos.escribir_resumen_fijo(antes, tabla, previos[-1].parent.name + "/" + previos[-1].name if previos else "", f"esta corrida {datetime.now():%d/%m/%Y %H:%M}", fc,
                                                                 ruta=Path(a.salida or (DATA / "salida")) / "Resumen_mes_acumulado.xlsx")
            print(f"Resumen mes acumulado: {ruta_res}")
        except Exception as e:
            print(f"Resumen mes acumulado: no se pudo generar ({type(e).__name__}: {e}). El calculo sigue.")
        version = salida_excel.registrar(tabla, fc, DATA, a.maqueta)
        log(f"Excel de calculo: {xlsx} | listos: {int(ok.sum())} de {len(r)}")
        log(f"Version guardada: {version}")
        nc = r.attrs.get("no_cruza")
        for tipo, n in (nc["tipo"].value_counts().items() if nc is not None else []):
            log(f"  NO CRUZA  {tipo}: {n}")  # el detalle queda en el log de la corrida
        for _, f in (nc.iterrows() if nc is not None else []):
            if LOG_CORRIDA:
                with open(LOG_CORRIDA, "a", encoding="utf-8") as fh:
                    fh.write(f"    {f['tipo']} | {f['detalle']} | {f['valor']}\n")
        if a.solo_excel:
            if a.abrir:
                os.startfile(xlsx)
            return
        if a.lista:  # marcha blanca: solo los promotores de la lista (columna nombre o id_promotor)
            claves = leer_claves(a.lista)
            en = r["nombre"].map(fuente_maqueta._clave).isin(claves) | r["id_promotor"].map(fuente_maqueta._clave).isin(claves)
            log(f"Marcha blanca: {int(en.sum())} de {len(claves)} promotores de la lista encontrados")
            r, ok = r[en], ok[en]
        if a.baja and Path(a.baja).exists():  # lista de BAJA: se respeta antes de cada envio (columna nombre o id_promotor)
            claves = leer_claves(a.baja)
            fuera = r["nombre"].map(fuente_maqueta._clave).isin(claves) | r["id_promotor"].map(fuente_maqueta._clave).isin(claves)
            for _, f in r[fuera].iterrows():
                log(f"  BAJA  {f['id_promotor']}  {f['nombre']}")
            log(f"Lista de baja: {int(fuera.sum())} promotores excluidos ({a.baja})")
            r, ok = r[~fuera], ok[~fuera]
        from alerta import bases_rrhh  # 26/11/2026 (usuario): cesado en Talent (HC TOTAL) -> no se le envia
        ces = bases_rrhh.cesados()
        if ces:
            mails = r["correo"].fillna("").astype(str).str.strip().str.lower() if "correo" in r else pd.Series("", index=r.index)
            fuera = r["nombre"].map(fuente_maqueta._clave).isin(ces) | mails.isin(ces)
            for _, f in r[fuera].iterrows():
                log(f"  CESADO TALENT  {f['id_promotor']}  {f['nombre']}")
            log(f"Cesados en Talent: {int(fuera.sum())} promotores excluidos")
            r, ok = r[~fuera], ok[~fuera]
        if a.solo_completos:
            for _, f in r[~ok].iterrows():
                log(f"  EXCLUIDO  {f['id_promotor']}  {f['nombre']}  ({canal.motivos(f)})")
            r = r[ok]
            log(f"Solo completos: {len(r)} promotores")
        return enviar(a, fc, r)

    if a.alcances:  # Piloto: el Excel de comisiones ya trae todo calculado
        from alerta import fuente_alcances
        try:
            fc, r = fuente_alcances.leer(a.alcances, a.telefonos)
        except (ValueError, KeyError, FileNotFoundError, PermissionError) as e:
            sys.exit(f"No se pudo leer la entrada: {e}\n(Si el archivo esta abierto en Excel, cerrarlo.) No se envio nada.")
        log(f"Alcances: {len(r)} promotores al {fc:%d/%m/%Y} | sin telefono: {int(r['telefono'].isna().sum())} | "
            f"sin pago en Resumen Pago: {int(r['comision_proyectada'].isna().sum())} | cuota 0: {int((r['cuota_total'] == 0).sum())}")
        for _, f in r[r["cruce"].str.startswith("parecido")].iterrows():  # nombre escrito distinto: revisar a ojo
            log(f"  REVISAR CRUCE  {f['id_promotor']}  {f['nombre']}  <-  {f['cruce']}")
        destino = GOLD / "alerta" / f"fecha={fc:%Y-%m-%d}"
        destino.mkdir(parents=True, exist_ok=True)
        r.to_parquet(destino / "data.parquet", index=False)
        if a.solo_completos:
            ok = completos(r)
            for _, f in r[~ok].iterrows():
                motivos = [("telefono invalido: " + repr(f["telefono_invalido"]), bool(f["telefono_invalido"])),
                           ("sin telefono", pd.isna(f["telefono"]) and not f["telefono_invalido"]),
                           ("telefono repetido con otro promotor", bool(f["telefono_repetido"])),
                           ("variable 0", not f["variable_soles"] > 0), ("cuota 0", not f["cuota_total"] > 0),
                           ("asistencia > tareo", f["dias_asistidos"] > f["dias_programados"]),
                           ("asistencia de la semana > tareo de la semana",
                            f["dias_asistidos_semana"] > f["dias_programados_semana"])]
                log(f"  EXCLUIDO  {f['id_promotor']}  {f['nombre']}  ({', '.join(m for m, c in motivos if c)})")
            r = r[ok]
            log(f"Solo completos: {len(r)} promotores")
        return enviar(a, fc, r)

    # 1. Entrada
    if a.entrada:
        entrada = Path(a.entrada)
    elif not os.getenv("GDRIVE_FOLDER_ID"):
        entrada = RAIZ / "entrada"  # modo local: la operacion deja los archivos en ./entrada
        if not entrada.exists():
            sys.exit("No existe la carpeta ./entrada (modo local) ni GDRIVE_FOLDER_ID (modo Drive).")
    else:
        from alerta import drive
        entrada = RAIZ / "_entrada"
        log(f"Descargando Drive (maestros, mensual/{mes}, diario/{mes})...")
        drive.descargar(os.environ["GDRIVE_FOLDER_ID"], entrada, solo=["maestros", f"mensual/{mes}", f"diario/{mes}"])

    # 2. Validacion + parquet
    cargado, errores, avisos = ingestar(entrada)
    log(f"Cargado a parquet: {cargado}")
    for e in errores:
        log(f"  ERROR  {e}")
    if errores:
        sys.exit("Archivos con errores de contrato: no se envia nada. Corregir y volver a correr.")

    # 3. Fecha de corte y datos del mes
    fechas = sorted(p.name.split("=")[1] for p in (SILVER / "sell_out").glob("fecha=*")) if (SILVER / "sell_out").exists() else []
    fc = pd.Timestamp(a.fecha or (fechas[-1] if fechas else hoy.isoformat()))
    im = fc.replace(day=1)
    if fc.strftime("%Y-%m-%d") not in fechas:
        sys.exit(f"No hay sell out para {fc:%Y-%m-%d}: no se envia nada.")
    if not a.fecha and (pd.Timestamp(hoy) - fc).days > calculo.P["desfase_max_dias"]:
        sys.exit(f"El ultimo sell out es del {fc:%Y-%m-%d} (desactualizado): no se envia nada.")

    t = {"promotores": leer_silver("promotores"), "tiendas": leer_silver("tiendas"),
         "cuotas": leer_silver("cuotas"), "mensual": leer_silver("mensual"),
         "sell_out": leer_silver("sell_out", im, fc), "workday": leer_silver("workday", im, fc)}
    for obligatoria in ("promotores", "cuotas", "sell_out"):
        if t[obligatoria] is None:
            sys.exit(f"Falta la tabla obligatoria '{obligatoria}': no se envia nada.")
    for aviso in avisos + contrato.validar_referencias(t):
        log(f"  AVISO  {aviso}")

    # 4. Calculo
    r = calculo.calcular(fc, t["promotores"], t["cuotas"], t["sell_out"], t["workday"], t["mensual"])
    destino = GOLD / "alerta" / f"fecha={fc:%Y-%m-%d}"
    destino.mkdir(parents=True, exist_ok=True)
    r.to_parquet(destino / "data.parquet", index=False)
    log(f"Calculo: {len(r)} promotores al {fc:%d/%m/%Y} -> {destino}")
    enviar(a, fc, r)


COLUMNAS_LOG = ["id_promotor", "telefono", "estado", "message_id", "detalle", "hora"]
YA_ENVIADO = ("OK", "DUDOSO")  # DUDOSO = sin respuesta de Meta: pudo llegar; no se reenvia solo (evita duplicados)
MAX_ERRORES_SEGUIDOS = 5


def leer_log(ruta):
    if not ruta.exists():
        return pd.DataFrame(columns=COLUMNAS_LOG)
    return pd.read_csv(ruta, dtype=str).fillna("")


def anotar(ruta, fila):
    """Registra cada envio apenas ocurre (si la corrida se corta, al reanudar no se repite nadie)."""
    ruta.parent.mkdir(parents=True, exist_ok=True)
    nuevo = not ruta.exists()
    pd.DataFrame([fila], columns=COLUMNAS_LOG).to_csv(ruta, mode="a", header=nuevo, index=False, encoding="utf-8")


def enviar(a, fc, r):
    if getattr(a, "canal", "whatsapp") == "correo":
        return enviar_correo(a, fc, r)
    # 5. Envio
    carpeta = GOLD / ("envios_prueba" if a.a_numero else "envios") / f"fecha={fc:%Y-%m-%d}"
    log_envios = carpeta / ("envios.csv" if not a.a_numero else f"envios_{datetime.now(LIMA):%Y%m%d_%H%M%S}.csv")
    if not a.a_numero and not a.forzar:  # reanudar: no repetir a quien ya recibio (o pudo recibir) el mensaje
        previo = leer_log(log_envios)
        hechos = set(previo.loc[previo["estado"].isin(YA_ENVIADO), "telefono"])
        dudosos = previo.loc[previo["estado"] == "DUDOSO", "id_promotor"].tolist()
        if hechos:
            log(f"Reanudando: {len(hechos)} ya enviados el {fc:%d/%m} se omiten"
                + (f" (revisar a mano los DUDOSOS: {dudosos[:10]})" if dudosos else ""))
            r = r[~r["telefono"].astype(str).isin(hechos)]
            if r.empty:
                log(f"Ya se envio a todos para el {fc:%Y-%m-%d}. Nada que hacer (--forzar para reenviar).")
                return
    if a.telefono:
        r = r[r["telefono"] == a.telefono]
    if a.limite:
        r = r.head(a.limite)
    mensajes = []
    for _, f in r.iterrows():
        p = whatsapp.payload(f, a.plantilla)
        if a.a_numero:
            p["to"] = a.a_numero
        mensajes.append((f, p))

    # 6. Barreras de seguridad (alerta/seguridad.py): todo o nada
    log(f"Seguridad: {seguridad.describir()}")
    bloqueos = seguridad.revisar([p["to"] for _, p in mensajes], r)
    for b in bloqueos:
        log(f"  BLOQUEO  {b}")
    if bloqueos and not a.dry_run:
        sys.exit("Barreras de seguridad: no se envio ningun mensaje. Ver README > Seguridad.")
    if bloqueos:
        log("  (dry-run: en un envio real estas barreras bloquearian todo)")

    # 7. Chequeo previo con Meta (token, numero emisor, plantilla aprobada): sin esto no sale nada
    if not a.dry_run:
        problemas = whatsapp.verificar(a.plantilla)
        for pr in problemas:
            log(f"  META  {pr}")
        if problemas:
            sys.exit("Chequeo con Meta fallido: no se envio ningun mensaje.")
        log(f"Meta OK: plantilla {a.plantilla} aprobada. Enviando {len(mensajes)} mensajes; registro en {log_envios}")

    filas, seguidos = [], 0
    for f, p in mensajes:
        if a.dry_run:
            est, mid, det = "DRY-RUN", "", " | ".join(x["text"] for x in p["template"].get("components", [{}])[0].get("parameters", []))
        else:
            est, mid, det = whatsapp.enviar(p)
            fila = {"id_promotor": f["id_promotor"], "telefono": p["to"], "estado": est, "message_id": mid,
                    "detalle": det, "hora": datetime.now(LIMA).isoformat()}
            anotar(log_envios, fila)
            time.sleep(0.25)
        log(f"  {est:8} {p['to']}  {det}")
        filas.append({"estado": est})
        seguidos = seguidos + 1 if est == "ERROR" else 0
        if seguidos >= MAX_ERRORES_SEGUIDOS:
            log(f"\n{MAX_ERRORES_SEGUIDOS} errores seguidos: se detiene para no insistir. Revisar el error y volver a correr "
                f"(reanuda sin repetir a los ya enviados).")
            break
    ok = sum(f["estado"] in ("OK", "DRY-RUN") for f in filas)
    log(f"\nListo. OK: {ok} | Errores/dudosos: {len(filas) - ok} | Pendientes sin intentar: {len(mensajes) - len(filas)}")
    if len(filas) - ok or len(mensajes) - len(filas):
        sys.exit(1)


def enviar_correo(a, fc, r):
    """Canal de correo (alerta/correo.py): mismas reglas que WhatsApp (reanudar sin repetir, tope por corrida,
    modo prueba solo a --a-correo, corte por errores seguidos). El registro guarda el correo en la columna telefono."""
    from alerta import correo
    carpeta = GOLD / ("envios_correo_prueba" if a.a_correo else "envios_correo") / f"fecha={fc:%Y-%m-%d}"
    log_envios = carpeta / ("envios.csv" if not a.a_correo else f"envios_{datetime.now(LIMA):%Y%m%d_%H%M%S}.csv")
    if not a.a_correo and not a.forzar:
        previo = leer_log(log_envios)
        hechos = set(previo.loc[previo["estado"].isin(YA_ENVIADO), "telefono"])
        if hechos:
            log(f"Reanudando: {len(hechos)} correos ya enviados el {fc:%d/%m} se omiten")
            r = r[~r["correo"].astype(str).isin(hechos)]
            if r.empty:
                log(f"Ya se envio a todos para el {fc:%Y-%m-%d}. Nada que hacer (--forzar para reenviar).")
                return
    if a.limite:
        r = r.head(a.limite)
    modo, _, maximo = seguridad.config()
    log(f"Seguridad: modo={modo} | max={maximo} | canal=correo | remitente: {correo.remitente()}")
    bloqueos = []
    if modo != "produccion" and not a.a_correo:
        bloqueos.append(f"modo {modo}: por correo solo se envia a --a-correo (ALERTA_MODO=produccion para envio real)")
    if len(r) > maximo:
        bloqueos.append(f"{len(r)} correos superan WA_MAX_ENVIOS={maximo} (modo {modo})")
    if not a.a_correo and r["correo"].isna().any():
        bloqueos.append(f"{int(r['correo'].isna().sum())} promotores sin correo (usar --solo-completos)")
    for b in bloqueos:
        log(f"  BLOQUEO  {b}")
    if bloqueos and not a.dry_run:
        sys.exit("Barreras de seguridad: no se envio ningun correo.")
    if not a.dry_run:
        problemas = correo.verificar()
        for pr in problemas:
            log(f"  OUTLOOK  {pr}")
        if problemas:
            sys.exit("Outlook no esta listo: no se envio ningun correo.")
        log(f"Outlook OK. Enviando {len(r)} correos ({correo.asunto(fc)}); registro en {log_envios}")
    filas, seguidos = [], 0
    for _, f in r.iterrows():
        destino = a.a_correo or f["correo"]
        txt = correo.texto(f, a.plantilla)
        if a.dry_run:
            est, det = "DRY-RUN", " | ".join(txt.splitlines()[:2])
        else:
            est, _, det = correo.enviar(destino, correo.asunto(fc), correo.cuerpo_html(txt))
            anotar(log_envios, {"id_promotor": f["id_promotor"], "telefono": destino, "estado": est, "message_id": "",
                                "detalle": det, "hora": datetime.now(LIMA).isoformat()})
            correo.pausa()
        log(f"  {est:8} {destino}  {det}")
        filas.append(est)
        seguidos = seguidos + 1 if est == "ERROR" else 0
        if seguidos >= MAX_ERRORES_SEGUIDOS:
            log(f"\n{MAX_ERRORES_SEGUIDOS} errores seguidos: se detiene. Revisar Outlook y volver a correr (reanuda sin repetir).")
            break
    ok = sum(e in ("OK", "DRY-RUN") for e in filas)
    log(f"\nListo. OK: {ok} | Errores: {len(filas) - ok} | Pendientes sin intentar: {len(r) - len(filas)}")
    if len(filas) - ok or len(r) - len(filas):
        sys.exit(1)


if __name__ == "__main__":
    main()
