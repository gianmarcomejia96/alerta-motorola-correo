"""Barreras antes de enviar por WhatsApp. Todo o nada: si una barrera falla, no sale NINGUN mensaje.

Variables de entorno (.env en local, Variables del repo en GitHub):
    ALERTA_MODO          prueba (por defecto) | produccion
    WA_NUMEROS_PRUEBA    en modo prueba, unicos destinos permitidos (separados por coma)
    WA_MAX_ENVIOS        maximo de mensajes por corrida (por defecto 5 en prueba, 300 en produccion)
"""
import os
import re

import pandas as pd

from .calculo import P, SEG

PATRON_TELEFONO = re.compile(r"^519\d{8}$")
MAX_POR_DEFECTO = {"prueba": 5, "produccion": 300}

# Comision maxima posible segun la escala: mejor caso de ventas (segmentos con tope o comodin) + training completo
_seg = SEG.set_index("codigo")
_max_ventas = max((_seg["peso"] * _seg["tope"]).sum(), max(c["resultado"] for c in P["comodines"].values()) * P["peso_ventas"])
FACTOR_MAXIMO = _max_ventas + P["training"]["peso"]


def config():
    modo = os.getenv("ALERTA_MODO", "prueba").strip().lower() or "prueba"
    numeros = {n.strip() for n in os.getenv("WA_NUMEROS_PRUEBA", "").split(",") if n.strip()}
    maximo = os.getenv("WA_MAX_ENVIOS", "").strip()
    return modo, numeros, int(maximo) if maximo else MAX_POR_DEFECTO.get(modo, 0)


def revisar(destinos, r):
    """destinos: telefonos a los que se enviaria; r: calculo de esos promotores. Devuelve la lista de bloqueos."""
    modo, numeros, maximo = config()
    bloqueos = []
    if modo not in MAX_POR_DEFECTO:
        return [f"ALERTA_MODO='{modo}' no es valido (prueba | produccion)"]

    malos = sorted({d for d in destinos if not PATRON_TELEFONO.match(str(d))})
    if malos:
        bloqueos.append(f"{len(malos)} telefonos con formato invalido (ej. {malos[:3]})")
    if modo == "prueba":
        if not numeros:
            bloqueos.append("modo prueba sin WA_NUMEROS_PRUEBA: defina los numeros de prueba permitidos")
        fuera = sorted(set(destinos) - numeros)
        if numeros and fuera:
            bloqueos.append(f"modo prueba: {len(fuera)} destinos no estan en WA_NUMEROS_PRUEBA (ej. {fuera[:3]})")
    if len(destinos) > maximo:
        bloqueos.append(f"{len(destinos)} mensajes superan WA_MAX_ENVIOS={maximo} (modo {modo})")

    dup = r["telefono"][r["telefono"].duplicated()].unique().tolist()
    if dup:
        bloqueos.append(f"telefonos repetidos entre promotores: {dup[:3]}")
    if "variable_soles" in r:  # sin variable la comision sale S/ 0.00 aunque venda: no se informa
        sin_var = r.loc[r["variable_soles"].fillna(0) <= 0, "id_promotor"].tolist()
        if sin_var:
            bloqueos.append(f"{len(sin_var)} promotores con variable 0 o vacia (la comision saldria S/ 0.00): {sin_var[:5]}")
    if "cuota_total" in r:
        sin_cuota = r.loc[r["cuota_total"].fillna(0) <= 0, "id_promotor"].tolist()
        if sin_cuota:
            bloqueos.append(f"{len(sin_cuota)} promotores con cuota 0 (el mensaje diria '0 de 0 equipos'): {sin_cuota[:5]}")
    for col in [c for c in ("comision", "comision_proyectada") if c in r]:
        tope = r["variable_soles"] * FACTOR_MAXIMO + 0.01
        raros = r.loc[r[col].isna() | (r[col] < 0) | (r[col] > tope), "id_promotor"].tolist()
        if raros:
            bloqueos.append(f"{col} fuera de rango [0, {FACTOR_MAXIMO:.3f} x variable] en {raros[:5]}: revisar datos")
    return bloqueos


def describir():
    modo, numeros, maximo = config()
    destinos = ", ".join(f"...{n[-3:]}" for n in sorted(numeros)) or "ninguno"
    return f"modo={modo} | max={maximo} | numeros de prueba: {destinos}"
