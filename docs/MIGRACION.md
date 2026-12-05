# Migración: del repo actual a `alerta-motorola-correo`

Este repositorio tiene **todo lo necesario para correr la alerta por correo**: código, pipelines, pruebas y datos.
**Hoy no ejecuta nada.** La producción sigue en el repo actual hasta el corte.

## Qué está apagado y por qué

| Pieza | Estado aquí | Al migrar |
|---|---|---|
| `alerta_dia.yml`, `alerta_envio.yml`, `alerta_lunes.yml` | Solo `workflow_dispatch` (a mano). Sin `schedule` ni `issues` | Copiar los disparadores del repo actual (abajo) |
| `NUBE_MODO` | Fijo en `prueba` dentro del workflow | Volver a `${{ vars.NUBE_MODO \|\| 'prueba' }}` |
| `ENVIO_OK` | Fijo en `NO` dentro del workflow | Volver a `${{ vars.ENVIO_OK \|\| 'NO' }}` |
| Secretos | **Ninguno cargado** | `python nube_secretos.py` desde la laptop (lee `.env`) |
| CI / CD | Activos: solo prueban y empaquetan, **no envían** | Sin cambios |

Sin secretos, una corrida manual no puede leer el DW ni enviar correos.

## Pipelines incluidos

| Pipeline | Entrada | Salida |
|---|---|---|
| **Corrida diurna** (`corrida.py dia`) | DW de Mototalk + maqueta + control | Parquet del día, cálculo, `Control_calidad.xlsx` |
| **Envío 11 am** (`corrida.py envio`) | Cálculo del día + candados | Alerta al promotor, resumen por equipo, resumen por coordinador, resumen del envío |
| **Lunes** (`corrida.py lunes`) | Corte nuevo del operador | Resumen ejecutivo, Mototalk vs operador |
| **Laptop** (`nube_subir.py`) | Maqueta, `correos.xlsx`, `baja.xlsx` | Rama `nube-estado` |
| **Local / DVC** (`dvc.yaml`) | Maqueta + DW | `data/raw`, `data/salida` |

## Datos (rama `nube-estado`)

Copia de la rama `nube-estado` de producción al **04/12/2026**: maqueta, `correos.xlsx`, `baja.xlsx`,
`promotores_mes.xlsx`, parquet de Mototalk, cálculos, marcas de envío, salidas y logs.

**Excepción:** `fuentes/bases_rrhh/` va como **plantilla vacía** (solo encabezados), porque el original tiene DNI,
salarios y datos personales. En el corte se cargan los archivos reales desde la laptop.

## Checklist del corte

1. Congelar cambios en el repo actual (último commit en `main`).
2. Copiar a `nube-estado` de este repo el estado del día (o volver a correr `nube_subir.py` apuntando a este repo), con las bases de RRHH reales.
3. `python nube_secretos.py` → crea los secretos aquí. Crear las variables `NUBE_MODO=prueba`, `ENVIO_OK=NO`, `CORREO_MOTOR=flow`.
4. Restaurar `NUBE_MODO` y `ENVIO_OK` en los 3 workflows (tabla de arriba).
5. Correr **a mano** "corrida diurna" y "envío" en prueba: todo llega solo a BI con `[PRUEBA]`. Comparar cifras con el repo actual.
6. Con OK: **apagar los horarios del repo actual** (o `ENVIO_OK=NO` allí) **antes** de encender los de aquí. Nunca los dos a la vez.
7. Restaurar los disparadores (abajo), cambiar el reloj de Power Automate para que cree los issues en **este** repo, y poner `NUBE_MODO=real`, `ENVIO_OK=SI`.
8. Primer día: revisar el resumen del envío y Enviados.

## Disparadores a restaurar

```yaml
# alerta_dia.yml
on:
  schedule:
    - cron: "13 12 * * 1-6"   # 07:13 Lima
    - cron: "43 13 * * 1-6"   # 08:43 Lima
  workflow_dispatch:
  issues:
    types: [opened]           # reloj de Power Automate: issue 'disparo:dia'

# alerta_envio.yml
on:
  schedule:
    - cron: "53 15 * * 1-6"   # 10:53 Lima
    - cron: "37 16 * * 1-6"   # 11:37 Lima
  workflow_dispatch:
  issues:
    types: [opened]           # issue 'disparo:envio'

# alerta_lunes.yml
on:
  schedule:
    - cron: "7 17,19,21,23 * * 1"   # 12:07 a 18:07 Lima
  workflow_dispatch:
```

## Fuera de este repo

WhatsApp, intradía, BI (MCP y tablas), segmentación, nuevos ingresos, stock, trainers y cierres de comisión siguen
en el repo actual.
