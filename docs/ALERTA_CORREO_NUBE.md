# Alerta Motorola por correo: lo que está desplegado en la nube

Documento de la alerta por correo **en producción** (diciembre 2026): GitHub Actions calcula y Power Automate envía.
Para la creación del flujo de Power Automate paso a paso, ver [NUBE_FLOW.md](NUBE_FLOW.md).

## 1. Arquitectura

```mermaid
flowchart LR
    subgraph Fuentes
        DW[(Fabric DW<br/>BI_motorolaDW<br/>Mototalk)]
        MQ[Maqueta de Peter<br/>CUOTA, VENTA_OPERADOR,<br/>ESCALAS, SEGMENTOS]
        AUX[correos.xlsx · baja.xlsx<br/>HC TOTAL]
    end
    subgraph Laptop["Laptop dBI (nube_sync.py)"]
        SUB[nube_subir.py<br/>sube lo que pega BI]
        REB[mantenimiento_correos.py<br/>lee rebotes del Outlook]
    end
    subgraph GitHub["GitHub (repo privado alerta-motorola)"]
        EST[(rama nube-estado<br/>fuentes, data, salida)]
        PA_DIA[[Alerta - corrida diurna<br/>7:13 y 8:43]]
        PA_ENV[[Alerta - envio 11am<br/>10:53 y 11:37]]
        PA_LUN[[Alerta - lunes<br/>12:07 a 18:07]]
    end
    RELOJ[Power Automate · Recurrence<br/>crea issue disparo:dia / disparo:envio]
    FLOW[Power Automate · flujo<br/>Marco - Alerta Motorola<br/>Teams webhook → Outlook V2]
    DEST[Promotores · Supervisores ·<br/>Coordinadores · Claudio · Evelyn ·<br/>Peter · Geraldine · BI]

    MQ --> SUB --> EST
    AUX --> SUB
    REB --> SUB
    RELOJ -- issue --> PA_DIA
    RELOJ -- issue --> PA_ENV
    DW --> PA_DIA
    EST --> PA_DIA --> EST
    EST --> PA_ENV
    EST --> PA_LUN
    PA_ENV -- POST JSON por correo --> FLOW
    PA_LUN -- POST JSON --> FLOW
    FLOW --> DEST
```

| Pieza | Dónde vive | Qué hace |
|---|---|---|
| **Código** | GitHub, rama `main` | Python 3.12: lee el DW y la maqueta, calcula y arma cada correo (asunto, HTML, CC y adjunto) |
| **Estado de la nube** | GitHub, rama `nube-estado` | Maqueta, `correos.xlsx`, `baja.xlsx`, parquet del DW, cálculos y salidas. Cada corrida lo lee y lo actualiza |
| **Corridas** | GitHub Actions (`ubuntu-latest`) | Workflows `alerta_dia.yml`, `alerta_envio.yml` y `alerta_lunes.yml`. La acción `.github/actions/preparar` instala Python, el driver ODBC 18 y baja la rama `nube-estado` |
| **Reloj externo** | Power Automate (Recurrence) | El cron de GitHub se atrasa o falla. A la hora exacta, un flujo crea un issue titulado `disparo:dia` o `disparo:envio`, que dispara el workflow. El workflow cierra el issue |
| **Envío** | Power Automate: flujo **"Marco - Alerta Motorola"** | Recibe un POST por correo (trigger *When a Teams webhook request is received*) y lo envía con **Office 365 Outlook – Send an email (V2)** desde la cuenta dBI. Queda en Enviados |
| **Laptop** | `nube_sync.py` (tarea de Windows, cada 2 h) | Sube a `nube-estado` lo que pega BI (maqueta, `correos.xlsx`, `baja.xlsx`) y lee los rebotes del Outlook, que la nube no puede leer |

## 2. Horarios (hora de Lima; lunes a sábado, domingo no corre)

| Workflow | Disparo | Qué hace | ¿Envía? |
|---|---|---|---|
| **Alerta - corrida diurna** | 7:13 y 8:43 (cron) + issue `disparo:dia` | Baja Mototalk del DW → parquet → cálculo → `Control_calidad.xlsx`. Si el DW no cambió, no recalcula | No |
| **Alerta - envio 11am** | 10:53 y 11:37 (cron) + issue `disparo:envio` | Asegura el cálculo del día y envía los 4 correos de la sección 3 | **Sí** |
| **Alerta - lunes** | Lunes 12:07, 14:07, 16:07 y 18:07 | Resumen ejecutivo y Mototalk vs operador, solo si hay un corte nuevo del operador en la maqueta | Sí |

Hay dos disparos por cada paso. El segundo no repite: una **marca por corte** evita enviar dos veces el mismo corte.

## 3. Correos que envía (Alerta - envio 11am)

| # | Correo | Script | Para | Copia |
|---|---|---|---|---|
| 1 | **Alerta de avance al promotor** | `main.py --canal correo` | Cada promotor (correo del DW o de HC TOTAL) | — |
| 2 | **Resumen por equipo** | `enviar_resumen_equipo.py` | Cada supervisor y coordinador | Secreto `CORREO_CC_RESUMEN` |
| 3 | **Resumen por coordinador** | `resumen_coordinador_supervisor.py` | Claudio | Evelyn, Peter, Geraldine y BI |
| 4 | **Resumen del envío** | `resumen_envio.py` | El usuario | — (cuántos salieron, rebotes, errores) |

Formato: **cuota / vendido** (la cuota primero) y avance en %. La venta es la del operador por tienda hasta su última fecha
reportada; después, Mototalk.

## 4. Candados (por qué un correo puede NO salir)

| Candado | Dónde | Efecto |
|---|---|---|
| `NUBE_MODO` | Variable del repo (hoy `real`) | `prueba` = todo va solo a `CORREO_PRUEBA`, con asunto `[PRUEBA]` |
| `ENVIO_OK` | Variable del repo (hoy `SI`) | `NO` = no envía nada |
| Celda **OK** de `Control_calidad.xlsx` | Salida del cálculo | Sin OK, el envío se detiene ("ENVIO DETENIDO por BI") |
| Corte nuevo | `corrida.py` | Si el DW no trae datos nuevos, no recalcula ni envía. Si el corte ya se envió, no se repite |
| Cuota del mes | Hoja CUOTA de la maqueta | Sin la cuota del mes, el cálculo se queda en el mes anterior. Ejemplo: al inicio de diciembre, hasta que Peter pegue la cuota |
| Lista de baja | `baja.xlsx` | Cesados, licencias y casos temporales (por ejemplo, Ordinola mientras cubre como supervisor) nunca reciben |
| Seguridad | `alerta/seguridad.py` | Sin variable, o con una comisión fuera de rango, no se informa |

## 5. Configuración en GitHub (Settings → Secrets and variables → Actions)

**Variables:** `NUBE_MODO`, `ENVIO_OK`, `CORREO_MOTOR` (`flow`), `LUNES_EJECUTIVO`, `LUNES_MOTOTALK_OPERADOR` e `INTRADIA_MODO`.

**Secretos** (solo los nombres, nunca los valores): `FABRIC_SERVER`, `FABRIC_DATABASE`, `FABRIC_REFRESH_TOKEN` (DW);
`FLOW_URL` y `FLOW_REMITENTE` (Power Automate); `CORREO_PRUEBA`; `CORREO_CC_RESUMEN`, `CORREO_RESUMEN_CS_PARA` y
`CORREO_RESUMEN_CS_CC` (destinatarios de resúmenes; si un secreto no existe, se usa el valor del código); y `CORREO_DISCLAIMER`.
Para subirlos se usa `nube_secretos.py` (desde la laptop, que lee `.env`).

## 6. Power Automate

| Flujo | Tipo | Función |
|---|---|---|
| **Marco - Alerta Motorola** | Instant cloud flow, trigger *Teams webhook* (no Premium) | Envía cada correo. Recibe `{"para", "cc", "asunto", "cuerpo" (HTML), "adjuntos": [{"Name", "ContentBytes"}]}` |
| **Reloj** (Recurrence) | Scheduled cloud flow | Crea los issues `disparo:dia` (7:50) y `disparo:envio` (10:50) en el repo |

- La URL del flujo lleva una firma secreta (`sig=`) y solo la conoce la nube (secreto `FLOW_URL`).
- Errores: `alerta/correo_flow.py` reintenta los 429 y los errores de red. Un 400, 401, 403 o 404 (URL mala o flujo apagado) no se reintenta y aparece en el resumen del envío.
- Límites: 300 envíos por minuto en el conector y 10,000 destinatarios por día. El envío diario es de unos 160 correos.
- Para cambiar el remitente a otra persona, ver [NUBE_FLOW.md](NUBE_FLOW.md#cambiar-el-remitente-que-los-correos-salgan-de-la-bandeja-de-otra-persona-de-marco).

## 7. Cómo revisar que salió

1. **GitHub → Actions → "Alerta - envio 11am"**: la corrida del día en verde. El log trae `Listo. OK: N | Errores: 0` y `Enviados: X de Y`.
2. **Correo "Resumen del envío"** en la bandeja dBI.
3. **Outlook → Enviados**: los correos salen desde la cuenta dBI.
4. **Power Automate → Run history** del flujo: una corrida por correo.

## 8. Si algo falla

| Síntoma | Causa probable | Qué hacer |
|---|---|---|
| No corrió a las 11 | Cron de GitHub atrasado y reloj de Power Automate apagado | Actions → "Alerta - envio 11am" → *Run workflow*. Revisar el flujo Recurrence |
| `HTTP 401/404` en el resumen | El flujo se apagó o cambió su URL | Encender el flujo, copiar la URL nueva, `guardar_flow_url.py` y `nube_secretos.py` |
| "Sin data nueva en el DW" | Mototalk no cargó | Nada: corre en el siguiente disparo. Si sigue, revisar el DW |
| Todo llega con `[PRUEBA]` | `NUBE_MODO = prueba` | Cambiar la variable a `real`, solo con el OK dBI |
| Un promotor no recibe | Sin correo, rebotó, en `baja.xlsx` o no marca en Mototalk | Ver `Pendientes_correo.xlsx` (lo regenera la laptop) |
| Sigue en el mes anterior | Falta la cuota del mes en la maqueta | Que Peter pegue la hoja CUOTA. La siguiente corrida arranca el mes sola |

*Actualizado: 04/12/2026.*
