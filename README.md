# Alerta Motorola · Fase 1: alertas por correo desde la nube

> **Cada día, a las 11:00, unos 160 correos personalizados salen solos**: a cada promotor de Motorola Perú con su
> avance del mes, y a supervisores, coordinadores y gerencia con el resumen de su equipo.
> Los calcula **GitHub Actions** y los envía **Power Automate**, sin servidores propios ni intervención manual.

> **Este repositorio tiene el pipeline completo de correo** (código, workflows, pruebas y datos en la rama `nube-estado`),
> listo para la migración. **Hoy no ejecuta nada**: los horarios están apagados y no hay secretos. Ver [docs/MIGRACION.md](docs/MIGRACION.md).

![Estado](https://img.shields.io/badge/estado-en%20producción-00463c)
![Versión](https://img.shields.io/badge/versión-v1.1.0-00463c)
![Frecuencia](https://img.shields.io/badge/envío-lunes%20a%20sábado%2011%3A00-e6f5c8?labelColor=00463c)
![Stack](https://img.shields.io/badge/stack-Python%20·%20GitHub%20Actions%20·%20Power%20Automate%20·%20Microsoft%20Fabric-555)

| | |
|---|---|
| **Qué resuelve** | Antes el avance se armaba a mano en Excel. Hoy cada promotor recibe su cifra exacta (cuota, venta, premium, ultra, comisión y lo que debe vender por día) y cada líder ve a su equipo, todos los días a la misma hora |
| **Cómo** | Datos de Mototalk (Microsoft Fabric) y del operador → motor de cálculo en Python → correos HTML → Outlook vía Power Automate |
| **Costo de infraestructura** | Ninguno adicional: GitHub Actions (repo privado) y Power Automate incluido en Office 365, sin licencia Premium |
| **Confiabilidad** | Dos disparos por paso, un reloj externo, 7 candados antes de enviar y ningún reenvío del mismo corte |

---

## Arquitectura

```mermaid
flowchart LR
    subgraph F["1 · Fuentes"]
        DW[("Mototalk<br/>DW Microsoft Fabric")]
        MQ["Maqueta comercial<br/>cuota · venta operador · escalas"]
        HC["Control<br/>correos · bajas · HC TOTAL"]
    end
    subgraph G["2 · GitHub · procesamiento"]
        D[["Corrida diurna<br/>7:13 / 8:43"]]
        E[["Envío<br/>10:53 / 11:37"]]
        L[["Lunes<br/>12:07 a 18:07"]]
        S[("Rama nube-estado<br/>datos versionados")]
    end
    subgraph P["3 · Power Automate · entrega"]
        R(["Reloj<br/>7:50 / 10:50"])
        W["Flujo de envío<br/>webhook → Outlook"]
    end
    subgraph Q["4 · Destinatarios"]
        PR["Promotores"]
        SC["Supervisores y<br/>coordinadores"]
        GE["Gerencia"]
    end
    BI["Laptop de BI"] -- sube maqueta y control --> S
    MQ --> BI
    HC --> BI
    DW -- lee --> D
    S <--> D
    S --> E
    S --> L
    R -- dispara --> D
    R -- dispara --> E
    E -- 1 POST por correo --> W
    L -- POST --> W
    W --> PR
    W --> SC
    W --> GE
```

| Capa | Pieza | Rol |
|---|---|---|
| **Fuentes** | Microsoft Fabric (DW de Mototalk) | Venta diaria registrada por cada promotor |
| | Maqueta comercial (Excel) | Cuotas del mes, venta cerrada del operador, escalas de variable, segmentos de producto |
| | HC TOTAL, `correos.xlsx`, `baja.xlsx` | Quién es promotor, su correo y quién no debe recibir (cesados, licencias) |
| **Procesamiento** | GitHub Actions + Python 3.12 | Motor de cálculo: avance por tienda y promotor, premium y ultra, comisión, meta diaria. Control de calidad |
| **Datos** | Rama `nube-estado` | Fuentes, parquet de Mototalk, cálculos, salidas y marcas de envío. Un commit por corrida |
| **Entrega** | Power Automate | *Recurrence*: reloj exacto. *Webhook → Outlook V2*: envía cada correo desde la cuenta corporativa |

---

## Un día de operación

```mermaid
sequenceDiagram
    autonumber
    participant PA as Power Automate (reloj)
    participant GH as GitHub Actions
    participant DW as Fabric DW
    participant EST as nube-estado
    participant FL as Power Automate (envío)
    participant D as Destinatarios
    Note over GH: 7:13 cron · 7:50 reloj · 8:43 respaldo
    PA->>GH: disparo:dia
    GH->>DW: baja Mototalk del mes
    GH->>EST: lee maqueta y control
    GH->>GH: calcula y valida (control de calidad)
    GH->>EST: guarda cálculo (parquet inmutable)
    Note over GH: 10:50 reloj · 10:53 cron · 11:37 respaldo
    PA->>GH: disparo:envio
    GH->>GH: candados (modo, OK, corte nuevo, cuota, bajas)
    loop por cada correo
        GH->>FL: POST {para, cc, asunto, html}
        FL->>D: Outlook
    end
    GH->>EST: marca "corte enviado" (no se repite)
    GH->>FL: resumen del envío a BI
```

| Hora (Lima) | Paso | Envía |
|---|---|---|
| 7:13 · 7:50 · 8:43 | **Corrida diurna:** Mototalk → cálculo → control de calidad | No |
| 10:50 · 10:53 · 11:37 | **Envío:** candados → correos → marca de corte | **Sí** |
| Lunes 12:07–18:07 | **Lunes:** resumen ejecutivo y Mototalk vs operador, si hay corte nuevo | Sí |

Domingo no corre. Si el cron de GitHub se atrasa, el reloj de Power Automate dispara a la hora exacta. Si un disparo falla, el siguiente lo cubre.

---

## Qué correos salen

| Correo | Para | Copia | Contenido |
|---|---|---|---|
| **Alerta al promotor** | Cada promotor | — | Su avance (cuota / vendido), premium y ultra, comisión acumulada y equipos por día para llegar a la meta |
| **Resumen por equipo** | Cada supervisor y coordinador | Configurable | Avance de cada persona de su equipo |
| **Resumen por coordinador** | Gerencia comercial | Cliente, administración y BI | Una fila por coordinador: equipos, premium y ultra |
| **Resumen del envío** | BI | — | Cuántos salieron, rebotes y errores |

Todas las cifras van como **cuota / vendido** y avance en %. La venta es la del operador por tienda hasta su última
fecha reportada; desde ahí, Mototalk.

---

## Candados: nunca sale una cifra equivocada ni repetida

| # | Candado | Efecto |
|---|---|---|
| 1 | **Modo prueba** (`NUBE_MODO`) | En prueba, todo va solo a BI con asunto [PRUEBA] |
| 2 | **Interruptor** (`ENVIO_OK`) | Apaga todo el envío sin tocar el código |
| 3 | **OK de calidad** | Si el control de calidad no da OK, no se envía |
| 4 | **Corte nuevo** | Sin datos nuevos no recalcula; un corte ya enviado no se repite |
| 5 | **Cuota del mes** | Sin la cuota del mes, el cálculo se queda en el mes anterior: nunca inventa |
| 6 | **Lista de baja** | Cesados, licencias y casos temporales no reciben |
| 7 | **Seguridad** | Sin variable o con una comisión fuera de rango, no se informa |

Regla de gobierno: **a terceros nunca sale nada sin una prueba previa a BI y su OK.**

---

## CI/CD y GitFlow

```mermaid
flowchart LR
    A["Commit en develop<br/>+ pruebas"] -->|push| B[["CI<br/>compila + pytest"]]
    B -->|verde| C["Fast-forward<br/>a main"]
    C -->|push| D[["CI + CD<br/>pruebas + paquete"]]
    D -->|tag vX.Y.Z| E["Release<br/>con CHANGELOG"]
    C --> F["Producción<br/>las corridas leen main<br/>en su siguiente disparo"]
```

```mermaid
gitGraph
    commit id: "base" tag: "v1.0.0"
    branch develop
    checkout develop
    commit id: "motor de cálculo"
    commit id: "nube + Power Automate"
    checkout main
    merge develop id: "CI verde"
    checkout develop
    commit id: "candados + cuota única"
    checkout main
    merge develop tag: "v1.1.0"
    branch nube-estado
    checkout nube-estado
    commit id: "datos de cada corrida"
```

| Rama / flujo | Rol |
|---|---|
| `main` | Producción: lo que leen las corridas. Solo recibe `develop` con CI en verde |
| `develop` | Integración: cada cambio con sus pruebas |
| `feature/*` · `hotfix/*` | Cambios grandes con pull request · correcciones urgentes desde `main` |
| tags `vX.Y.Z` | Versiones. **v1.1.0 cierra la Fase 1** |
| `nube-estado` | Solo datos. Nunca se mezcla con el código |
| **CI** (`ci.yml`) | En cada push: compila y corre las pruebas (regla de comisión, cálculo, cuota única, candados) |
| **CD** (`cd.yml`) | En `main` y tags: repite las pruebas, empaqueta y publica el Release |

No hay un paso de despliegue manual: lo que llega a `main` con CI en verde entra en producción en el siguiente disparo.

## Datos y versionado (DVC)

- **Producción:** la rama `nube-estado` guarda cada corrida. Cada cálculo queda como parquet inmutable, con la huella SHA-256 de la entrada y el commit del código: cualquier cifra enviada se puede reconstruir y auditar.
- **Local:** el pipeline está definido con DVC (`dvc.yaml`: extraer → calcular) para reproducir un cálculo en la laptop de BI.
- **Regla:** git guarda el código; los datos van en `nube-estado` o en el almacén de DVC. Ningún secreto en git: la nube usa GitHub Secrets.

---

## Operación

| Para confirmar el envío | |
|---|---|
| GitHub → Actions → **"Alerta - envio 11am"** | En verde, con `OK: N · Errores: 0` |
| Correo **"Resumen del envío"** | Le llega a BI |
| Outlook → Enviados | Un correo por destinatario |

| Síntoma | Qué hacer |
|---|---|
| No corrió a las 11 | Actions → *Run workflow*; revisar el reloj de Power Automate |
| `HTTP 401/404` en el resumen | El flujo se apagó o cambió su URL: encenderlo y actualizar el secreto |
| "Sin data nueva en el DW" | Nada: corre en el siguiente disparo |
| Sigue en el mes anterior | Falta pegar la cuota del mes en la maqueta |

## Próximos pasos

| Fase | Estado |
|---|---|
| **1 · Correo desde la nube** | ✅ En producción (v1.1.0) |
| **2 · WhatsApp** (WhatsApp Cloud API de Meta, mismo cálculo) | Código listo; falta activar la cuenta y el número |
| **Autonomía total** | Cargar la venta del operador y la cuota al DW para que la nube no dependa de la maqueta |

---

📄 Migración: [docs/MIGRACION.md](docs/MIGRACION.md) · Detalle técnico: [docs/ALERTA_CORREO_NUBE.md](docs/ALERTA_CORREO_NUBE.md) · Flujo de Power Automate: [docs/NUBE_FLOW.md](docs/NUBE_FLOW.md)

**Marco Marketing · Motorola Perú · BI — Gianmarco Mejía**
