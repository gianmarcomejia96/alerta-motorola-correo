# Correo desde la nube con Power Automate (fase 2, sin administrador)

## Por qué este camino (31/10/2026)
MARCO exige aprobación del administrador para cualquier aplicación que envíe correo con Microsoft Graph: con las apps públicas de
Azure CLI y Office salió `AADSTS65002`, y con "Microsoft Graph Command Line Tools" salió la pantalla **"Aprobación necesaria"**.
Decisión: nada con Concatech, nada que pedir a TI, y la laptop no participa. Power Automate es una herramienta que ya viene con la
licencia de Office del usuario: el flujo corre con SU cuenta y envía desde <cuenta corporativa de BI>, el mismo remitente de hoy.

Cómo funciona: la nube (GitHub Actions) arma el correo igual que siempre (asunto, HTML, CC, adjunto) y se lo entrega al flujo con un
POST; el flujo lo envía con el conector de Office 365 Outlook. Un POST por correo = un rastro por correo en `resumen_envio`.

## Crear el flujo (una sola vez, 5 minutos) — hecho 31/10/2026 14:50
OJO: el desencadenador "When an HTTP request is received" es **Premium** (el Flow checker avisa "needs a Power Automate Premium
license" y el flujo no corre). El que sirve y es gratis es **"When a Teams webhook request is received"** (conector Microsoft Teams
Webhook): también da una URL donde la nube hace el POST. Pantalla en inglés:

1. Entrar a https://make.powerautomate.com con la cuenta de MARCO.
2. **Create → Instant cloud flow** → nombre `Marco - Alerta Motorola` → trigger **When a Teams webhook request is received** → Create.
3. En el trigger: **Who can trigger the flow: Anyone** (la URL lleva una firma secreta `sig=`; solo la tiene la nube).
4. **New step → Office 365 Outlook → Send an email (V2)** (conexión "Outlook Marco": iniciar sesión con la cuenta de MARCO).
   Este trigger no tiene esquema, así que cada campo va con expresión (clic en el campo → icono **fx** → pegar → Add):

   | Campo | Expresión |
   |---|---|
   | To | `triggerBody()?['para']` |
   | Subject | `triggerBody()?['asunto']` |
   | Body | `triggerBody()?['cuerpo']` (el cuerpo de V2 es HTML) |
   | CC (Advanced parameters) | `triggerBody()?['cc']` |
   | Attachments (icono "Switch to input entire array") | `triggerBody()?['adjuntos']` |

5. **Save** → Flow checker sin avisos de licencia → clic en el trigger → copiar **HTTP POST URL**.
6. En la laptop, `.env` (o `guardar_flow_url.py`, que la toma del portapapeles sin mostrarla):
   ```
   FLOW_URL=<la URL copiada, entera, con sig=>
   FLOW_REMITENTE=<cuenta corporativa de BI>
   ```
7. Probar y subir (con `!` delante y barras normales):
   ```
   ! C:/dev/alerta_wsp/venv/Scripts/python.exe C:/dev/alerta_wsp/prueba_flow.py      # un correo [PRUEBA] con adjunto al usuario
   ! C:/dev/alerta_wsp/venv/Scripts/python.exe C:/dev/alerta_wsp/nube_secretos.py    # sube FLOW_URL y FLOW_REMITENTE al repo
   ```
   Si el [PRUEBA] llegó con el adjunto: avisar para poner `ENVIO_OK=SI` y lanzar "Alerta - envio 11am" en modo prueba (solo al usuario).

Carga que recibe el flujo (la arma `alerta/correo_flow.py`):
```json
{"para": "a@x.com; b@x.com", "cc": "", "asunto": "Asunto", "cuerpo": "<p>hola</p>",
 "adjuntos": [{"Name": "Control_calidad.xlsx", "ContentBytes": "<base64>"}]}
```

## Qué cambia respecto a Outlook
- Remitente: el mismo (la cuenta del usuario). El correo queda en Enviados de su buzón.
- Rebotes: la nube **no** los lee (eso necesitaba Graph). Siguen saliendo en la laptop con `mantenimiento_correos.py` (Outlook),
  que actualiza `correos.xlsx` y `Pendientes_correo.xlsx`; luego `nube_subir.py` los sube.
- Límites: el conector de Outlook permite 300 envíos por minuto y Exchange 10,000 destinatarios por día; el envío diario son ~150.
- Si el flujo se apaga o la URL cambia: `correo.enviar` devuelve ERROR con `HTTP 401/404` y el resumen del envío lo muestra.
  Se repite el paso 5 y `nube_secretos.py`.

## Cambiar el remitente (que los correos salgan de la bandeja de otra persona de MARCO)
Preparado el 31/10/2026 a pedido del usuario (la operación debe recibir las alertas de alguien conocido). Sin contraseñas de nadie,
sin tocar la nube ni la URL del flujo. Quien envía es la cuenta que inició sesión en el paso "Send an email (V2)".

1. Hoy (usuario): make.powerautomate.com → flujo "Marco - Alerta Motorola" → **Share** → agregar a la persona como **co-owner**.
2. Ese día (la persona, en su computadora o en una llamada): abrir el flujo → paso **Send an email (V2)** → **Change connection** →
   **Add new connection** → iniciar sesión con SU cuenta de MARCO → **Save**. Los campos (To, Subject, Body, CC, Attachments) no se tocan.
3. Usuario, con `!` y barras normales: `C:/dev/alerta_wsp/venv/Scripts/python.exe C:/dev/alerta_wsp/cambiar_remitente.py --correo <cuenta corporativa de BI>`
   (deja `FLOW_REMITENTE` en `.env` y en GitHub; es solo el nombre que figura en el resumen del envío).
4. Prueba: `C:/dev/alerta_wsp/venv/Scripts/python.exe C:/dev/alerta_wsp/prueba_flow.py` → el [PRUEBA] debe llegar al usuario **desde la cuenta de esa persona**.

Efectos: los correos quedan en los Enviados de esa persona; respuestas y rebotes le llegan a ella. El mantenimiento automático de
rebotados (Outlook del usuario) deja de verlos: si se quiere conservar, ella crea una regla en su Outlook que reenvíe al usuario los
correos de "postmaster" / asunto "Undeliverable". Volver atrás = repetir el paso 2 con la cuenta del usuario y el paso 3 con su correo.

## Si algún día TI aprueba Graph
`token_graph.py` y `alerta/correo_graph.py` siguen en el repo: con la aprobación de un clic sobre "Microsoft Graph Command Line Tools"
(solo "enviar correo como el usuario"), se cambia `CORREO_MOTOR` a `graph` en la variable del repo y la nube vuelve a leer rebotes sola.
Texto simple para pedirlo, si se decide: *"Necesito que aprueben la app 'Microsoft Graph Command Line Tools' (es de Microsoft, no se
instala nada) con permiso para enviar correo desde mi propia cuenta. Es para que el reporte de avance de Motorola que hoy envío a
mano salga solo todos los días a la misma hora, aunque mi laptop esté apagada. No toca el correo de nadie más."*
