"""Mockup visual del mensaje de WhatsApp (para demos). No envia nada.

    python mockup.py                                   # plantilla reporte_promotor_v2, ultima fecha calculada
    python mockup.py --fecha 2026-10-17                # fecha especifica
    python mockup.py --plantilla alerta_performance    # plantilla anterior
"""
import argparse
import html
import json
import os
from pathlib import Path

import pandas as pd

from alerta import whatsapp

RAIZ = Path(__file__).resolve().parent
DATA = Path(os.getenv("ALERTA_DATA", RAIZ / "data"))

# Texto de cada plantilla (igual que en Meta); {n} = {{n}}. Lo que va entre ** se muestra en negrita.
TEXTOS = {
    "alerta_performance": [
        "Hola {1}, tu avance al {2}:",
        "Cuota total: **{3}** ({4} de {5} equipos)",
        "Foco G47 + Premium: **{6}**",
        "Segmentos bajo 70%: {7}",
        "Tardanzas del mes: {8} (con 3 hay descuento de 10%)",
        "Share en tienda: {9}",
        "Comisión estimada a hoy: **{10}**",
    ],
    # FASE 1: texto EXACTO aprobado en Meta (20/10/2026, id 1122905336791153)
    "reporte_promotor": [
        "Hola {1}, tu reporte al {2}:",
        "**SCORECARD**",
        "Alcance del mes: **{3}** ({4} de {5} equipos)",
        "Foco G47 + Premium: **{6}** | Bajo 70%: {7}",
        "**CALCULADORA**",
        "Hoy: {8} vendidos vs cuota diaria {9} (**{10}**)",
        "Asistencia: {11} de {12} días | Tardanzas: {13}",
        "Proyección fin de mes: **{14}** de la cuota",
        "Comisión proyectada: **{15}** (estimada)",
    ],
    # FASE 2, LA QUE SE USA: texto EXACTO aprobado en Meta (22/10/2026, id 1608323880510102). Flujo semanal + tono humano.
    "reporte_promotor_v2": [
        "Hola, {1}, ¿cómo va tu día?",
        "Tenemos para ti tu reporte semanal al {2}:",
        "**PERFORMANCE INDIVIDUAL Y PROYECCIÓN COMISIÓN**",
        "Alcance acumulado al cierre de semana: **{3}** ({4} de {5} equipos)",
        "Foco G47 + Premium: **{6}** | Bajo 70%: {7}",
        "**CALCULADORA**",
        "Esta semana: {8} vendidos vs cuota semanal {9} (**{10}**)",
        "Asistencia de la semana: {11} de {12} días | Tardanzas acumuladas: {13}",
        "Proyección con el ritmo de las semanas: **{14}** de la cuota",
        "Comisión proyectada: **{15}** (estimada)",
        "Para nosotros es muy importante que logres tu comisión proyectada.",
        "¡Mucho éxito esta semana! Cuentas con nosotros. Equipo Marco",
    ],
    # FASE 3, DIARIA (26/10/2026): tarjeta minimalista del dia, una sola estructura para todos los casos.
    # Pedido de gerencia: nunca decir que llego a su cuota (se relajan) -> sin % de cumplimiento: unidades, Premium y comision.
    "reporte_diario": [
        "Hola, {1} 👋",
        "**Tu resumen del {2}**",
        "",
        "🛒 Equipos vendidos: **{3}**",
        "⭐ De ellos, Premium: **{4}**",
        "💰 Comisión proyectada: **{5}**",
        "",
        "Cada equipo suma a tu comisión. ¡Vamos por más!",
        "",
        "Equipo Marco",
    ],
    # FASE 4 (27/10/2026): avance acumulado del mes. Texto EXACTO de la maqueta del usuario (no cambiar)
    "avance_acumulado": [
        "Hola, {1} 👋",
        "Tu avance acumulado al {2}",
        "",
        "🎯 Cuota: {3} | Vendidos: {4}",
        "⭐Cuota Premium: {5} | Vendidos premium: {6}",
        "💰 Comisión acumulada : S/ {7}",
        "📅 Para lograr tu meta debes vender:  {8} equipos por día | Premium: {9} equipos por día",
        "",
        "💪 ¡Vamos por más! Cada venta suma a tu resultado.",
        "Equipo Marco",
    ],
    # Variantes UTILITY (29/10): mismo texto, solo cambia el cierre (Meta paso la original a MARKETING)
    "avance_acumulado_v2": [
        "Hola, {1} 👋",
        "Tu avance acumulado al {2}",
        "",
        "🎯 Cuota: {3} | Vendidos: {4}",
        "⭐Cuota Premium: {5} | Vendidos premium: {6}",
        "💰 Comisión acumulada : S/ {7}",
        "📅 Para lograr tu meta debes vender:  {8} equipos por día | Premium: {9} equipos por día",
        "",
        "💪 ¡Tú puedes! Cada venta suma a tu resultado.",
        "Equipo Marco",
    ],
    "avance_acumulado_v3": [
        "Hola, {1} 👋",
        "Tu avance acumulado al {2}",
        "",
        "🎯 Cuota: {3} | Vendidos: {4}",
        "⭐Cuota Premium: {5} | Vendidos premium: {6}",
        "💰 Comisión acumulada : S/ {7}",
        "📅 Para lograr tu meta debes vender:  {8} equipos por día | Premium: {9} equipos por día",
        "",
        "💪 ¡Tú puedes!",
        "Equipo Marco",
    ],
}


# Panel "que se necesita" debajo del celular: (dato del mensaje, de donde sale, estado, detalle). ok | falta | decidir
FUENTES = {
    "reporte_diario": [
        ("Nombre", "Excel de Alcances · Detalle Ventas (col. D)", "ok", "Ya lo tienes"),
        ("Fecha del resumen", "Último día con venta cargada (VsComp)", "ok", "Sale sola del Excel que actualizas"),
        ("Equipos vendidos ese día", "Consumo × marcación del día por PDV", "ok", "Necesita el Excel actualizado cada mañana (tú)"),
        ("De ellos, Premium", "Consumo de G67–G MAX, Edge 70 Fusion y Edge 70+", "decidir", "Confirmar qué grupos son Premium"),
        ("Comisión proyectada", "Resumen Pago (col. K)", "decidir", "En el mockup: S/ 150.00 de ejemplo. El monto real de cada uno depende del cálculo"),
        ("Teléfono", "telefonos.xlsx", "falta", "109 listos; faltan ~49 (talent manager)"),
        ("Envío", "Cuenta de WhatsApp de ConcaTech", "falta", "Número, tarjeta y token; luego activar_cuenta.py"),
    ],
}
ESTADO = {"ok": "Lo tienes", "falta": "Falta", "decidir": "Por decidir"}


def panel_html(plantilla, df):
    if plantilla not in FUENTES:
        return ""
    filas = "".join(f"<tr><td><b>{html.escape(d)}</b></td><td>{html.escape(fu)}</td>"
                    f"<td><span class='est {e}'>{ESTADO[e]}</span></td><td>{html.escape(det)}</td></tr>"
                    for d, fu, e, det in FUENTES[plantilla])
    return (f"<section class='panel'><h2>Lo que necesita cada dato</h2><div class='tabla'><table>"
            f"<tr><th>Dato</th><th>De dónde sale</th><th>Estado</th><th>Detalle</th></tr>{filas}</table></div></section>")


def mensaje_html(params, plantilla):
    lineas, total = [], len(params)
    for linea in TEXTOS[plantilla]:
        partes = linea.split("**")
        out = ""
        for i, parte in enumerate(partes):
            for n in range(total, 0, -1):
                parte = parte.replace("{%d}" % n, "\x00%d\x00" % n)
            texto = html.escape(parte)
            for n in range(1, total + 1):
                texto = texto.replace("\x00%d\x00" % n, html.escape(params[n - 1]))
            out += f"<b>{texto}</b>" if i % 2 else texto
        lineas.append(out)
    return "<br>".join(lineas)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--fecha", help="AAAA-MM-DD (por defecto la ultima calculada)")
    ap.add_argument("--plantilla", default="reporte_promotor_v2", choices=list(TEXTOS))
    ap.add_argument("--abrir", action="store_true", help="abre el mockup en el navegador al terminar")
    a = ap.parse_args()
    base = DATA / "gold" / "alerta"
    fechas = sorted(p.name.split("=")[1] for p in base.glob("fecha=*"))
    if not fechas:
        raise SystemExit(f"No hay calculos en {base}. Corre primero main.py --dry-run.")
    fecha = a.fecha or fechas[-1]
    df = pd.read_parquet(base / f"fecha={fecha}" / "data.parquet")

    promotores = []
    for _, f in df.iterrows():
        params = [x["text"] for x in whatsapp.payload(f, a.plantilla)["template"]["components"][0]["parameters"]]
        promotores.append({"id": str(f["id_promotor"]), "nombre": params[0], "comision": params[-1],
                           "msg": mensaje_html(params, a.plantilla)})

    sufijo = "" if a.plantilla == "reporte_promotor_v2" else f"_{a.plantilla}"
    salida = RAIZ / "mockup" / f"alerta_{fecha}{sufijo}.html"
    salida.parent.mkdir(exist_ok=True)
    salida.write_text(HTML.replace("__DATOS__", json.dumps(promotores, ensure_ascii=False))
                          .replace("__PLANTILLA__", a.plantilla).replace("__PANEL__", panel_html(a.plantilla, df))
                          .replace("__FECHA__", pd.Timestamp(fecha).strftime("%d/%m/%Y")), encoding="utf-8")
    print(f"Mockup: {salida} ({len(promotores)} promotores)")
    if a.abrir:
        os.startfile(salida)


HTML = """<!doctype html>
<html lang="es"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Marco · Mockup</title>
<style>
  :root { --navy:#1b2a4a; --grafito:#3c4048; --gris:#f2f3f5; --borde:#d9dce1; --verde:#0b7a5c;
          --chat:#efe7dc; --burbuja:#ffffff; --texto:#1f2328; --sub:#667085; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:"Segoe UI",system-ui,-apple-system,sans-serif; background:var(--gris); color:var(--texto); }
  header { padding:20px 24px 4px; max-width:1100px; margin:0 auto; }
  header h1 { margin:0; font-size:22px; color:var(--navy); }
  header p { margin:4px 0 0; color:var(--sub); font-size:14px; }
  main { display:flex; gap:32px; justify-content:center; align-items:flex-start; padding:20px 24px 32px; max-width:1100px; margin:0 auto; }
  .lista { width:320px; background:#fff; border:1px solid var(--borde); border-radius:12px; overflow:hidden; }
  .lista h2 { margin:0; padding:12px 16px; font-size:13px; text-transform:uppercase; letter-spacing:.04em; color:var(--sub); border-bottom:1px solid var(--borde); }
  .lista button { display:flex; justify-content:space-between; gap:12px; width:100%; padding:11px 16px; border:0; border-bottom:1px solid var(--gris);
                  background:#fff; font:inherit; font-size:15px; text-align:left; cursor:pointer; color:var(--texto); }
  .lista button:hover { background:#f7f8fa; }
  .lista button.activo { background:#e8edf6; box-shadow:inset 3px 0 0 var(--navy); }
  .lista .monto { font-variant-numeric:tabular-nums; color:var(--navy); font-weight:600; white-space:nowrap; }
  .telefono { width:380px; height:740px; background:#111; border-radius:44px; padding:12px; box-shadow:0 20px 50px rgba(20,30,50,.25); flex-shrink:0; }
  .pantalla { height:100%; border-radius:34px; overflow:hidden; display:flex; flex-direction:column; background:var(--chat); }
  .barra { background:var(--navy); color:#fff; padding:34px 16px 12px; display:flex; align-items:center; gap:12px; }
  .avatar { width:40px; height:40px; border-radius:50%; background:#fff; color:var(--navy); display:grid; place-items:center; font-weight:700; font-size:15px; }
  .barra b { display:block; font-size:16px; }
  .barra span { font-size:12px; opacity:.8; }
  .chat { flex:1; padding:16px 12px; overflow:auto;
          background-image:radial-gradient(rgba(0,0,0,.035) 1px, transparent 1px); background-size:14px 14px; }
  .dia { text-align:center; margin:4px 0 14px; }
  .dia span { background:#fff; color:var(--sub); font-size:12px; padding:4px 10px; border-radius:8px; box-shadow:0 1px 1px rgba(0,0,0,.06); }
  .burbuja { background:var(--burbuja); border-radius:0 12px 12px 12px; padding:10px 12px 6px; max-width:92%; font-size:15px; line-height:1.5;
             box-shadow:0 1px 1px rgba(0,0,0,.08); position:relative; }
  .burbuja b { color:var(--navy); }
  .hora { text-align:right; font-size:11px; color:var(--sub); margin-top:4px; }
  .input { background:#f6f6f6; padding:10px 12px 22px; }
  .input div { background:#fff; border-radius:20px; padding:9px 14px; color:#9aa0a6; font-size:14px; }
  .panel { max-width:1100px; margin:0 auto; padding:0 24px 24px; }
  .panel h2 { font-size:17px; color:var(--navy); margin:18px 0 10px; }
  .tabla { overflow-x:auto; background:#fff; border:1px solid var(--borde); border-radius:12px; }
  .panel table { border-collapse:collapse; width:100%; font-size:14px; }
  .panel th, .panel td { text-align:left; padding:9px 12px; border-bottom:1px solid var(--gris); vertical-align:top; }
  .panel th { font-size:12px; text-transform:uppercase; letter-spacing:.04em; color:var(--sub); }
  .panel td.n { text-align:right; font-weight:600; font-variant-numeric:tabular-nums; }
  .est { font-size:12px; font-weight:600; padding:2px 9px; border-radius:999px; white-space:nowrap; }
  .est.ok { color:#0b6e5a; background:#e2f2ed; } .est.falta { color:#b42318; background:#fde8e6; }
  .est.decidir { color:#9a5b00; background:#fbf0dd; }
  .nota { text-align:center; color:var(--sub); font-size:12px; padding:0 24px 24px; }
  @media (max-width:760px) {
    main { flex-direction:column; align-items:center; gap:20px; padding:16px; }
    .lista { width:100%; max-width:420px; }
    .lista #opciones { display:flex; overflow-x:auto; }
    .lista button { flex-direction:column; min-width:150px; border-bottom:0; border-right:1px solid var(--gris); }
    .telefono { width:100%; max-width:380px; height:680px; }
  }
</style></head>
<body>
<header>
  <h1>Reporte por WhatsApp · Motorola</h1>
  <p>Plantilla <code>__PLANTILLA__</code> · corte al __FECHA__ · elige un promotor para ver su mensaje</p>
</header>
<main>
  <section class="lista"><h2>Promotores</h2><div id="opciones"></div></section>
  <div class="telefono"><div class="pantalla">
    <div class="barra"><div class="avatar">M</div><div><b>Marco</b><span>Cuenta de empresa</span></div></div>
    <div class="chat">
      <div class="dia"><span>HOY</span></div>
      <div class="burbuja"><div id="msg"></div><div class="hora">1:00 p. m.</div></div>
    </div>
    <div class="input"><div>Mensaje</div></div>
  </div></div>
</main>
__PANEL__
<p class="nota">Datos de ejemplo · cálculo validado contra la escala (P001–P003)</p>
<script>
  const P = __DATOS__;
  const ops = document.getElementById("opciones"), msg = document.getElementById("msg");
  function ver(i) {
    msg.innerHTML = P[i].msg;
    [...ops.children].forEach((b, j) => b.classList.toggle("activo", i === j));
  }
  P.forEach((p, i) => {
    const b = document.createElement("button");
    b.innerHTML = `<span></span><span class="monto"></span>`;
    b.children[0].textContent = p.nombre; b.children[1].textContent = p.comision;
    b.onclick = () => ver(i); ops.appendChild(b);
  });
  if (P.length) ver(0);
</script>
</body></html>
"""

if __name__ == "__main__":
    main()
