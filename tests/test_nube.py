"""Fase 3 nube: rutas por entorno, motor de correo Graph (sin red) y orquestador."""
import importlib
import subprocess
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent


def test_rutas_por_entorno(monkeypatch, tmp_path):
    monkeypatch.setenv("ALERTA_DATA", str(tmp_path / "d"))
    monkeypatch.setenv("ALERTA_SALIDA", str(tmp_path / "s"))
    monkeypatch.setenv("ALERTA_FUENTES", str(tmp_path / "f"))
    monkeypatch.setenv("ALERTA_MAQUETA", "")  # vacia (no borrada): el .env de la laptop la define y load_dotenv no pisa una variable existente
    monkeypatch.setenv("ALERTA_CORREOS", "")
    from alerta import rutas
    importlib.reload(rutas)
    assert rutas.DATA == tmp_path / "d" and rutas.SALIDA == tmp_path / "s"
    assert rutas.MAQUETA == tmp_path / "f" / "Maqueta_alertas_motorola_v2.xlsx"
    assert rutas.CORREOS == tmp_path / "f" / "correos.xlsx"
    assert rutas.LOGS == tmp_path / "d" / "logs"
    assert "MAQUETA" in rutas.resumen()


def test_rutas_nube_dentro_del_repo(monkeypatch):
    for v in ("ALERTA_DATA", "ALERTA_SALIDA", "ALERTA_FUENTES", "ALERTA_MAQUETA", "ALERTA_CORREOS", "ALERTA_BAJA"):
        monkeypatch.delenv(v, raising=False)
    monkeypatch.setenv("NUBE", "SI")
    from alerta import rutas
    importlib.reload(rutas)
    assert rutas.EN_NUBE and rutas.DATA == RAIZ / "estado" / "data" and rutas.FUENTES == RAIZ / "estado" / "fuentes"


def test_graph_mensaje(tmp_path):
    from alerta import correo_graph
    adj = tmp_path / "Control_calidad.xlsx"
    adj.write_bytes(b"hola")
    m = correo_graph.mensaje("a@x.com; b@x.com", "Asunto", "<p>hola</p>", cc="c@x.com, d@x.com", adjunto=adj)
    assert [r["emailAddress"]["address"] for r in m["toRecipients"]] == ["a@x.com", "b@x.com"]
    assert [r["emailAddress"]["address"] for r in m["ccRecipients"]] == ["c@x.com", "d@x.com"]
    assert m["body"] == {"contentType": "HTML", "content": "<p>hola</p>"}
    assert m["attachments"][0]["name"] == "Control_calidad.xlsx" and m["attachments"][0]["contentBytes"] == "aG9sYQ=="
    assert "ccRecipients" not in correo_graph.mensaje("a@x.com", "s", "c")


def test_correo_elige_motor_graph(monkeypatch):
    from alerta import correo, correo_graph
    llamadas = []
    monkeypatch.setattr(correo_graph, "enviar", lambda *a, **k: (llamadas.append((a, k)) or ("OK", "", "")))
    monkeypatch.setenv("CORREO_MOTOR", "graph")
    monkeypatch.setenv("GRAPH_REMITENTE", "alertas@concatechperu.com")
    assert correo.enviar("x@y.com", "asunto", "<p>c</p>", cc="z@y.com", adjunto=None) == ("OK", "", "")
    assert llamadas == [(("x@y.com", "asunto", "<p>c</p>", "z@y.com", None), {})]
    monkeypatch.delenv("GRAPH_REFRESH_TOKEN", raising=False)
    assert correo.remitente() == "Equipo Marco <alertas@concatechperu.com>"
    for v in ("GRAPH_TENANT_ID", "GRAPH_CLIENT_ID", "GRAPH_CLIENT_SECRET"):
        monkeypatch.delenv(v, raising=False)
    assert correo.verificar() and "Faltan variables" in correo.verificar()[0]


def test_rebotes_graph_sin_red(monkeypatch):
    from alerta import rebotes, correo_graph
    from datetime import datetime
    monkeypatch.setenv("CORREO_MOTOR", "graph")
    monkeypatch.setattr(correo_graph, "rebotes", lambda desde, maximo: [(datetime(2026, 10, 31, 11, 5), "Undeliverable: Tu avance", "No se encontró juan.perez@x.com.")])
    r = rebotes.leer()
    assert list(r.columns) == ["hora", "asunto", "correo", "motivo"]
    assert r.iloc[0]["correo"] == "juan.perez@x.com" and r.iloc[0]["motivo"] == "correo no existe" and r.iloc[0]["hora"] == "31/10 11:05"


def test_corrida_rutas(tmp_path):
    p = subprocess.run([sys.executable, "corrida.py", "rutas"], cwd=str(RAIZ), capture_output=True, text=True, encoding="utf-8",
                       env={**__import__("os").environ, "ALERTA_DATA": str(tmp_path), "NUBE": "SI"})
    assert p.returncode == 0 and "nube=True" in p.stdout and "MAQUETA" in p.stdout


def test_graph_delegado(monkeypatch):
    from alerta import correo_graph
    monkeypatch.setenv("GRAPH_REFRESH_TOKEN", "x")
    monkeypatch.setenv("GRAPH_REMITENTE", "yo@heymarco.com")
    assert correo_graph.delegado() and correo_graph.faltan() == [] and correo_graph._buzon() == "me"
    assert "yo@heymarco.com" in correo_graph.remitente()
    monkeypatch.delenv("GRAPH_REFRESH_TOKEN")
    assert correo_graph._buzon() == "users/yo@heymarco.com"


def test_correo_flow_sin_red(monkeypatch, tmp_path):
    from alerta import correo, correo_flow
    monkeypatch.setenv("CORREO_MOTOR", "flow")
    monkeypatch.setenv("FLOW_URL", "https://prod-00.westus.logic.azure.com/workflows/x/triggers/manual/paths/invoke?sig=abc")
    monkeypatch.setenv("FLOW_REMITENTE", "yo@heymarco.com")
    assert correo.verificar() == [] and "yo@heymarco.com" in correo.remitente()
    adj = tmp_path / "Control_calidad.xlsx"
    adj.write_bytes(b"hola")
    c = correo_flow.carga("a@x.com, b@x.com", "Asunto", "<p>hola</p>", cc="c@x.com", adjunto=adj)
    assert c["para"] == "a@x.com; b@x.com" and c["cc"] == "c@x.com" and c["adjuntos"] == [{"Name": "Control_calidad.xlsx", "ContentBytes": {"$content-type": "application/octet-stream", "$content": "aG9sYQ=="}}]
    llamadas = []

    class R:
        status_code = 202
        headers = {"x-ms-workflow-run-id": "run1"}
        text = ""

        def json(self):
            raise ValueError

    monkeypatch.setattr(correo_flow.requests, "post", lambda url, json, timeout: (llamadas.append((url, json)) or R()))
    assert correo.enviar("a@x.com", "s", "<p>c</p>") == ("OK", "run1", "")
    assert llamadas[0][0].endswith("sig=abc") and llamadas[0][1]["asunto"] == "s"
    R.status_code = 401
    R.text = "firma invalida"
    monkeypatch.setattr(correo_flow.time, "sleep", lambda s: None)
    assert correo.enviar("a@x.com", "s", "c")[0] == "ERROR" and len(llamadas) == 2  # 401: sin reintentos
    monkeypatch.delenv("FLOW_URL")
    assert "Faltan variables" in correo.verificar()[0]


def test_rebotes_flow_vacio(monkeypatch):
    from alerta import rebotes
    monkeypatch.setenv("CORREO_MOTOR", "flow")
    r = rebotes.leer()
    assert r.empty and list(r.columns) == ["hora", "asunto", "correo", "motivo"]


def test_sin_destinatario_no_envia(monkeypatch):
    from alerta import correo, correo_flow
    llamadas = []
    monkeypatch.setattr(correo_flow, "enviar", lambda *a, **k: llamadas.append(a) or ("OK", "", ""))
    monkeypatch.setenv("CORREO_MOTOR", "flow")
    for vacio in ("", "  ", None, "nan"):
        est, _, det = correo.enviar(vacio, "s", "c", cc="evelyn@x.com")
        assert est == "ERROR" and "sin destinatario" in det
    assert llamadas == []


def test_secretos_vacios_usan_destinatarios_por_defecto(monkeypatch):
    import importlib
    monkeypatch.setenv("CORREO_RESUMEN_CS_PARA", "")
    monkeypatch.setenv("CORREO_RESUMEN_CS_CC", "")
    import resumen_coordinador_supervisor as r
    importlib.reload(r)
    assert r.PARA == "claudioct@heymarco.com" and "EBARZOLA@motorola.com" in r.CC
