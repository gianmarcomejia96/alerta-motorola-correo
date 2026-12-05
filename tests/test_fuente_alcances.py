"""pytest -q : lectura del Excel de Alcances (estructura sintetica igual a la real), telefonos y envio reanudable."""
import sys
from datetime import datetime

import pandas as pd
import pytest
from openpyxl import Workbook
from openpyxl.utils import column_index_from_string

from alerta import fuente_alcances as fa

G = fa.GRUPOS
DIAS = 30


def _col(ws, letra, fila, valor):
    ws.cell(row=fila, column=column_index_from_string(letra), value=valor)


def _fila_desde(ws, letra, fila, valores):
    c0 = column_index_from_string(letra)
    for i, v in enumerate(valores):
        ws.cell(row=fila, column=c0 + i, value=v)


def excel(tmp_path, cr_vacio=False, encabezado_malo=False):
    """3 promotores: A (1 PDV), B (2 PDV, un dia marcado en ambos), C (variable 0)."""
    wb = Workbook()
    wb.remove(wb.active)
    res = wb.create_sheet("Resumen")
    _col(res, "B", 4, "INICIO"); _col(res, "C", 4, datetime(2026, 9, 1))
    _col(res, "B", 5, "FIN"); _col(res, "C", 5, datetime(2026, 9, 30))

    con = wb.create_sheet("Consumo")
    _col(con, "B", 4, "OPERADOR"); _col(con, "E", 4, "PDV MOTOTALK"); _col(con, "AO", 4, "GRUPO")
    for n, (op, pdv, g, dia, u) in enumerate([("CLARO", "PDV1", "G47", 30, 2), ("CLARO", "PDV1", "G06 - G17", 29, 1),
                                               ("RETAIL", "PDV2", "EDGE 70+", 30, 3), ("RETAIL", "PDV3", "G47", 30, 5)], 5):
        _col(con, "B", n, op); _col(con, "D", n, 100 + n); _col(con, "E", n, pdv); _col(con, "AO", n, g)
        _fila_desde(con, "H", n, [u if d == dia else 0 for d in range(1, 32)])

    vs = wb.create_sheet("VsComp")
    _col(vs, "J", 6, "MARCA")
    _col(vs, "H", 7, 105); _col(vs, "J", 7, "SAMSUNG")
    _fila_desde(vs, "K", 7, [1] * 30 + [7])  # trae un "dia 31" (como sep-26): se ignora

    det = wb.create_sheet("Detalle Ventas")
    enc = {"D": "Nombre del empleado", "CB": "CUOTA TOTAL", "CJ": "CUOTA TOTAL", "CK": "CUOTA FOCO", "CR": "VENTA", "CS": "VENTA FOCO"}
    for c, t in enc.items():
        _col(det, c, 5, t)
    _fila_desde(det, "CE", 5, G); _fila_desde(det, "CM", 5, G)
    if encabezado_malo:
        _col(det, "CR", 5, "VENTA TOTAL")
    filas = [  # nombre, tareo, bandeira, pdv, dias marcados, CB, CE:CI, CM:CQ, CS, CK
        ("ANA PEREZ", 30, "CLARO", "PDV1", range(1, 31), 60, [10, 10, 20, 10, 10], [5, 12, 10, 10, 8], 30, 30),
        ("BETO DIAZ", 30, "RETAIL", "PDV2", [29, 30], 30, [0, 1, 0, 0, 1], [0, 0, 0, 0, 3], 3, 2),
        ("BETO DIAZ", 30, "RETAIL", "PDV3", [30], 30, [0, 1, 0, 0, 0], [0, 5, 0, 0, 0], 5, 1),
        ("CARLA ROJAS", 20, "CLARO", "PDV1", range(1, 11), 60, [5, 5, 5, 5, 5], [5, 5, 5, 5, 5], 15, 15),
    ]
    for n, (nom, tareo, ban, pdv, marc, cb, ce, cm, cs, ck) in enumerate(filas, 6):
        _col(det, "D", n, nom); _col(det, "E", n, tareo); _col(det, "I", n, ban); _col(det, "J", n, pdv)
        _fila_desde(det, "K", n, [1 if d in marc else 0 for d in range(1, 32)])
        _col(det, "CB", n, cb); _fila_desde(det, "CE", n, ce); _col(det, "CJ", n, sum(ce)); _col(det, "CK", n, ck)
        _fila_desde(det, "CM", n, cm); _col(det, "CR", n, None if cr_vacio else sum(cm)); _col(det, "CS", n, cs)

    pla = wb.create_sheet("Planilla")
    _col(pla, "B", 4, "APELLIDOS Y NOMBRES")
    for n, (nom, dni) in enumerate([("ANA PEREZ", "01234567"), ("BETO DIAZ", "7654321"), ("CARLA ROJAS", "1111111")], 5):
        _col(pla, "B", n, nom); _col(pla, "C", n, dni)
    pago = wb.create_sheet("Resumen Pago")
    for c, t in {"D": "Nombre del empleado", "H": "Variable", "K": "Pago"}.items():
        _col(pago, c, 4, t)
    for n, (nom, var, pg) in enumerate([("ANA PEREZ", 1000, 912.5), ("BETO DIAZ", 500, 0), ("CARLA ROJAS", 0, 0)], 5):
        _col(pago, "D", n, nom); _col(pago, "H", n, var); _col(pago, "K", n, pg)
    tar = wb.create_sheet("Tareo")  # AJ:BN binario por dia (1 = programado)
    _col(tar, "AJ", 2, "BINARIO"); _col(tar, "B", 4, "NOMBRE Y APELLIDO REP"); _col(tar, "BP", 4, "TOTAL")
    for n, (nom, prog) in enumerate([("ANA PEREZ", range(1, 31)), ("BETO DIAZ", [d for d in range(1, 31) if d != 28]),
                                     ("CARLA ROJAS", range(1, 21))], 5):
        _col(tar, "B", n, nom); _fila_desde(tar, "AJ", n, [1 if d in prog else 0 for d in range(1, 32)])
    ruta = tmp_path / "alcances.xlsx"
    wb.save(ruta)
    return ruta


def test_variables_y_suma_multi_pdv(tmp_path):
    fc, r = fa.leer(excel(tmp_path))
    r = r.set_index("nombre")
    assert fc == pd.Timestamp("2026-09-30")  # VsComp trae dia 31: no pasa de los dias del mes
    a, b = r.loc["Ana Perez"], r.loc["Beto Diaz"]
    assert (a["venta_total"], a["cuota_total"]) == (45, 60) and a["avance_total"] == pytest.approx(0.75)
    assert a["avance_foco"] == 1.0 and a["comision_proyectada"] == 912.5 and a["variable_soles"] == 1000
    assert a["segmentos_bajo_70"] == "G06 a G17, G67 a G MAX"  # 5/10 y 10/20 < 69.5%; 8/10 no
    assert a["venta_dia"] == 2 and a["cuota_diaria_total"] == pytest.approx(60 / DIAS)  # dia 30: 2 G47 en PDV1
    assert (b["venta_total"], b["cuota_total"], b["pdv"]) == (8, 3, 2)  # suma sus 2 PDV
    assert b["venta_dia"] == 3 + 5  # PDV2 y PDV3 marcados el dia 30
    assert b["dias_asistidos"] == 2  # dias distintos (29 y 30), no 3 (el 30 esta en los 2 PDV)
    assert r.loc["Carla Rojas", "dias_programados"] == 20 and pd.isna(a["tardanzas_mes"])


def test_variables_semanales_v2(tmp_path):
    # corte mie 30/09: semana lun 28 a mie 30. Venta y cuota solo de los dias marcados en cada PDV
    r = fa.leer(excel(tmp_path))[1].set_index("nombre")
    a, b, c = r.loc["Ana Perez"], r.loc["Beto Diaz"], r.loc["Carla Rojas"]
    assert a["inicio_semana"] == pd.Timestamp("2026-09-28")
    assert (a["venta_semana"], a["cuota_semana_total"], a["alcance_semana"]) == (3, pytest.approx(6), pytest.approx(0.5))
    assert (a["dias_asistidos_semana"], a["dias_programados_semana"]) == (3, 3)
    assert (b["venta_semana"], b["cuota_semana_total"]) == (8, pytest.approx(30 / DIAS * 2 + 30 / DIAS))
    assert (b["dias_asistidos_semana"], b["dias_programados_semana"]) == (2, 2)  # el 28 no estaba programado
    assert (c["venta_semana"], c["cuota_semana_total"], c["alcance_semana"], c["dias_programados_semana"]) == (0, 0, 0, 0)


def test_payload_v2_usa_las_semanales(tmp_path):
    from alerta import whatsapp
    r = fa.leer(excel(tmp_path))[1]
    f = r[r["nombre"] == "Ana Perez"].iloc[0].copy()
    f["telefono"] = "51999999999"
    p = [x["text"] for x in whatsapp.payload(f, "reporte_promotor_v2")["template"]["components"][0]["parameters"]]
    assert len(p) == 15 and p[7:12] == ["3", "6.0", "50%", "3", "3"]


def test_excel_con_otra_estructura_se_detiene(tmp_path):
    with pytest.raises(ValueError, match="CR5"):
        fa.leer(excel(tmp_path, encabezado_malo=True))


def test_formulas_sin_valor_guardado_se_detiene(tmp_path):
    with pytest.raises(ValueError, match="sin valor guardado"):
        fa.leer(excel(tmp_path, cr_vacio=True))


@pytest.mark.parametrize("entrada,esperado", [
    ("987654321", "51987654321"), ("+51 987-654-321", "51987654321"), ("987654321.0", "51987654321"),
    ("'987 654 321", "51987654321"), ("51987654321", "51987654321"), (987654321, "51987654321"),
])
def test_telefonos_validos(entrada, esperado):
    assert fa._telefono(entrada) == (esperado, "")


@pytest.mark.parametrize("entrada", ["12345", "014567890", "987654321 / 912345678", "9876543210"])
def test_telefonos_invalidos_quedan_marcados(entrada):
    tel, inv = fa._telefono(entrada)
    assert pd.isna(tel) and inv


def test_cruce_por_dni_o_nombre_repetidos_e_invalidos(tmp_path):
    t = tmp_path / "telefonos.xlsx"
    with pd.ExcelWriter(t) as w:
        pd.DataFrame({"x": ["instrucciones"]}).to_excel(w, sheet_name="instrucciones", index=False)
        pd.DataFrame({"dni": ["1234567", "", "1111111"], "nombre": ["ANA PEREZ", "beto  diaz", "CARLA ROJAS"],
                      "telefono_corporativo": ["987 654 321", "987654321", "12345"]}).to_excel(w, sheet_name="telefonos", index=False)
    _, r = fa.leer(excel(tmp_path), t)
    r = r.set_index("nombre")
    assert r.loc["Ana Perez", "telefono"] == "51987654321"  # DNI sin el cero inicial del Excel
    assert r.loc["Ana Perez", "telefono_repetido"] and r.loc["Beto Diaz", "telefono_repetido"]  # mismo celular
    assert pd.isna(r.loc["Carla Rojas", "telefono"]) and r.loc["Carla Rojas", "telefono_invalido"] == "12345"


def test_excel_de_telefonos_aun_vacio_no_se_cae(tmp_path):
    t = tmp_path / "telefonos.xlsx"
    with pd.ExcelWriter(t) as w:
        pd.DataFrame({"dni": ["1234567"], "nombre": ["ANA PEREZ"], "telefono_corporativo": [None]}).to_excel(
            w, sheet_name="telefonos", index=False)
    _, r = fa.leer(excel(tmp_path), t)
    assert r["telefono"].isna().all() and not r["telefono_repetido"].any()


def test_envio_cortado_se_reanuda_sin_repetir(tmp_path, monkeypatch):
    import main
    t = tmp_path / "telefonos.csv"
    pd.DataFrame({"nombre": ["ANA PEREZ", "BETO DIAZ"], "telefono": ["987654321", "912345678"]}).to_csv(t, index=False)
    xl = excel(tmp_path)
    monkeypatch.setattr(main, "GOLD", tmp_path / "gold")
    monkeypatch.setattr(main, "DATA", tmp_path)
    monkeypatch.setattr(main.whatsapp, "verificar", lambda plantilla: [])
    monkeypatch.setattr(main.time, "sleep", lambda s: None)
    monkeypatch.setenv("ALERTA_MODO", "produccion")
    monkeypatch.setenv("WA_MAX_ENVIOS", "10")
    enviados = []

    def enviar_que_se_corta(p):
        if len(enviados) == 1:
            raise KeyboardInterrupt  # se cae la corrida despues del primer mensaje
        enviados.append(p["to"])
        return "OK", f"wamid.{len(enviados)}", ""

    # BETO tiene variable 500 y cuota 3 -> entra; CARLA (variable 0) queda fuera por --solo-completos
    argv = ["main.py", "--alcances", str(xl), "--telefonos", str(t), "--solo-completos"]
    monkeypatch.setattr(sys, "argv", argv)
    monkeypatch.setattr(main.whatsapp, "enviar", enviar_que_se_corta)
    with pytest.raises(KeyboardInterrupt):
        main.main()
    assert enviados == ["51987654321"]
    monkeypatch.setattr(main.whatsapp, "enviar", lambda p: (enviados.append(p["to"]) or ("OK", "wamid.x", "")))
    main.main()  # reanuda: solo el que faltaba
    assert enviados == ["51987654321", "51912345678"]
    main.main()  # ya se envio a todos: no repite
    assert enviados == ["51987654321", "51912345678"]
    log = pd.read_csv(tmp_path / "gold" / "envios" / "fecha=2026-09-30" / "envios.csv", dtype=str)
    assert list(log["estado"]) == ["OK", "OK"]


def test_sin_chequeo_meta_no_envia(tmp_path, monkeypatch):
    import main
    t = tmp_path / "telefonos.csv"
    pd.DataFrame({"nombre": ["ANA PEREZ"], "telefono": ["987654321"]}).to_csv(t, index=False)
    monkeypatch.setattr(main, "GOLD", tmp_path / "gold")
    monkeypatch.setattr(main, "DATA", tmp_path)
    monkeypatch.setattr(main.whatsapp, "verificar", lambda plantilla: ["la plantilla no esta APROBADA"])
    monkeypatch.setattr(main.whatsapp, "enviar", lambda p: pytest.fail("no debia enviar"))
    monkeypatch.setenv("ALERTA_MODO", "produccion")
    monkeypatch.setattr(sys, "argv", ["main.py", "--alcances", str(excel(tmp_path)), "--telefonos", str(t), "--solo-completos"])
    with pytest.raises(SystemExit, match="Meta"):
        main.main()


def test_comision_se_puede_ocultar_para_todos(tmp_path, monkeypatch):
    from alerta import whatsapp
    _, r = fa.leer(excel(tmp_path))
    f = r.iloc[0].copy(); f["telefono"] = "51999999999"
    texto = lambda: [p["text"] for p in whatsapp.payload(f, "reporte_promotor")["template"]["components"][0]["parameters"]]
    assert texto()[14].startswith("S/ ")
    monkeypatch.setenv("ALERTA_COMISION_TEXTO", "Por confirmar")
    assert texto()[14] == "Por confirmar" and texto()[:14] == texto()[:14]


def test_cruce_nombres_desordenados_tildes_y_parecidos(tmp_path):
    t = tmp_path / "telefonos.xlsx"
    with pd.ExcelWriter(t) as w:  # sin DNI: solo nombre, escrito como lo mande RRHH
        pd.DataFrame({"nombre": ["PÉREZ, Ana", "Diaz Beto", "ROJAS CARLA"],
                      "telefono_corporativo": ["987654321", "987654322", "987654323"]}).to_excel(w, sheet_name="telefonos", index=False)
    _, r = fa.leer(excel(tmp_path), t)
    r = r.set_index("nombre")
    assert r.loc["Ana Perez", "telefono"] == "51987654321" and r.loc["Ana Perez", "cruce"] == "nombre"
    assert r.loc["Beto Diaz", "telefono"] == "51987654322"


def test_fuzzy_no_cruza_si_es_dudoso():
    assert fa._similitud("PEREZ GOMEZ ANA", "Ana Perez Gomez") == 1.0
    assert fa._similitud("Ana Perez", "ANA MARIA PEREZ GOMEZ") == 0.95
    assert fa._similitud("Ana Perez Gomez", "Ana Perez Gomes") >= fa.SIMILITUD_MIN  # error de tipeo
    assert fa._similitud("Ana Perez Gomez", "Juan Perez Gomez") < fa.SIMILITUD_MIN  # otra persona
    assert fa._similitud("Ana", "Ana Perez") < fa.SIMILITUD_MIN  # una sola palabra no basta


def test_proyeccion_tambien_se_puede_ocultar(tmp_path, monkeypatch):
    from alerta import whatsapp
    _, r = fa.leer(excel(tmp_path))
    f = r.iloc[0].copy(); f["telefono"] = "51999999999"
    monkeypatch.setenv("ALERTA_PROYECCION_TEXTO", "Por confirmar")
    p = [x["text"] for x in whatsapp.payload(f, "reporte_promotor")["template"]["components"][0]["parameters"]]
    assert p[13] == "Por confirmar" and p[2].endswith("%") and p[14].startswith("S/ ")
