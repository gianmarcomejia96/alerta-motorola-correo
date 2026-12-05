import pandas as pd

from alerta import jerarquia


def _empleados():
    return pd.DataFrame([
        (1, "PROMOTOR A", "GRUPO DE PROMOTORES RETAIL", 10),
        (2, "PROMOTOR B", "GRUPO DE PROMOTORES RETAIL", 11),   # via motoexpert
        (3, "PROMOTOR C", "GRUPO DE PROMOTORES RETAIL", 20),   # directo al coordinador
        (4, "PROMOTOR D", "GRUPO DE PROMOTORES RETAIL", 4),    # ciclo: es su propio superior
        (10, "SUPER X", "GRUPO DE SUPERVISORES", 20),
        (11, "MOTOEXPERT M", "GRUPO MOTOEXPERT", 10),
        (20, "COORD Z", "GRUPO DE COORDINADORES", 30),
        (30, "ADMIN", "ADMIN", None),
    ], columns=["id", "name", "puesto", "parentId"]).astype({"id": "Int64", "parentId": "Int64"})


def test_resolver_sube_la_cadena_hasta_supervisor_y_coordinador():
    j = jerarquia.resolver(_empleados(), ids=[1, 2, 3, 4]).set_index("id_promotor")
    assert j.loc[1].tolist()[:4] == ["SUPER X", "GRUPO DE SUPERVISORES", "SUPER X", "COORD Z"]
    assert j.loc[2].tolist()[:4] == ["MOTOEXPERT M", "GRUPO MOTOEXPERT", "SUPER X", "COORD Z"]
    assert j.loc[3].tolist()[:4] == ["COORD Z", "GRUPO DE COORDINADORES", "", "COORD Z"]
    assert j.loc[4, "supervisor"] == "" and j.loc[4, "coordinador"] == ""  # el ciclo no cuelga


def test_agregar_y_archivo(tmp_path):
    j = jerarquia.resolver(_empleados(), ids=[1, 2])
    ruta = tmp_path / "jerarquia.csv"
    jerarquia.guardar(j, ruta)
    a = pd.DataFrame({"id_promotor": ["1", "2", "99"], "nombre": ["A", "B", "Z"]})
    a = jerarquia.agregar(a, jerarquia.cargar(ruta))
    assert a["supervisor"].tolist() == ["SUPER X", "SUPER X", ""]
    assert a["coordinador"].tolist() == ["COORD Z", "COORD Z", ""]
    sin = jerarquia.agregar(pd.DataFrame({"id_promotor": ["1"]}), None)
    assert sin["coordinador"].tolist() == [""]


def test_ultimo_superior_del_mes_manda():
    # el promotor 1 cuelga de SUPER X en el DW, pero su ultima encuesta del mes lo pone bajo COORD Z
    mt = pd.DataFrame({"Fecha de encuesta": ["10-02-2026", "10-20-2026"], "Id de empleado": [1, 1],
                       "Id del superior del empleado": [10, 20]})
    ult = jerarquia.ultimo_superior(mt)
    assert ult == {1: 20}
    j = jerarquia.resolver(_empleados(), ids=[1], superior_reciente=ult).set_index("id_promotor")
    assert j.loc[1].tolist()[:4] == ["COORD Z", "GRUPO DE COORDINADORES", "", "COORD Z"]


def test_ajustes_manuales_con_rastro(tmp_path):
    j = jerarquia.resolver(_empleados(), ids=[1, 2])
    jerarquia.guardar(j, tmp_path / "jerarquia.csv")
    (tmp_path / "jerarquia_ajustes.csv").write_text(
        "id_promotor,supervisor,coordinador,motivo,fecha,quien\n1,,COORD NUEVO,cambio validado con RRHH,2026-10-29,GM\n",
        encoding="utf-8-sig")
    out = jerarquia.cargar(tmp_path / "jerarquia.csv").set_index("id_promotor")
    assert out.loc[1, "coordinador"] == "COORD NUEVO" and out.loc[1, "supervisor"] == "SUPER X"
    assert out.loc[1, "origen_jerarquia"].startswith("AJUSTE 2026-10-29 GM: coordinador")
    assert out.loc[2, "coordinador"] == "COORD Z" and out.loc[2, "origen_jerarquia"] == ""


def test_mapa_de_la_hoja_manda_sobre_la_cadena():
    # promotor 2 cuelga del motoexpert M; la hoja de Peter dice que M es supervisor de COORD HOJA
    mapa = {"MOTOEXPERT M": "COORD HOJA", "SUPER X": "COORD Z", "COORD Z": "COORD Z"}
    j = jerarquia.resolver(_empleados(), ids=[1, 2, 3], mapa=mapa).set_index("id_promotor")
    assert j.loc[2, "supervisor"] == "MOTOEXPERT M" and j.loc[2, "coordinador"] == "COORD HOJA"
    assert j.loc[1, "supervisor"] == "SUPER X" and j.loc[1, "coordinador"] == "COORD Z"
    assert j.loc[3, "supervisor"] == "COORD Z" and j.loc[3, "coordinador"] == "COORD Z"  # directo al coordinador
