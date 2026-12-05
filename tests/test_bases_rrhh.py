import pandas as pd

from alerta import bases_rrhh


def test_cruce_por_dni_solo_corporativo(tmp_path):
    hoja = pd.DataFrame([["titulo", "", "", ""],
                         ["DNI", "APELLIDOS Y NOMBRES", "EMAIL PERSONAL", "EMAIL CORPORATIVO"],
                         ["6770555", "DAVALOS", "x@gmail.com", "omar.davalos@xper-heymarco.com"],
                         ["47993229", "RIPAS", "r@gmail.com", ""],
                         ["11111111", "PASTOR", "p@aol.com", ""]])
    hoja.to_excel(tmp_path / "base.xlsx", header=False, index=False)
    b = bases_rrhh.leer(tmp_path)
    assert b == {"06770555": "omar.davalos@xper-heymarco.com"}  # DNI con cero adelante; personales no cuentan


def test_sin_carpeta(tmp_path):
    assert bases_rrhh.leer(tmp_path / "no_existe") == {}
