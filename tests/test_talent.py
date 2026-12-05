"""23/11/2026: extracto de HC TOTAL ACTUAL (Talent): solo columnas minimas, nunca CLAVE ni SUELDO; correo solo corporativo."""
import pandas as pd

from alerta import bases_rrhh


def test_extracto_sin_sensibles(tmp_path):
    origen = tmp_path / "HC TOTAL ACTUAL.xlsx"
    with pd.ExcelWriter(origen) as w:
        pd.DataFrame([{"DNI": "47993229", "PROMOTOR": "RIPAS M", "ESTADO": "ACTIVO", "CARGO": "EEX", "SUPERVISOR": "VARGAS",
                       "COORDINADOR": "X", "FECHA DE INICIO": "2026-11-11 00:00:00", "FECHA DE CESE": "", "CORREO CORPORATIVO": "maribel.ripas@xper-heymarco.com",
                       "CLAVE": "secreta", "SUELDO": "1500"},
                      {"DNI": "123", "PROMOTOR": "MAL DNI", "CORREO CORPORATIVO": "a@gmail.com"}]).to_excel(w, sheet_name="Data", index=False)
    n, f = bases_rrhh.extraer_talent(origen, tmp_path / "bases" / "HC_TALENT.xlsx")
    d = pd.read_excel(f, dtype=str)
    assert n == 1 and "CLAVE" not in d.columns and "SUELDO" not in d.columns
    assert bases_rrhh.leer(tmp_path / "bases") == {"47993229": "maribel.ripas@xper-heymarco.com"}
    assert bases_rrhh.talent(f)["47993229"]["supervisor"] == "VARGAS"
    assert bases_rrhh.extraer_talent(origen, f)[0] == -1  # sin cambios: no se rehace
