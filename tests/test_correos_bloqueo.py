"""23/11/2026: un promotor con correo vacio y REBOTE reciente en correos.xlsx NO debe recibir (antes salia el correo del DW)."""
from datetime import datetime, timedelta

import pandas as pd

from alerta import correo


def test_rebote_reciente_bloquea_y_viejo_no(tmp_path, monkeypatch):
    hoy, viejo = datetime.now().strftime("%d/%m/%Y"), (datetime.now() - timedelta(days=20)).strftime("%d/%m/%Y")
    f = tmp_path / "correos.xlsx"
    pd.DataFrame([
        {"tipo": "promotor", "id_promotor": "1", "nombre": "A", "correo": "", "pausa_hasta": "", "nota": f"REBOTE {hoy} correo no existe (a@x.com) | pendiente alta"},
        {"tipo": "promotor", "id_promotor": "2", "nombre": "B", "correo": "", "pausa_hasta": "", "nota": f"REBOTE {viejo} correo no existe (b@x.com)"},
        {"tipo": "promotor", "id_promotor": "3", "nombre": "C", "correo": "c@x.com", "pausa_hasta": "", "nota": "CORREGIDO"},
    ]).to_excel(f, index=False)
    monkeypatch.setattr(correo, "CORREOS_CORREGIDOS", f)
    assert correo.correos_corregidos("promotor") == {"1": "", "3": "c@x.com"}  # "" = no enviar; el viejo vuelve a intentar con el DW
