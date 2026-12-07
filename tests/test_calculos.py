import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import app  # noqa: E402


def test_format_decimal_no_recorta_enteros():
    assert app.format_decimal(40, 0) == "40"
    assert app.format_decimal(100, 0) == "100"
    assert app.format_decimal(5.357142, 2) == "5,36"
    assert app.format_decimal(0.30, 2) == "0,3"


def test_resistencia_red_de_tierras():
    # Conductor enterrado R = 2·ρ/L y pica vertical de 2 m R = ρ/L (ITC-BT-18, tabla 5), ρ = 150 Ω·m
    calc = app.earth_calculation({"metros_cable_cu": "40", "numero_picas": "4", "id_cgbt": "0,3"})
    assert round(calc["cable_resistance"], 3) == 7.5
    assert round(calc["rod_resistance"], 3) == 75.0
    assert round(calc["total_resistance"], 2) == 5.36
    assert round(calc["contact_voltage"], 2) == 1.61


def test_sin_datos_no_calcula():
    assert app.earth_calculation({}) is None


def test_genera_memoria_de_ejemplo():
    answers = {
        "titulo_proyecto": "PRUEBA", "tipo_instalacion": "EBAR", "tipo_suministro": "BT",
        "metros_cable_cu": "40", "numero_picas": "4", "id_cgbt": "0,3",
        "objeto_proyecto": "Prueba", "antecedentes": "Prueba",
    }
    out = app.generate_docx(answers)
    try:
        assert out.exists()
    finally:
        out.unlink()
