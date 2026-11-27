import io
import os
import sys
from datetime import datetime
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
os.environ["APP_PASSWORD"] = "segredo-teste"

from generator import build_dashboard, build_parametrizacao, parse_parametrizacao, parse_workbooks  # noqa: E402
from generator.modelos import modelo_operacoes, modelo_parametrizacao  # noqa: E402
from generator.parser import motor_ligado_parado  # noqa: E402


def _ops(nome="m.xlsx"):
    return [(nome, io.BytesIO(modelo_operacoes()))]


def test_mlp_formula():
    # motor_on=100, off=20 -> (30-20)/100*100 = 10
    assert motor_ligado_parado(120, 50, 50, 30) == pytest.approx(10.0)
    assert motor_ligado_parado(120, None, 50, 30) is None
    assert 0 <= motor_ligado_parado(120, 50, 50, 500) <= 100


def test_parse_and_build_modes():
    p = parse_workbooks(_ops())
    assert p["order"]
    for cs, cb in [(True, True), (False, True), (True, False), (False, False)]:
        html, avisos = build_dashboard(p, "Faz Teste", 400, 7, cs, cb)
        assert "Faz Teste" in html and "{{" not in html


def test_merge_files():
    p = parse_workbooks(_ops("a.xlsx") + _ops("b.xlsx"))
    assert p["order"]


def test_xss_escaped():
    p = parse_workbooks(_ops())
    html, _ = build_dashboard(p, "<script>alert(1)</script>", 400, 7, True, True)
    assert "<script>alert(1)</script>" not in html


def test_parametrizacao():
    p = parse_parametrizacao([("p.xlsx", io.BytesIO(modelo_parametrizacao()))])
    assert p["rows"]
    html, _ = build_parametrizacao(p, "Teste")
    assert "__META__" not in html and "__R_JSON__" not in html
    assert "Teste" in html


def test_parametrizacao_sem_periodos():
    import openpyxl
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Equipamento", "Data", "Horas", "RPM"])
    ws.append(["A", datetime(2026, 1, 1), 1, 2000])
    b = io.BytesIO(); wb.save(b); b.seek(0)
    with pytest.raises(ValueError):
        build_parametrizacao(parse_parametrizacao([("x.xlsx", b)]), "")


def test_login_apptest():
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(str(ROOT / "app.py"), default_timeout=30).run()
    assert not at.exception
    at.text_input[0].set_value("errada"); at.button[0].click(); at.run()
    assert not at.session_state["auth"] if "auth" in at.session_state else True
    at.text_input[0].set_value("segredo-teste"); at.button[0].click(); at.run()
    assert at.session_state["auth"] is True and not at.exception
