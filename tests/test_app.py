import io
import os
import re
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
os.environ["APP_PASSWORD"] = "segredo-teste"

from generator import build_dashboard, parse_workbook  # noqa: E402

HDR = ["Equipamento", "Rendimento Real (ha/h)", "Eficiência Geral (%)", "Eficiência de Motor (%)",
       "Sem Apontamento (%)", "Velocidade Média Efetiva (km/h)", "RPM Médio em Efetivo",
       "Consumo Médio (l/ha)", "Média (ha/dia/equip)", "Hora Parada", "Área Operacional (ha)",
       "Tempo (h)", "Tempo Efetivo (h)", "Motor Ligado Parado (%)"]


def _bloco(ws, r, titulo, safra, periodo, linhas):
    ws.cell(r, 1, titulo); ws.cell(r, 2, safra); ws.cell(r, 3, periodo)
    for i, h in enumerate(HDR, 1):
        ws.cell(r + 1, i, h)
    rr = r + 2
    for nome, rend, area in linhas:
        vals = [nome, rend, 0.45, 0.55, 0.05, 7.0, 1900, 4.5, 50, 100, area, 300, 150]
        for i, v in enumerate(vals, 1):
            ws.cell(rr, i, v)
        rr += 1
    tot = ["Total", sum(l[1] for l in linhas) / len(linhas), 0.45, 0.55, 0.05, 7.0, 1900, 4.5, 50, 100,
           sum(l[2] for l in linhas), 600, 300, 40.0]
    for i, v in enumerate(tot, 1):
        ws.cell(rr, i, v)
    return rr + 3


def make_xlsx(unknown=False, single=False, evil=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PLANTIO DE SOJA"
    nome = "<script>alert(1)</script>" if evil else "1 - TRATOR A"
    r = _bloco(ws, 1, "PLANTIO DE SOJA", "SAFRA 2025-2026", "PERIODO: 21/10/2025 A 17/12/2025",
               [(nome, 8.0, 1000), ("2 - TRATOR B", 9.0, 900)])
    if not single:
        _bloco(ws, r, "PLANTIO DE SOJA", "SAFRA 2024-2025", "PERIODO: 15/10/2024 A 20/12/2024",
               [("1 - TRATOR A", 7.0, 800), ("2 - TRATOR B", 6.5, 700)])
    ws2 = wb.create_sheet("calculos plantio soja")
    ws2["A1"] = "ignorar"
    if unknown:
        ws3 = wb.create_sheet("SEMEADURA DE TRIGO")
        _bloco(ws3, 1, "TRIGO", "SAFRA 2025-2026", "PERIODO: 01/05/2025 A 30/06/2025", [("9 - T", 5.0, 300)])
    b = io.BytesIO(); wb.save(b); b.seek(0)
    return b


def test_parser_basico():
    p = parse_workbook(make_xlsx())
    assert p["order"] == ["plantio_soja"]
    s = p["ops"]["plantio_soja"]["safras"]
    assert set(s) == {"25/26", "24/25"}
    assert s["25/26"]["resumo"]["ef_motor"] == pytest.approx(55.0)   # fração -> %
    assert s["25/26"]["resumo"]["dias"] == 57
    assert s["25/26"]["equip"][0]["rpm"] == 1900


def test_benchmark_fixo_e_alerta():
    html, _ = build_dashboard(parse_workbook(make_xlsx()), "Fazenda Teste")
    assert '"rendimento": 6.0' in html and '"rendimento": 10.0' in html  # plantio soja NE
    assert "Cenário favorável" in html
    assert not re.search(r"\{\{[A-Z_]+\}\}", html)


def test_operacao_desconhecida_sem_benchmark():
    html, _ = build_dashboard(parse_workbook(make_xlsx(unknown=True)), "F")
    assert '"hasBench": false' in html and "semeadura_de_trigo" in html


def test_uma_safra_gera_aviso():
    _, w = build_dashboard(parse_workbook(make_xlsx(single=True)), "F")
    assert any("uma safra" in x for x in w)


def test_xss_nome_equipamento_escapado():
    html, _ = build_dashboard(parse_workbook(make_xlsx(evil=True)), "<b>x</b>")
    assert "<script>alert(1)" not in html
    assert "&lt;script&gt;" in html


def test_js_valido():
    html, _ = build_dashboard(parse_workbook(make_xlsx(unknown=True)), "F")
    js = re.search(r"<script>(.*)</script>", html, re.S).group(1)
    (ROOT / "tests" / "_tmp.js").write_text(js, encoding="utf-8")
    try:
        r = subprocess.run(["node", "--check", str(ROOT / "tests" / "_tmp.js")], capture_output=True, text=True)
    except FileNotFoundError:
        pytest.skip("node ausente")
    finally:
        (ROOT / "tests" / "_tmp.js").unlink(missing_ok=True)
    assert r.returncode == 0, r.stderr


def test_arquivo_invalido():
    with pytest.raises(ValueError):
        parse_workbook(io.BytesIO(b"nao e excel"))


from streamlit.testing.v1 import AppTest  # noqa: E402


def _app():
    at = AppTest.from_file(str(ROOT / "app.py"), default_timeout=30)
    at.run()
    return at


def test_login_streamlit():
    at = _app()
    assert at.title[0].value == "Dashboards de Safra"
    assert not at.file_uploader if hasattr(at, "file_uploader") else True
    at.text_input[0].set_value("errada")
    at.button[0].click().run()
    assert any("incorreta" in e.value for e in at.error)
    at.text_input[0].set_value("segredo-teste")
    at.button[0].click().run()
    assert at.session_state["auth"] is True
