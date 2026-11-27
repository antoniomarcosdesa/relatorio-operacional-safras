"""Planilhas-modelo (em memória) para o usuário preencher."""
from __future__ import annotations

import io
from datetime import datetime

import openpyxl
from openpyxl.styles import Font, PatternFill

_HDR = ["Equipamento", "Rendimento Real (ha/h)", "Eficiência Geral (%)", "Eficiência de Motor (%)",
        "Sem Apontamento (%)", "Velocidade Média Efetiva (km/h)", "RPM Médio em Efetivo", "Consumo Médio (l/ha)",
        "Média (h/dia/equip)", "Hora Parada", "Área Operacional (ha)", "Tempo (h)", "Tempo Efetivo (h)",
        "Motor Ligado Parado (%)"]
_BOLD = Font(bold=True)
_FILL = PatternFill("solid", fgColor="DCE6F1")


def _bytes(wb) -> bytes:
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def modelo_operacoes() -> bytes:
    """Uma aba por operação; um bloco por safra (ou um só); Total; improdutivas opcionais."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Plantio de Soja"
    ws["A1"], ws["B1"], ws["C1"] = "NOME DA FAZENDA", "Plantio de Soja", "25/26"
    ws["D1"], ws["E1"], ws["F1"], ws["G1"] = "início", datetime(2025, 10, 1), "fim", datetime(2025, 12, 15)
    for c, h in enumerate(_HDR, 1):
        cell = ws.cell(2, c, h)
        cell.font, cell.fill = _BOLD, _FILL
    ws.append(["Plantadeira 01", 8.5, 0.45, 0.55, 0.05, 7.0, 1900, 4.5, 9.0, 120, 1000, 300, 135, None])
    ws.append(["Plantadeira 02", 9.0, 0.47, 0.57, 0.04, 7.2, 1900, 4.4, 9.5, 110, 900, 280, 132, None])
    ws.append(["Total", 8.7, 0.46, 0.56, 0.045, 7.1, 1900, 4.45, 9.2, 230, 1900, 580, 267, None])
    ws.append([])
    ws.append(["Operação Improdutivas/auxiliar", "h"])
    ws.append(["MANOBRA", 40.5])
    ws.append(["DESLOCAMENTO", 30.2])
    ws.append(["AGUARDANDO ORDENS", 12.0])
    ws2 = wb.create_sheet("Leia-me")
    for linha in [
        "Uma aba por operação (Plantio de Soja, Colheita de Milho, Pulverização, KCl, Nitrogenado, ...).",
        "Linha 1: cliente | operação | safra (ex.: 25/26) | início | data | fim | data.",
        "Linha 2: cabeçalho começando por 'Equipamento'. Depois, os equipamentos e a linha 'Total'.",
        "Para várias safras na mesma aba, repita o bloco (título + cabeçalho + equipamentos + Total) para cada safra.",
        "Tempos improdutivos (opcional): abaixo do Total, 'Operação Improdutivas/auxiliar' e as categorias com horas.",
        "'Motor Ligado Parado (%)' é opcional: se vier vazio, é calculado por [(Hora Parada − (Tempo − Tempo Efetivo ÷ Ef. Motor)) ÷ (Tempo Efetivo ÷ Ef. Motor)] × 100.",
        "Escreva 'sem benchmark' no título para operações sem referência, ou 'usar plantio milho como benchmark' para emprestar uma referência.",
        "Abas iniciadas por 'calculos' são ignoradas.",
    ]:
        ws2.append([linha])
    ws2.column_dimensions["A"].width = 120
    return _bytes(wb)


def modelo_parametrizacao() -> bytes:
    wb = openpyxl.Workbook()
    p = wb.active
    p.title = "Parâmetros"
    p.append(["Meta RPM", 2100])
    p.append(["Antes", datetime(2026, 10, 1), datetime(2026, 11, 8)])
    p.append(["Depois", datetime(2026, 11, 9), datetime(2026, 11, 23)])
    p.append([])
    p.append(["Os períodos 'Antes' e 'Depois' são usados para separar as linhas da aba Dados pela data "
              "(ou use a coluna Período na própria aba Dados)."])
    p.column_dimensions["A"].width = 18
    d = wb.create_sheet("Dados")
    hdr = ["Equipamento", "Processo", "Estado", "Data", "Horas", "RPM médio", "Velocidade (km/h)",
           "Consumo (l/h)", "Litros", "Área (ha)"]
    for c, h in enumerate(hdr, 1):
        cell = d.cell(1, c, h)
        cell.font, cell.fill = _BOLD, _FILL
    d.append(["PV-01", "Aplicação", "Efetivo", datetime(2026, 10, 20), 5.2, 2230, 16.5, 25.0, 130, 280])
    d.append(["PV-01", "Aplicação", "Parado", datetime(2026, 10, 20), 2.1, 1500, 0, 8.0, 17, 0])
    d.append(["PV-01", "Aplicação", "Efetivo", datetime(2026, 11, 10), 6.0, 2150, 16.8, 24.5, 147, 330])
    d.append(["PV-02", "Aplicação", "Efetivo", datetime(2026, 11, 11), 4.4, 2140, 21.0, 27.0, 119, 250])
    return _bytes(wb)
