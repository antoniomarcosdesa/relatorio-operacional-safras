"""Monta o dashboard HTML (single-file) a partir dos dados lidos das planilhas.

Modos de comparação (independentes):
  compare_safras  True  -> usa todas as safras disponíveis por operação (evolução + ganhos observados)
                  False -> usa somente a safra mais recente de cada operação
  compare_bench   True  -> compara com o benchmark Nordeste (operações com família reconhecida)
                  False -> sem benchmark/oportunidades; apenas os dados operacionais
Operações com uma única safra funcionam em qualquer combinação.
"""
from __future__ import annotations

import html
import json
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

from .benchmarks import BENCHMARK_NE, CHM_PADRAO, DIESEL_PADRAO

TEMPLATE_PATH = Path(__file__).resolve().parent.parent / "templates" / "dashboard_template.html"

_MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
          "Setembro", "Outubro", "Novembro", "Dezembro"]

FORMULA_MLP = ("[(Hora Parada − (Tempo − Tempo Efetivo ÷ Ef. Motor)) ÷ (Tempo Efetivo ÷ Ef. Motor)] × 100")


def _r(v: float | None, nd: int) -> float | None:
    return None if v is None else round(float(v), nd)


def _esc(s: Any) -> str:
    return html.escape(str(s), quote=True)


def _pct(a: float, b: float) -> float:
    return (a - b) / b * 100 if b else 0.0


def _alerta(cur_k: str, base_k: str, cur: dict, base: dict) -> dict[str, str] | None:
    """3 indicadores favoráveis=verde, 1-2=âmbar, 0=vermelho (mesma lógica dos dashboards de referência)."""
    if cur_k == base_k:
        return None
    rend_up = cur["rendimento"] >= base["rendimento"]
    cons_c, cons_b = cur.get("consumo"), base.get("consumo")
    cons_down = cons_c is not None and cons_b is not None and cons_c <= cons_b
    ef_c, ef_b = cur.get("ef_motor"), base.get("ef_motor")
    ef_up = ef_c is not None and ef_b is not None and ef_c >= ef_b
    good = sum([rend_up, cons_down, ef_up])
    tipo, titulo = ("green", "Cenário favorável") if good == 3 else (("amber", "Cenário misto") if good else ("red", "Atenção"))
    partes = [
        f"Rendimento Real {'subiu' if rend_up else 'caiu'} {abs(_pct(cur['rendimento'], base['rendimento'])):.1f}% "
        f"({base['rendimento']:.3f} → {cur['rendimento']:.3f} ha/h) vs {base_k}."
    ]
    if cons_c is not None and cons_b is not None:
        partes.append(f"Consumo {'reduziu' if cons_c <= cons_b else 'aumentou'} {abs(_pct(cons_c, cons_b)):.1f}% "
                      f"({cons_b:.3f} → {cons_c:.3f} L/ha).")
    if base["area"]:
        up = cur["area"] >= base["area"]
        partes.append(f"Área operada {'cresceu' if up else 'reduziu'} {abs(_pct(cur['area'], base['area'])):.1f}% vs {base_k} "
                      f"({base['area']:.0f} → {cur['area']:.0f} ha).")
    if ef_c is not None and ef_b is not None:
        partes.append(f"Ef. Motor {'passou' if ef_up else 'recuou'} de {ef_b:.1f}% para {ef_c:.1f}%.")
    return {"tipo": tipo, "msg": f"<strong>{titulo} vs safra base ({base_k}):</strong> " + " ".join(partes)}


def build_ops_data(parsed: dict[str, Any], chm: float = CHM_PADRAO, diesel: float = DIESEL_PADRAO,
                   compare_safras: bool = True, compare_bench: bool = True):
    ops_data: dict[str, Any] = {}
    avisos: list[str] = []
    for key in parsed["order"]:
        op = parsed["ops"][key]
        codes = sorted(op["safras"], key=lambda c: (op["safras"][c]["ord"], c), reverse=True)  # mais recente 1º
        if not compare_safras:
            codes = codes[:1]
        cur_k, base_k = codes[0], codes[-1]
        safras, equip_by = {}, {}
        for code in codes:
            s = op["safras"][code]
            r = s["resumo"]
            dias = r["dias"]
            safras[code] = {
                "area": _r(r["area"], 6),
                "area_dia": _r(r["area"] / dias, 3) if dias and r["area"] else None,
                "rendimento": _r(r["rendimento"], 6),
                "ef_geral": _r(r["ef_geral"], 6),
                "ef_motor": _r(r["ef_motor"], 6),
                "consumo": _r(r["consumo"], 6),
                "parada": _r(r["parada"], 4),
                "vel": _r(r["vel"], 6),
                "sem_apont": _r(r["sem_apont"], 6),
                "inicio": r["inicio"], "fim": r["fim"], "dias": dias,
            }
            equip_by[code] = [
                {"eq": _esc(e["eq"]), "area": _r(e["area"], 3), "rend": _r(e["rend"], 4),
                 "ef_motor": _r(e["ef_motor"], 3), "ef_geral": _r(e["ef_geral"], 3),
                 "consumo": _r(e["consumo"], 4), "vel": _r(e["vel"], 3), "rpm": _r(e["rpm"], 1),
                 "parada": _r(e["parada"], 2)}
                for e in s["equip"]
            ]
        fam = op.get("familia") if compare_bench else None
        bm = BENCHMARK_NE.get(fam) if fam else None
        cur_s = op["safras"][cur_k]
        improd = sorted(cur_s["improdutivas"], key=lambda x: -x[1])
        item: dict[str, Any] = {
            "nome": _esc(op["nome"]),
            "icone": op["icone"],
            "unidConsume": "L/ha",
            "hasBench": bm is not None,
            "cur": cur_k,
            "base": base_k,
            "safras": safras,
            "equipBySafra": equip_by,
            "improdutivas": [{"categoria": _esc(n), "horas": _r(h, 2)} for n, h in improd[:10]],
            "improdCount": len(improd),
            "improdTotal": _r(sum(h for _, h in improd), 2) if improd else None,
            "paradaOrigem": cur_s["parada_origem"],
            "benchRef": _esc(op["bench_ref_nome"]) if (bm and op.get("bench_ref_nome")) else None,
            "defaultCHM": chm,
            "defaultDiesel": diesel,
        }
        if bm:
            keep = ("rendimento", "ef_motor", "ef_geral", "consumo", "parada")
            item["bench"] = {k: bm["bench"][k] for k in keep}
            item["top5"] = {k: bm["top5"][k] for k in keep}
        alerta = _alerta(cur_k, base_k, safras[cur_k], safras[base_k])
        if alerta:
            item["alerta"] = alerta
        ops_data[key] = item
    return ops_data, avisos


def _json_for_script(obj: Any) -> str:
    s = json.dumps(obj, ensure_ascii=False, indent=2)
    return s.replace("</", "<\\/").replace("<!--", "<\\!--")  # dados do usuário não fecham <script>


def _lista(nomes: list[str]) -> str:
    nomes = [_esc(n) for n in nomes]
    if len(nomes) <= 1:
        return "".join(nomes)
    return ", ".join(nomes[:-1]) + " e " + nomes[-1]


def _periodo(ops_data: dict[str, Any]) -> str:
    ini: list[date] = []
    fim: list[date] = []
    for o in ops_data.values():
        s = o["safras"][o["cur"]]
        try:
            if s["inicio"]:
                ini.append(datetime.strptime(s["inicio"], "%d/%m/%Y").date())
            if s["fim"]:
                fim.append(datetime.strptime(s["fim"], "%d/%m/%Y").date())
        except ValueError:
            pass
    if ini and fim:
        return f"{min(ini):%d/%m/%Y} a {max(fim):%d/%m/%Y}"
    return ""


def _nota_resumo(farm: str, ops_data: dict[str, Any], compare_safras: bool, compare_bench: bool,
                 warnings: list[str]) -> str:
    multi = [o["nome"] for o in ops_data.values() if len(o["safras"]) > 1]
    single = [o["nome"] for o in ops_data.values() if len(o["safras"]) == 1]
    com_bench = [o for o in ops_data.values() if o["hasBench"]]
    sem_bench = [o["nome"] for o in ops_data.values() if not o["hasBench"]]
    partes = [f'Dados extraídos das planilhas de apontamentos de {_esc(farm)} (linhas "Total" de cada operação).']
    if not compare_safras:
        partes.append("Comparação entre safras desativada: cada operação mostra apenas a safra mais recente.")
    elif multi and single:
        partes.append(f"Evolução entre safras e ganhos observados: {_lista(multi)}. "
                      f"Apenas uma safra disponível (análise sobre o período informado): {_lista(single)}.")
    elif multi:
        partes.append("Todas as operações têm mais de uma safra: o dashboard mostra a evolução entre safras e os ganhos observados.")
    else:
        partes.append("Cliente com apenas uma safra por operação: não há análise de evolução entre safras; "
                      "os indicadores do período são analisados isoladamente" + (" e contra o benchmark." if com_bench else "."))
    if not compare_bench:
        partes.append("Comparação com benchmark desativada: são exibidos apenas os dados operacionais.")
    else:
        partes.append("Benchmark Nordeste: tabela fixa de referência aplicada por família de operação "
                      "(Soja, Milho, Fertilização a Lanço e Pulverização); nunca lida da planilha.")
        refs = [f"{o['nome']} usa o benchmark de {o['benchRef']}" for o in ops_data.values() if o.get("benchRef")]
        if refs:
            partes.append("Por indicação da planilha: " + "; ".join(refs) + ".")
        if sem_bench:
            partes.append(f"Sem benchmark de referência (dados apenas informativos): {_lista(sem_bench)}.")
    calc = [o["nome"] for o in ops_data.values() if o["paradaOrigem"] == "calculado"]
    if calc:
        partes.append(f"Motor Ligado Parado não informado na planilha em {_lista(calc)}: calculado por "
                      f"{FORMULA_MLP}.")
    imp = [o["nome"] for o in ops_data.values() if o["improdCount"]]
    if imp:
        partes.append("Tempos improdutivos/auxiliares lidos da planilha identificam os principais gargalos de cada operação.")
    if warnings:
        partes.append("<strong>Avisos da leitura:</strong> " + " ".join(_esc(w) for w in warnings))
    return " ".join(partes)


def build_dashboard(parsed: dict[str, Any], farm_name: str, chm: float = CHM_PADRAO,
                    diesel: float = DIESEL_PADRAO, compare_safras: bool = True, compare_bench: bool = True,
                    now: datetime | None = None) -> tuple[str, list[str]]:
    """Retorna (html, avisos)."""
    now = now or datetime.now()
    farm_name = (farm_name or "Fazenda").strip()[:80] or "Fazenda"
    ops_data, extra = build_ops_data(parsed, chm, diesel, compare_safras, compare_bench)
    warnings = list(parsed["warnings"]) + extra
    order = parsed["order"]

    ref_key = max(ops_data, key=lambda k: parsed["ops"][k]["safras"][ops_data[k]["cur"]]["ord"])
    ref = ops_data[ref_key]["cur"]
    multi = any(len(o["safras"]) > 1 for o in ops_data.values())
    bench = any(o["hasBench"] for o in ops_data.values())
    m = re.match(r"^(\d{2})/(\d{2})$", ref)
    ref_long = f"20{m.group(1)}/20{m.group(2)}" if m else ref
    modo = ("Análise Operacional Multissafra" if multi else f"Análise Operacional · Safra {ref}") + \
           (" · Benchmark Nordeste" if bench else " · Sem comparação com benchmark")

    nav = "\n".join(
        f'  <button class="tab-btn" onclick="showTab(\'{k}\',this)">{parsed["ops"][k]["icone"]} '
        f'{_esc(parsed["ops"][k]["curto"])} <span id="badge_{k}" class="tab-badge pos">—</span></button>'
        for k in order
    )
    divs = "\n".join(f'<div id="tab_{k}" class="tab-content"></div>' for k in order)
    values = {
        "FARM": _esc(farm_name),
        "FARM_JSON": _json_for_script(_esc(farm_name)),
        "REF_SAFRA": _esc(ref),
        "REF_SAFRA_LONG": _esc(ref_long),
        "PERIODO": _esc(_periodo(ops_data)),
        "MODO_TXT": _esc(modo),
        "GERADO_EM": f"{_MESES[now.month - 1]}/{now.year}",
        "NAV_BUTTONS": nav,
        "TAB_DIVS": divs,
        "NOTA_RESUMO": _nota_resumo(farm_name, ops_data, compare_safras, compare_bench, warnings),
        "OPS_DATA_JSON": _json_for_script(ops_data),
        "OP_ORDER_JSON": json.dumps(order),
    }
    template = TEMPLATE_PATH.read_text(encoding="utf-8")
    out = re.sub(r"\{\{([A-Z_]+)\}\}", lambda mm: values[mm.group(1)], template)
    return out, warnings
