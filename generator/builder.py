"""Monta o dashboard HTML (single-file) a partir dos dados lidos da planilha."""
from __future__ import annotations

import html
import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any

from .benchmarks import BENCHMARK_NE, CHM_PADRAO, DIESEL_PADRAO

TEMPLATE_PATH = Path(__file__).resolve().parent.parent / "templates" / "dashboard_template.html"

_MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
          "Setembro", "Outubro", "Novembro", "Dezembro"]


def _safra_sort_key(code: str) -> int:
    return int(code.split("/")[0])


def _r(v: float | None, nd: int) -> float | None:
    return None if v is None else round(float(v), nd)


def _esc(s: str) -> str:
    return html.escape(str(s), quote=True)


def _pct(a: float, b: float) -> float:
    return (a - b) / b * 100 if b else 0.0


def _alerta(op_key: str, cur_k: str, base_k: str, cur: dict, base: dict) -> dict[str, str] | None:
    """Mesma lógica dos dashboards de referência: 3 favoráveis=verde, 1-2=âmbar, 0=vermelho."""
    if cur_k == base_k:
        return None
    rend_up = cur["rendimento"] >= base["rendimento"]
    cons_c, cons_b = cur.get("consumo"), base.get("consumo")
    cons_down = (cons_c is not None and cons_b is not None and cons_c <= cons_b)
    ef_c, ef_b = cur.get("ef_motor"), base.get("ef_motor")
    ef_up = (ef_c is not None and ef_b is not None and ef_c >= ef_b)
    good = sum([rend_up, cons_down, ef_up])
    tipo, titulo = ("green", "Cenário favorável") if good == 3 else (("amber", "Cenário misto") if good else ("red", "Atenção"))

    partes = [
        f"Rendimento Real {'subiu' if rend_up else 'caiu'} {abs(_pct(cur['rendimento'], base['rendimento'])):.1f}% "
        f"({base['rendimento']:.3f} → {cur['rendimento']:.3f} ha/h) vs {base_k}."
    ]
    if cons_c is not None and cons_b is not None:
        partes.append(
            f"Consumo {'reduziu' if cons_c <= cons_b else 'aumentou'} {abs(_pct(cons_c, cons_b)):.1f}% "
            f"({cons_b:.3f} → {cons_c:.3f} L/ha)."
        )
    if base["area"]:
        up = cur["area"] >= base["area"]
        partes.append(
            f"Área operada {'cresceu' if up else 'reduziu'} {abs(_pct(cur['area'], base['area'])):.1f}% vs {base_k} "
            f"({base['area']:.0f} → {cur['area']:.0f} ha)."
        )
    if ef_c is not None and ef_b is not None:
        partes.append(f"Ef. Motor {'passou' if ef_up else 'recuou'} de {ef_b:.1f}% para {ef_c:.1f}%.")
    return {"tipo": tipo, "msg": f"<strong>{titulo} vs safra base ({base_k}):</strong> " + " ".join(partes)}


def build_ops_data(parsed: dict[str, Any], chm: float = CHM_PADRAO, diesel: float = DIESEL_PADRAO):
    ops_data: dict[str, Any] = {}
    extra_warnings: list[str] = []
    for key in parsed["order"]:
        op = parsed["ops"][key]
        codes = sorted(op["safras"], key=_safra_sort_key, reverse=True)  # mais recente primeiro
        cur_k, base_k = codes[0], codes[-1]
        safras, equip_by = {}, {}
        for code in codes:
            s = op["safras"][code]
            r = s["resumo"]
            safras[code] = {
                "area": _r(r["area"], 6),
                "rendimento": _r(r["rendimento"], 6),
                "ef_geral": _r(r["ef_geral"], 6),
                "ef_motor": _r(r["ef_motor"], 6),
                "consumo": _r(r["consumo"], 6),
                "vel": _r(r["vel"], 6),
                "sem_apont": _r(r["sem_apont"], 6),
                "inicio": r["inicio"],
                "fim": r["fim"],
                "dias": r["dias"],
            }
            equip_by[code] = [
                {
                    "eq": _esc(e["eq"]),
                    "area": _r(e["area"], 3),
                    "rend": _r(e["rend"], 4),
                    "ef_motor": _r(e["ef_motor"], 3),
                    "ef_geral": _r(e["ef_geral"], 3),
                    "consumo": _r(e["consumo"], 4),
                    "vel": _r(e["vel"], 3),
                    "rpm": _r(e["rpm"], 1),
                }
                for e in s["equip"]
            ]
        fam = op.get("familia")
        bm = BENCHMARK_NE.get(fam) if fam else None
        item: dict[str, Any] = {
            "nome": _esc(op["nome"]),
            "icone": op["icone"],
            "unidConsume": "L/ha",
            "hasBench": bm is not None,
            "base": base_k,
            "cur": cur_k,
            "safras": safras,
            "equipBySafra": equip_by,
            "defaultCHM": chm,
            "defaultDiesel": diesel,
        }
        if bm:
            keep = ("rendimento", "ef_motor", "ef_geral", "consumo")
            item["bench"] = {k: bm["bench"][k] for k in keep}
            item["top5"] = {k: bm["top5"][k] for k in keep}
        alerta = _alerta(key, cur_k, base_k, safras[cur_k], safras[base_k])
        if alerta:
            item["alerta"] = alerta
        else:
            extra_warnings.append(f"{op['nome']}: só há dados de uma safra ({cur_k}); sem comparação entre safras.")
        ops_data[key] = item
    return ops_data, extra_warnings


def _json_for_script(obj: Any) -> str:
    s = json.dumps(obj, ensure_ascii=False, indent=2)
    # impede que dados do usuário fechem a tag <script> ou abram comentário HTML
    return s.replace("</", "<\\/").replace("<!--", "<\\!--")


def build_dashboard(parsed: dict[str, Any], farm_name: str, chm: float = CHM_PADRAO,
                    diesel: float = DIESEL_PADRAO, now: datetime | None = None) -> tuple[str, list[str]]:
    """Retorna (html, avisos)."""
    now = now or datetime.now()
    farm_name = (farm_name or "Fazenda").strip()[:80] or "Fazenda"
    ops_data, extra = build_ops_data(parsed, chm, diesel)
    warnings = list(parsed["warnings"]) + extra
    order = parsed["order"]

    ref = max((o["cur"] for o in ops_data.values()), key=_safra_sort_key)
    ref_long = f"20{ref.split('/')[0]}/20{ref.split('/')[1]}"

    nav = "\n".join(
        f'  <button class="tab-btn" onclick="showTab(\'{k}\',this)">{parsed["ops"][k]["icone"]} '
        f'{_esc(parsed["ops"][k]["curto"])} <span id="badge_{k}" class="tab-badge pos">—</span></button>'
        for k in order
    )
    divs = "\n".join(f'<div id="tab_{k}" class="tab-content"></div>' for k in order)
    warn_note = ""
    if warnings:
        warn_note = " <strong>Avisos da leitura da planilha:</strong> " + " ".join(_esc(w) for w in warnings)

    values = {
        "FARM": _esc(farm_name),
        "FARM_JSON": _json_for_script(_esc(farm_name)),
        "REF_SAFRA": ref,
        "REF_SAFRA_LONG": ref_long,
        "GERADO_EM": f"{_MESES[now.month - 1]}/{now.year}",
        "NAV_BUTTONS": nav,
        "TAB_DIVS": divs,
        "WARNINGS_NOTE": warn_note,
        "OPS_DATA_JSON": _json_for_script(ops_data),
        "OP_ORDER_JSON": json.dumps(order),
    }
    template = TEMPLATE_PATH.read_text(encoding="utf-8")
    out = re.sub(r"\{\{([A-Z_]+)\}\}", lambda m: values[m.group(1)], template)
    return out, warnings
