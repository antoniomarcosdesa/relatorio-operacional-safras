"""Relatório de PARAMETRIZAÇÃO (comparativo entre períodos "Antes" x "Depois").

Entrada (Excel, um ou vários arquivos): linhas diárias por equipamento/processo/estado, com colunas
(os nomes são localizados por palavra-chave, a ordem não importa):

  Período (Antes/Depois)  opcional se os períodos forem declarados (abaixo) ou informados no site
  Equipamento             obrigatório
  Processo                opcional (padrão: "Geral")
  Estado                  opcional: Efetivo / Deslocamento / Parado (padrão: Efetivo)
  Data                    obrigatório
  Horas                   obrigatório (horas motor)
  RPM                     obrigatório (RPM médio)
  Velocidade (km/h)       opcional
  Consumo (l/h)           opcional
  Litros                  opcional (se ausente = Horas x l/h)
  Área (ha)               opcional (sem ela, l/ha e ha/h ficam indisponíveis)

Declaração de períodos e meta (em qualquer aba, nas primeiras 40 linhas, ou numa aba "Parâmetros"):
  Meta RPM | 2100
  Antes    | 01/10/2025 | 08/11/2026
  Depois   | 09/11/2026 | 23/11/2026
"""
from __future__ import annotations

import html as _html
import json
import re
import zipfile
from collections import defaultdict
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any

import openpyxl

from .parser import _dates_in, _norm, _num

TEMPLATE_PATH = Path(__file__).resolve().parent.parent / "templates" / "parametrizacao_template.html"
ESTADOS = ("Efetivo", "Deslocamento", "Parado")
MAX_UNCOMPRESSED_BYTES = 300 * 1024 * 1024


# ----------------------------------------------------------------- leitura
def _map_header(h: str) -> str | None:
    if not h:
        return None
    if "rpm" in h:
        return "rpm"
    if "l/ha" in h:
        return "lha"
    if "l/h" in h or "litros/h" in h or "litro por hora" in h or "litros por hora" in h:
        return "lh"
    if "km/h" in h or "velocid" in h:
        return "vel"
    if "ha/h" in h or "rendimento" in h:
        return None
    if "area" in h or h in ("ha", "hectares", "ha trabalhados"):
        return "area"
    if h.startswith("litros") or "diesel" in h or "combust" in h:
        return "litros"
    if "hora" in h or "tempo" in h:
        return "h"
    if "periodo" in h or h in ("fase", "momento"):
        return "periodo"
    if "equip" in h or "maquina" in h or "frota" in h:
        return "eq"
    if "process" in h or "operac" in h or "ativid" in h:
        return "proc"
    if "estado" in h or "status" in h or "situac" in h:
        return "estado"
    if h == "data" or h.startswith("data ") or h == "dia":
        return "data"
    return None


def _to_date(v: Any) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        d = _dates_in([v], "", [])
        if d:
            return d[0]
    return None


def _periodo_code(v: Any) -> str | None:
    n = _norm(v)
    if not n:
        return None
    if n.startswith("ant") or n == "a":
        return "A"
    if n.startswith("dep") or n.startswith("apos") or n.startswith("pos") or n == "d":
        return "D"
    return None


def _estado(v: Any, unknown: set[str]) -> str:
    n = _norm(v)
    if not n:
        return "Efetivo"
    if n.startswith("efet") or n.startswith("trabalh"):
        return "Efetivo"
    if n.startswith("desloc"):
        return "Deslocamento"
    if n.startswith("par"):
        return "Parado"
    unknown.add(str(v).strip())
    return "Parado"


def _scan_declarations(ws, limit_rows: int | None):
    meta = antes = depois = None
    maxr = ws.max_row or 0
    maxc = min(ws.max_column or 1, 20)
    for r in range(1, (min(maxr, limit_rows) if limit_rows else maxr) + 1):
        row = [ws.cell(r, c).value for c in range(1, maxc + 1)]
        for idx, v in enumerate(row):
            if not isinstance(v, str):
                continue
            n = _norm(v)
            if "meta" in n and "rpm" in n:
                nums = [_num(x) for x in row[idx + 1:] if _num(x) is not None]
                if nums:
                    meta = nums[0]
                else:
                    m = re.search(r"(\d{3,4})(?:[.,]\d+)?\s*$", v)
                    if m:
                        meta = float(m.group(1))
            elif n.startswith("antes") or n.startswith("depois"):
                ds = _dates_in(row[idx:], "", [])
                if len(ds) >= 2:
                    if n.startswith("antes"):
                        antes = (ds[0], ds[1])
                    else:
                        depois = (ds[0], ds[1])
    return meta, antes, depois


def _find_table(ws):
    maxr = min(ws.max_row or 0, 80)
    maxc = min(ws.max_column or 1, 30)
    for r in range(1, maxr + 1):
        cols: dict[str, int] = {}
        for c in range(1, maxc + 1):
            f = _map_header(_norm(ws.cell(r, c).value))
            if f and f not in cols:
                cols[f] = c
        if {"eq", "data", "h", "rpm"} <= set(cols):
            return r, cols
    return None, {}


def parse_parametrizacao(files: list[tuple[str, Any]], meta_rpm: float | None = None,
                         depois_inicio: date | None = None) -> dict[str, Any]:
    if not files:
        raise ValueError("Nenhuma planilha enviada.")
    warnings: list[str] = []
    raw: list[dict[str, Any]] = []
    decl_meta = decl_antes = decl_depois = None
    unknown_estados: set[str] = set()
    has_area = has_litros_col = False

    for name, fobj in files:
        try:
            with zipfile.ZipFile(fobj) as z:
                if sum(i.file_size for i in z.infolist()) > MAX_UNCOMPRESSED_BYTES:
                    raise ValueError(f"{name}: arquivo grande demais após descompactar.")
            fobj.seek(0)
            wb = openpyxl.load_workbook(fobj, data_only=True)
        except zipfile.BadZipFile as e:
            raise ValueError(f"{name}: não é um Excel .xlsx válido.") from e
        for ws in wb.worksheets:
            full = any(k in _norm(ws.title) for k in ("param", "config", "meta"))
            m, a, d = _scan_declarations(ws, None if full else 40)
            decl_meta = decl_meta or m
            decl_antes = decl_antes or a
            decl_depois = decl_depois or d
            hr, cols = _find_table(ws)
            if not cols:
                continue
            if "area" in cols:
                has_area = True
            if "litros" in cols:
                has_litros_col = True
            for r in range(hr + 1, (ws.max_row or 0) + 1):
                g = lambda k: ws.cell(r, cols[k]).value if k in cols else None  # noqa: E731
                eq, dt, h = g("eq"), _to_date(g("data")), _num(g("h"))
                if eq is None or str(eq).strip() == "" or dt is None or h is None or h <= 0:
                    continue
                lh = _num(g("lh"))
                litros = _num(g("litros"))
                area = _num(g("area"))
                lha = _num(g("lha"))
                if litros is None and lh is not None:
                    litros = h * lh
                if lh is None and litros is not None:
                    lh = litros / h
                if area is None and litros is not None and lha:
                    area = litros / lha
                raw.append({
                    "per": _periodo_code(g("periodo")), "eq": str(eq).strip(),
                    "proc": (str(g("proc")).strip() if g("proc") not in (None, "") else "Geral"),
                    "st": _estado(g("estado"), unknown_estados), "d": dt, "h": h,
                    "rpm": _num(g("rpm")) or 0.0, "vel": _num(g("vel")) or 0.0,
                    "lh": lh or 0.0, "L": litros or 0.0, "area": area or 0.0,
                })
    if not raw:
        raise ValueError(
            "Nenhuma linha utilizável. A planilha precisa de uma tabela com as colunas Equipamento, Data, Horas e RPM "
            "(e, de preferência, Período, Processo, Estado, Velocidade, Consumo l/h e Área)."
        )
    if unknown_estados:
        warnings.append("Estados não reconhecidos tratados como 'Parado': " + ", ".join(sorted(unknown_estados)) + ".")

    meta = meta_rpm or decl_meta
    if not meta:
        raise ValueError("Informe a meta de RPM (no site ou na planilha: célula 'Meta RPM' com o valor ao lado).")

    antes, depois = decl_antes, decl_depois
    if depois_inicio and not depois:
        dmax = max(r["d"] for r in raw)
        depois = (depois_inicio, dmax)
    sem_periodo = [r for r in raw if r["per"] is None]
    if sem_periodo:
        if not (antes or depois):
            raise ValueError(
                "Não foi possível separar 'Antes' e 'Depois': informe uma coluna 'Período' (Antes/Depois), declare os "
                "períodos na planilha (linhas 'Antes | início | fim' e 'Depois | início | fim') ou informe a data de "
                "início do 'Depois' no site."
            )
        perdidas = 0
        for r in sem_periodo:
            if depois and depois[0] <= r["d"] <= depois[1]:
                r["per"] = "D"
            elif antes and antes[0] <= r["d"] <= antes[1]:
                r["per"] = "A"
            elif antes is None and depois and r["d"] < depois[0]:
                r["per"] = "A"
            else:
                perdidas += 1
        if perdidas:
            warnings.append(f"{perdidas} linha(s) fora dos períodos declarados foram ignoradas.")
    rows = [r for r in raw if r["per"] in ("A", "D")]
    if not any(r["per"] == "A" for r in rows):
        warnings.append("Sem dados no período 'Antes': os comparativos ficam indisponíveis.")
    if not any(r["per"] == "D" for r in rows):
        warnings.append("Sem dados no período 'Depois': os comparativos ficam indisponíveis.")
    if not any(r["area"] > 0 for r in rows):
        warnings.append("Área não informada: indicadores por hectare (l/ha, ha/h) ficam indisponíveis.")
    return {"rows": rows, "meta": float(meta), "has_area": has_area, "has_litros_col": has_litros_col,
            "warnings": warnings}


# ------------------------------------------------------------------ análise
def _agg(rows: list[dict[str, Any]]) -> dict[str, float | None]:
    h = sum(r["h"] for r in rows)
    if not h:
        return {k: None for k in ("h", "L", "area", "rpm", "vel", "lh", "lha", "hah")}
    L = sum(r["L"] for r in rows)
    a = sum(r["area"] for r in rows)
    return {"h": h, "L": L, "area": a,
            "rpm": sum(r["rpm"] * r["h"] for r in rows) / h,
            "vel": sum(r["vel"] * r["h"] for r in rows) / h,
            "lh": L / h, "lha": (L / a) if a else None, "hah": (a / h) if a else None}


def _var(a: float | None, b: float | None) -> str:
    if a in (None, 0) or b is None:
        return ""
    v = (b - a) / a * 100
    return f" ({'+' if v > 0 else ''}{v:.0f}%)"


def _fmt(v: float | None, nd: int = 1) -> str:
    return "–" if v is None else f"{v:.{nd}f}".replace(".", ",")


def _linha(label: str, A: dict, D: dict) -> str:
    return (f"<b>{_html.escape(label)}:</b> RPM {_fmt(A['rpm'], 0)} → {_fmt(D['rpm'], 0)} · "
            f"km/h {_fmt(A['vel'])} → {_fmt(D['vel'])}{_var(A['vel'], D['vel'])} · "
            f"l/h {_fmt(A['lh'])} → {_fmt(D['lh'])}{_var(A['lh'], D['lh'])} · "
            f"l/ha {_fmt(A['lha'], 3)} → {_fmt(D['lha'], 3)}{_var(A['lha'], D['lha'])} · "
            f"rendimento {_fmt(A['hah'])} → {_fmt(D['hah'])} ha/h{_var(A['hah'], D['hah'])} · "
            f"base antes: {_fmt(A['h'], 0)} h.")


def gerar_insights(rows: list[dict[str, Any]], meta: float) -> list[str]:
    ins: list[str] = []
    eqs = sorted({r["eq"] for r in rows})
    ef = [r for r in rows if r["st"] == "Efetivo"]
    com = {r["proc"] for r in ef if r["per"] == "D"}
    for e in eqs:
        A = _agg([r for r in ef if r["eq"] == e and r["per"] == "A"])
        D = _agg([r for r in ef if r["eq"] == e and r["per"] == "D"])
        if A["h"] and D["h"]:
            ins.append(_linha(f"{e} (todo o período antes)", A, D))
            Ac = _agg([r for r in ef if r["eq"] == e and r["per"] == "A" and r["proc"] in com])
            antes_procs = {r["proc"] for r in ef if r["eq"] == e and r["per"] == "A"}
            if Ac["h"] and antes_procs - com:
                ins.append(_linha(f"{e} (só processos comuns ao depois)", Ac, D))
            if D["h"] < 5:
                ins.append(f"<b>{_html.escape(e)}:</b> amostra pequena no 'depois' ({_fmt(D['h'])} h); leia a comparação com cautela.")
    # desvio da meta
    A, D = _agg([r for r in ef if r["per"] == "A"]), _agg([r for r in ef if r["per"] == "D"])
    if A["rpm"] and D["rpm"]:
        ins.append(f"<b>Meta de {meta:.0f} rpm:</b> RPM médio efetivo {A['rpm']:.0f} (desvio {A['rpm'] - meta:+.0f}) → "
                   f"{D['rpm']:.0f} (desvio {D['rpm'] - meta:+.0f}).")
    # aproveitamento do motor
    partes = []
    for e in eqs:
        seg = []
        for p in ("A", "D"):
            x = [r for r in rows if r["eq"] == e and r["per"] == p]
            tot = sum(r["h"] for r in x)
            if tot:
                seg.append(f"{sum(r['h'] for r in x if r['st'] == 'Efetivo') / tot * 100:.0f}%/"
                           f"{sum(r['h'] for r in x if r['st'] == 'Parado') / tot * 100:.0f}%")
        if len(seg) == 2:
            partes.append(f"{_html.escape(e)} {seg[0]} → {seg[1]}")
    if partes:
        ins.append("<b>Aproveitamento do motor ligado (efetivo / parado):</b> " + " · ".join(partes) + ".")
    # leitura do histórico: RPM médio mensal do 'antes'
    leit = []
    for e in eqs:
        mes: dict[str, list] = defaultdict(list)
        for r in ef:
            if r["eq"] == e and r["per"] == "A":
                mes[r["d"].strftime("%Y-%m")].append(r)
        if len(mes) >= 2:
            m = {k: _agg(v)["rpm"] for k, v in mes.items() if _agg(v)["rpm"]}
            lo, hi = min(m, key=m.get), max(m, key=m.get)
            leit.append(f"{_html.escape(e)} ~{m[lo]:.0f} rpm em {lo[5:]}/{lo[2:4]} e ~{m[hi]:.0f} rpm em {hi[5:]}/{hi[2:4]}")
    if leit:
        ins.append("<b>Leitura do histórico:</b> RPM médio mensal no 'antes': " + "; ".join(leit) + ". Períodos longos misturam "
                   "safras, processos e condições diferentes: use os filtros de janela e de processos comuns para uma comparação mais justa.")
    ins.append("<b>Cálculo:</b> médias de RPM, velocidade e consumo ponderadas pelas horas motor; l/ha = litros ÷ área; "
               "rendimento = área ÷ horas.")
    return ins


# ----------------------------------------------------------------- HTML
def _json(obj: Any) -> str:
    return json.dumps(obj, ensure_ascii=False).replace("</", "<\\/").replace("<!--", "<\\!--")


def build_parametrizacao(parsed: dict[str, Any], titulo: str = "", now: datetime | None = None) -> tuple[str, list[str]]:
    now = now or datetime.now()
    rows = parsed["rows"]
    meta = parsed["meta"]
    eqs = sorted({r["eq"] for r in rows})
    titulo = (titulo or "").strip()[:120] or ("Equipamentos " + " · ".join(eqs[:6]) + ("…" if len(eqs) > 6 else ""))

    def span(p):
        ds = [r["d"] for r in rows if r["per"] == p]
        return (min(ds), max(ds)) if ds else None

    sa, sd = span("A"), span("D")
    fmt_d = lambda d: d.strftime("%d/%m/%Y")  # noqa: E731
    antes_txt = f"{fmt_d(sa[0])}–{fmt_d(sa[1])}" if sa else "sem dados"
    depois_txt = f"{fmt_d(sd[0])}–{fmt_d(sd[1])}" if sd else "sem dados"
    depois_ini = sd[0] if sd else date.today()
    cut_ms = int(datetime(depois_ini.year, depois_ini.month, depois_ini.day, tzinfo=timezone.utc).timestamp() * 1000)

    data_rows = [
        [r["per"], r["eq"], r["proc"], r["st"], r["d"].isoformat(), round(r["h"], 4), round(r["rpm"], 1),
         round(r["vel"], 2), round(r["lh"], 2), round(r["L"], 3), round(r["area"], 2)]
        for r in sorted(rows, key=lambda x: (x["eq"], x["d"]))
    ]
    values = {
        "META": f"{meta:g}",
        "TITULO_TXT": _html.escape(titulo),
        "TITULO": _html.escape(titulo),
        "ANTES_TXT": antes_txt,
        "DEPOIS_TXT": depois_txt,
        "GERADO_EM": now.strftime("%d/%m/%Y"),
        "EQUIP_OPTIONS": "".join(f"<option>{_html.escape(e)}</option>" for e in eqs),
        "CUT_MS": str(cut_ms),
        "EQS_JSON": _json(eqs),
        "DEPOIS_INI_JSON": _json(fmt_d(depois_ini)),
        "R_JSON": _json(data_rows),
        "INS_JSON": _json(gerar_insights(rows, meta)),
    }
    tpl = TEMPLATE_PATH.read_text(encoding="utf-8")
    out = re.sub(r"__([A-Z_]+)__", lambda m: values.get(m.group(1), m.group(0)), tpl)
    return out, parsed["warnings"]
