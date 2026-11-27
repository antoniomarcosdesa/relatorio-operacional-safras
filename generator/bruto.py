"""Dados brutos diários (Processo / Equipamento / Data) -> estrutura do dashboard com 'Antes' x 'Depois'.

Formato aceito (export do sistema): cabeçalho com Processo, Equipamento, Data + indicadores; linhas 'Total'
(ignoradas) e linhas diárias, com Processo/Equipamento preenchidos só na primeira linha do grupo.
Os indicadores são recalculados a partir das linhas diárias, por equipamento e período.
"""
from __future__ import annotations

import re
import zipfile
from datetime import date, datetime
from typing import Any

import openpyxl

from .parser import CANONICAL_ORDER, _norm, _num, classify_sheet, motor_ligado_parado

_F = [("tempo efetivo", "tef"), ("rendimento", "rend"), ("eficiencia geral", "efg"), ("eficiencia de motor", "efm"),
      ("sem apontamento", "sa"), ("velocidade", "vel"), ("rpm", "rpm"), ("consumo medio", "cha"),
      ("consumo (l)", "litros"), ("consumo", "litros"), ("hora parada", "hp"), ("area operacional", "area"),
      ("tempo (h)", "tempo")]


def _to_date(v: Any) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        m = re.match(r"\s*(\d{1,2})/(\d{1,2})/(\d{4})", v)
        if m:
            try:
                return date(int(m[3]), int(m[2]), int(m[1]))
            except ValueError:
                return None
    return None


def _find_header(ws):
    for r in range(1, 15):
        vals = [_norm(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        if "processo" in vals and "equipamento" in vals and "data" in vals:
            cols = {"proc": vals.index("processo"), "eq": vals.index("equipamento"), "data": vals.index("data")}
            for i, h in enumerate(vals):
                for needle, f in _F:
                    if needle in h and f not in cols:
                        cols[f] = i
                        break
            return r, cols
    return None, None


def eh_bruto(fobj) -> bool:
    """True se o 1º arquivo tem cabeçalho Processo/Equipamento/Data."""
    try:
        if hasattr(fobj, "seek"):
            fobj.seek(0)
        wb = openpyxl.load_workbook(fobj, data_only=True, read_only=True)
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=10, values_only=True):
                n = [_norm(v) for v in row]
                if "processo" in n and "equipamento" in n and "data" in n:
                    return True
        return False
    except Exception:  # noqa: BLE001
        return False
    finally:
        if hasattr(fobj, "seek"):
            fobj.seek(0)


def _read(fobj, label, warnings):
    try:
        with zipfile.ZipFile(fobj) as z:
            if sum(i.file_size for i in z.infolist()) > 300 * 1024 * 1024:
                raise ValueError("Arquivo Excel grande demais após descompactar.")
        fobj.seek(0)
        wb = openpyxl.load_workbook(fobj, data_only=True, read_only=True)
    except zipfile.BadZipFile as e:
        raise ValueError(f"{label}: o arquivo não é um Excel .xlsx válido.") from e
    out = []
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        h = None
        for i, row in enumerate(rows[:15]):
            n = [_norm(v) for v in row]
            if "processo" in n and "equipamento" in n and "data" in n:
                h = i
                break
        if h is None:
            continue
        n = [_norm(v) for v in rows[h]]
        cols = {"proc": n.index("processo"), "eq": n.index("equipamento"), "data": n.index("data")}
        for i, hh in enumerate(n):
            for needle, f in _F:
                if needle in hh and f not in cols:
                    cols[f] = i
                    break
        falta = [f for f in ("area", "tempo", "tef") if f not in cols]
        if falta:
            warnings.append(f"[{label}] aba '{ws.title}': colunas não encontradas ({', '.join(falta)}); aba ignorada.")
            continue
        proc = eq = None
        for row in rows[h + 1:]:
            row = list(row) + [None] * (max(cols.values()) + 1 - len(row))
            p, e, d = row[cols["proc"]], row[cols["eq"]], row[cols["data"]]
            if isinstance(p, str) and p.strip() and p.strip().lower() != "total" and not p.startswith("Filtros"):
                proc = p.strip()
            if isinstance(e, str) and e.strip() and e.strip().lower() != "total":
                eq = e.strip()
            dt = _to_date(d)
            if dt is None or not proc or not eq:
                continue
            rec = {"proc": proc, "eq": eq, "data": dt}
            for f in ("tef", "tempo", "area", "litros", "hp", "efm", "efg", "sa", "vel", "rpm", "rend", "cha"):
                rec[f] = _num(row[cols[f]]) if f in cols else None
            out.append(rec)
    return out


def _agg(rows):
    area = sum(r["area"] or 0 for r in rows)
    tempo = sum(r["tempo"] or 0 for r in rows)
    tef = sum(r["tef"] or 0 for r in rows)
    hp = sum(r["hp"] or 0 for r in rows)
    litros = sum(r["litros"] or 0 for r in rows)

    def w(f, wt):
        num = den = 0.0
        for r in rows:
            if r[f] is not None and r[wt]:
                num += r[f] * r[wt]
                den += r[wt]
        return num / den if den else None

    sc = lambda f: 100.0 if all((r[f] or 0) <= 1.5 for r in rows) else 1.0  # noqa: E731
    on = sum(r["tef"] / r["efm"] for r in rows if r["efm"] and r["tef"])
    efm = (tef / on * 100.0) if on and tef else (w("efm", "tempo") or 0) * sc("efm") if w("efm", "tempo") else None
    return {
        "area": area, "tempo": tempo, "tef": tef,
        "rend": area / tef if tef else None,
        "ef_geral": tef / tempo * 100.0 if tempo else None,
        "ef_motor": efm,
        "consumo": litros / area if area and litros else None,
        "vel": w("vel", "tef"), "rpm": w("rpm", "tef"),
        "sem_apont": (w("sa", "tempo") * sc("sa")) if w("sa", "tempo") is not None else None,
        "parada": motor_ligado_parado(tempo, tef, efm, hp) if efm else None,
        "ini": min(r["data"] for r in rows), "fim": max(r["data"] for r in rows),
    }


def parse_bruto(files, corte: date, nome_antes: str = "Antes", nome_depois: str = "Depois",
                min_area: float = 50.0, _unico: bool = False) -> dict[str, Any]:
    """Une os arquivos brutos e divide em Antes (< corte) e Depois (>= corte)."""
    if not files:
        raise ValueError("Nenhuma planilha enviada.")
    warnings: list[str] = []
    recs = []
    for name, f in files:
        recs += _read(f, name, warnings)
    if not recs:
        raise ValueError("Nenhuma linha diária encontrada. O arquivo precisa ter as colunas Processo, Equipamento e Data.")
    # remove duplicidade exata entre arquivos (mesma linha enviada duas vezes)
    seen, uniq = set(), []
    for r in recs:
        k = (r["proc"], r["eq"], r["data"], r["area"], r["tempo"])
        if k in seen:
            continue
        seen.add(k)
        uniq.append(r)
    if len(uniq) < len(recs):
        warnings.append(f"{len(recs) - len(uniq)} linhas repetidas entre arquivos foram descartadas.")
    recs = uniq
    dmin, dmax = min(r["data"] for r in recs), max(r["data"] for r in recs)
    if _unico:
        corte = dmax.replace(year=dmax.year + 1)
    elif not (dmin < corte <= dmax):
        raise ValueError(f"A data limite ({corte:%d/%m/%Y}) precisa estar dentro do período dos dados "
                         f"({dmin:%d/%m/%Y} a {dmax:%d/%m/%Y}), com dados dos dois lados.")
    ops: dict[str, Any] = {}
    por_proc: dict[str, list] = {}
    for r in recs:
        por_proc.setdefault(r["proc"], []).append(r)
    ignorados = []
    for proc, rows in por_proc.items():
        if sum(r["area"] or 0 for r in rows) < min_area:
            ignorados.append(proc)
            continue
        nome = re.sub(r"^\s*-?\d+\s*-\s*", "", proc)
        info = classify_sheet(nome.title(), [])
        key = info["key"]
        op = ops.setdefault(key, {**info, "sheet": nome, "safras": {}, "arquivos": [f for f, _ in files], "_rows": []})
        op["_rows"] += rows
    for key, op in ops.items():
        rows = op.pop("_rows")
        for code, ordv, sel in ((nome_antes, 0, [r for r in rows if r["data"] < corte]),
                                (nome_depois, 1, [r for r in rows if r["data"] >= corte])):
            if not sel or sum(r["area"] or 0 for r in sel) <= 0:
                continue
            equip = []
            for eq in sorted({r["eq"] for r in sel}):
                er = [r for r in sel if r["eq"] == eq]
                a = _agg(er)
                if a["area"] <= 0 or a["rend"] is None:
                    continue
                equip.append({"eq": re.sub(r"^\s*\d+\s*-\s*", "", eq), "area": a["area"], "rend": a["rend"],
                              "ef_motor": a["ef_motor"], "ef_geral": a["ef_geral"], "consumo": a["consumo"],
                              "vel": a["vel"], "rpm": a["rpm"], "parada": a["parada"]})
            if not equip:
                continue
            equip.sort(key=lambda e: -e["area"])
            t = _agg(sel)
            op["safras"][code] = {
                "resumo": {"area": t["area"], "rendimento": t["rend"], "ef_geral": t["ef_geral"],
                           "ef_motor": t["ef_motor"], "consumo": t["consumo"], "vel": t["vel"],
                           "sem_apont": t["sem_apont"], "parada": t["parada"],
                           "inicio": t["ini"].strftime("%d/%m/%Y"), "fim": t["fim"].strftime("%d/%m/%Y"),
                           "dias": (t["fim"] - t["ini"]).days},
                "equip": equip, "improdutivas": [], "parada_origem": "calculado" if t["parada"] is not None else None,
                "ord": ordv,
            }
    ops = {k: v for k, v in ops.items() if v["safras"]}
    if not ops:
        raise ValueError("Nenhuma operação com área nos dados enviados.")
    if ignorados:
        warnings.append(f"{len(ignorados)} processos sem área operacional (apoio/serviços) não entraram no relatório.")
    if _unico:
        for op in ops.values():
            s = op["safras"].pop(nome_antes)
            op["safras"]["Período"] = s
        warnings.append(f"Período único consolidado ({dmin:%d/%m/%Y} a {dmax:%d/%m/%Y}), sem comparação entre datas.")
    else:
      warnings.append(f"Comparação por período: '{nome_antes}' = dados anteriores a {corte:%d/%m/%Y}; "
                    f"'{nome_depois}' = a partir de {corte:%d/%m/%Y}.")
    order = [k for k in CANONICAL_ORDER if k in ops] + sorted((k for k in ops if k not in CANONICAL_ORDER),
                                                               key=lambda k: -sum(s["resumo"]["area"] for s in ops[k]["safras"].values()))
    return {"ops": ops, "order": order, "warnings": warnings}
