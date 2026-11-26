"""Leitura robusta da planilha de safras (Excel) -> estrutura de dados neutra.

Regras principais (aprendidas nos dashboards anteriores):
- Blocos de safra são detectados por texto ("SAFRA 2025-2026", "SAFRA 24/25", "SAFRINHA"...),
  nunca por posição fixa de linha.
- Colunas são localizadas pelo NOME do cabeçalho, não pela letra.
- Cada bloco termina na linha "Total" (tolera uma linha em branco isolada no meio).
- Percentuais podem vir como fração (0,49) ou já em % (49): a escala é detectada por coluna.
- Abas de cálculo ("calculos ...") são ignoradas: o benchmark vem da tabela fixa NE.
"""
from __future__ import annotations

import re
import unicodedata
import zipfile
from datetime import date, datetime
from typing import Any

import openpyxl

MAX_UNCOMPRESSED_BYTES = 300 * 1024 * 1024  # proteção contra zip-bomb


# ----------------------------------------------------------------- utilidades
def _norm(text: Any) -> str:
    """minúsculas, sem acentos, espaços normalizados."""
    if text is None:
        return ""
    s = unicodedata.normalize("NFKD", str(text))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().lower()


def _num(v: Any) -> float | None:
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("%", "")
    if not s or s.startswith("#"):
        return None
    # "1.234,56" (pt-BR) ou "1234.56"
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


# nome normalizado (parcial) do cabeçalho -> campo
_COLUMNS = [
    ("motor ligado parado", "parado"),
    ("tempo efetivo", "tempo_efetivo"),
    ("rendimento", "rendimento"),
    ("eficiencia geral", "ef_geral"),
    ("eficiencia de motor", "ef_motor"),
    ("eficiencia motor", "ef_motor"),
    ("sem apontamento", "sem_apont"),
    ("velocidade", "vel"),
    ("rpm", "rpm"),
    ("consumo", "consumo"),
    ("ha/dia", "ha_dia"),
    ("hora parada", "hora_parada"),
    ("area operacional", "area"),
    ("tempo (h)", "tempo"),
]


def _map_columns(header_cells: list[Any]) -> dict[str, int]:
    cols: dict[str, int] = {}
    for idx, cell in enumerate(header_cells):
        h = _norm(cell)
        if not h or h == "equipamento":
            continue
        for needle, field in _COLUMNS:
            if needle in h and field not in cols:
                cols[field] = idx
                break
    return cols


_DATE_RE = re.compile(r"(\d{1,2})/(\d{1,2})/(\d{4})")
_SAFRA_LONG_RE = re.compile(r"(\d{4})\s*[-/–]\s*(\d{4})")
_SAFRA_SHORT_RE = re.compile(r"(?<!\d)(\d{2})\s*/\s*(\d{2})(?!\d|/)")


def _safra_code(text: str) -> str | None:
    t = str(text)
    m = _SAFRA_LONG_RE.search(t)
    if m:
        return f"{m.group(1)[2:]}/{m.group(2)[2:]}"
    m = _SAFRA_SHORT_RE.search(t)
    if m:
        return f"{m.group(1)}/{m.group(2)}"
    return None


def _parse_period(texts: list[str], where: str, warnings: list[str]):
    """Retorna (inicio, fim, dias) ou (None, None, None)."""
    found: list[date] = []
    for t in texts:
        for d, m, y in _DATE_RE.findall(str(t)):
            try:
                found.append(date(int(y), int(m), int(d)))
            except ValueError:
                warnings.append(f"{where}: data inválida '{d}/{m}/{y}' no período.")
    if len(found) < 2:
        return None, None, None
    ini, fim = found[0], found[1]
    if ini > fim:
        # erro comum: ano invertido/errado no início -> recua o ano do início
        orig = ini
        while ini > fim:
            try:
                ini = ini.replace(year=ini.year - 1)
            except ValueError:  # 29/02
                ini = ini.replace(year=ini.year - 1, day=28)
        warnings.append(
            f"{where}: período com datas inconsistentes ({orig:%d/%m/%Y} a {fim:%d/%m/%Y}); "
            f"início ajustado para {ini:%d/%m/%Y} para o cálculo de dias."
        )
    return ini, fim, (fim - ini).days


# ------------------------------------------------------------ classificação
# (palavras que devem TODAS aparecer, chave, nome, nome curto da aba, ícone, família de benchmark)
_RULES = [
    (("plantio", "soja"), "plantio_soja", "Plantio de Soja", "Plantio Soja", "🌱", "plantio_soja"),
    (("plantio", "milho"), "plantio_milho", "Plantio de Milho", "Plantio Milho", "🌽", "plantio_milho"),
    (("colheita", "soja"), "colheita_soja", "Colheita de Soja", "Colheita Soja", "🌾", "colheita_soja"),
    (("colheita", "milho"), "colheita_milho", "Colheita de Milho", "Colheita Milho", "🚜", "colheita_milho"),
    (("pulveriz",), "pulverizacao", "Pulverização", "Pulverização", "💧", "pulverizacao"),
    (("kcl",), "kcl", "Adubação KCl (Cloreto de Potássio)", "Adubação KCl", "🧂", "solidos"),
    (("nitrog",), "nitrogenado", "Adubação Nitrogenada", "Adubação Nitrogenada", "💊", "solidos"),
]
_SOLIDOS_WORDS = ("adubac", "solido", "npk", "lanco", "distribu", "fertiliz", "calcar", "gesso", "ureia")

CANONICAL_ORDER = [r[1] for r in _RULES]


def _slug(text: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "_", _norm(text)).strip("_")
    return s or "operacao"


def classify_sheet(sheet_name: str) -> dict[str, Any]:
    n = _norm(sheet_name)
    for words, key, nome, curto, icone, fam in _RULES:
        if all(w in n for w in words):
            return {"key": key, "nome": nome, "curto": curto, "icone": icone, "familia": fam}
    key = _slug(sheet_name)
    nome = sheet_name.strip().title()
    fam = "solidos" if any(w in n for w in _SOLIDOS_WORDS) else None
    return {"key": key, "nome": nome, "curto": nome, "icone": "🧪" if fam else "📋", "familia": fam}


# ----------------------------------------------------------------- blocos
def _row_values(ws, r: int, ncols: int) -> list[Any]:
    return [ws.cell(r, c).value for c in range(1, ncols + 1)]


def _is_header(vals: list[Any]) -> bool:
    return any(_norm(v) == "equipamento" for v in vals[:3])


def _find_blocks(ws, warnings: list[str]) -> list[dict[str, Any]]:
    ncols = min(ws.max_column or 1, 40)
    nrows = ws.max_row or 0
    blocks: list[dict[str, Any]] = []
    r = 1
    while r <= nrows:
        vals = _row_values(ws, r, ncols)
        if not _is_header(vals):
            r += 1
            continue
        header_row = r
        cols = _map_columns(vals)
        # título do bloco: até 3 linhas acima do cabeçalho (ou o próprio cabeçalho)
        title_texts: list[str] = []
        for rr in range(header_row - 1, max(0, header_row - 4), -1):
            tv = [str(v) for v in _row_values(ws, rr, ncols) if v is not None]
            if any("safra" in _norm(t) or "periodo" in _norm(t) for t in tv):
                title_texts = tv
                break
            if _is_header(_row_values(ws, rr, ncols)):
                break  # chegou no bloco anterior
        where = f"Aba '{ws.title}' (linha {header_row})"
        code = None
        for t in title_texts:
            code = _safra_code(t)
            if code:
                break
        # lê linhas até 'Total'
        rows: list[list[Any]] = []
        total: list[Any] | None = None
        blanks = 0
        rr = header_row + 1
        while rr <= nrows:
            rv = _row_values(ws, rr, ncols)
            first = rv[0]
            if _is_header(rv):
                break
            if first is None or str(first).strip() == "":
                if all(v is None for v in rv):
                    blanks += 1
                    if blanks >= 2:
                        break
                    rr += 1
                    continue
                # primeira coluna vazia mas com números: ignora linha
                rr += 1
                continue
            blanks = 0
            if _norm(first).startswith("total"):
                total = rv
                break
            if any("safra" in _norm(v) for v in rv if isinstance(v, str)) and _num(rv[1] if len(rv) > 1 else None) is None:
                break  # início de outro bloco sem cabeçalho "Equipamento"
            rows.append(rv)
            rr += 1
        if code is None:
            warnings.append(f"{where}: não foi possível identificar a safra no título do bloco; bloco ignorado.")
        elif not rows and total is None:
            warnings.append(f"{where}: bloco da safra {code} sem dados; ignorado.")
        else:
            blocks.append(
                {"code": code, "cols": cols, "rows": rows, "total": total, "title": title_texts, "where": where}
            )
        r = max(rr, header_row + 1)
    return blocks


def _scale_pct(values: list[float | None]) -> float:
    """Fator para converter em %: 100 se os dados estão em fração (máx <= 1,5), senão 1."""
    nums = [abs(v) for v in values if v is not None]
    if not nums:
        return 1.0
    return 100.0 if max(nums) <= 1.5 else 1.0


def _get(row: list[Any] | None, cols: dict[str, int], field: str) -> float | None:
    if row is None or field not in cols or cols[field] >= len(row):
        return None
    return _num(row[cols[field]])


def _weighted(rows, cols, field, weight):
    num = den = 0.0
    for r in rows:
        v, w = _get(r, cols, field), _get(r, cols, weight)
        if v is not None and w:
            num += v * w
            den += w
    return num / den if den else None


def _build_safra(block: dict[str, Any], warnings: list[str]) -> dict[str, Any] | None:
    cols, rows, total, where = block["cols"], block["rows"], block["total"], block["where"]
    missing = [f for f in ("rendimento", "area") if f not in cols]
    if missing:
        warnings.append(f"{where}: colunas obrigatórias não encontradas ({', '.join(missing)}); bloco ignorado.")
        return None

    # escala de percentuais (por coluna, olhando equipamentos + total)
    scale = {}
    for f in ("ef_geral", "ef_motor", "sem_apont"):
        scale[f] = _scale_pct([_get(r, cols, f) for r in rows] + [_get(total, cols, f)])

    def pct(row, f):
        v = _get(row, cols, f)
        return None if v is None else v * scale[f]

    equip = []
    for r in rows:
        area, rend = _get(r, cols, "area"), _get(r, cols, "rendimento")
        if area is None and rend is None:
            continue
        equip.append(
            {
                "eq": str(r[0]).strip(),
                "area": area or 0.0,
                "rend": rend or 0.0,
                "ef_motor": pct(r, "ef_motor"),
                "ef_geral": pct(r, "ef_geral"),
                "consumo": _get(r, cols, "consumo"),
                "vel": _get(r, cols, "vel"),
                "rpm": _get(r, cols, "rpm"),
            }
        )
    equip.sort(key=lambda e: -e["area"])

    if total is not None:
        res = {
            "area": _get(total, cols, "area"),
            "rendimento": _get(total, cols, "rendimento"),
            "ef_geral": pct(total, "ef_geral"),
            "ef_motor": pct(total, "ef_motor"),
            "consumo": _get(total, cols, "consumo"),
            "vel": _get(total, cols, "vel"),
            "sem_apont": pct(total, "sem_apont"),
        }
    else:
        warnings.append(f"{where}: linha 'Total' ausente; indicadores calculados a partir dos equipamentos.")
        res = {
            "area": sum(e["area"] for e in equip),
            "rendimento": _weighted(rows, cols, "rendimento", "tempo_efetivo"),
            "ef_geral": (lambda v: None if v is None else v * scale["ef_geral"])(_weighted(rows, cols, "ef_geral", "tempo")),
            "ef_motor": (lambda v: None if v is None else v * scale["ef_motor"])(_weighted(rows, cols, "ef_motor", "tempo")),
            "consumo": _weighted(rows, cols, "consumo", "area"),
            "vel": _weighted(rows, cols, "vel", "tempo_efetivo"),
            "sem_apont": (lambda v: None if v is None else v * scale["sem_apont"])(_weighted(rows, cols, "sem_apont", "tempo")),
        }
    if res["area"] is None:
        res["area"] = sum(e["area"] for e in equip)
    if res["rendimento"] is None:
        warnings.append(f"{where}: rendimento total não encontrado; bloco ignorado.")
        return None

    ini, fim, dias = _parse_period(block["title"], where, warnings)
    res["inicio"] = ini.strftime("%d/%m/%Y") if ini else None
    res["fim"] = fim.strftime("%d/%m/%Y") if fim else None
    res["dias"] = dias
    return {"resumo": res, "equip": equip}


# --------------------------------------------------------------- API pública
def parse_workbook(path_or_file) -> dict[str, Any]:
    """Lê o Excel e devolve {'ops': {key: {...}}, 'order': [...], 'warnings': [...]}.

    Levanta ValueError com mensagem amigável se nada utilizável for encontrado.
    """
    warnings: list[str] = []
    try:
        with zipfile.ZipFile(path_or_file) as z:
            if sum(i.file_size for i in z.infolist()) > MAX_UNCOMPRESSED_BYTES:
                raise ValueError("Arquivo Excel grande demais após descompactar.")
        if hasattr(path_or_file, "seek"):
            path_or_file.seek(0)
        wb = openpyxl.load_workbook(path_or_file, data_only=True)
    except zipfile.BadZipFile as e:
        raise ValueError("O arquivo não é um Excel .xlsx válido.") from e
    except ValueError:
        raise
    except Exception as e:  # noqa: BLE001
        raise ValueError(f"Não foi possível abrir a planilha: {e}") from e

    ops: dict[str, dict[str, Any]] = {}
    for ws in wb.worksheets:
        if _norm(ws.title).startswith("calcul"):
            continue
        blocks = _find_blocks(ws, warnings)
        if not blocks:
            continue
        info = classify_sheet(ws.title)
        key = info["key"]
        n = 2
        while key in ops:
            key = f"{info['key']}_{n}"
            n += 1
        info = {**info, "key": key}
        safras: dict[str, Any] = {}
        for b in blocks:
            built = _build_safra(b, warnings)
            if not built:
                continue
            if b["code"] in safras:
                warnings.append(f"{b['where']}: safra {b['code']} repetida na aba; mantida a primeira ocorrência.")
                continue
            safras[b["code"]] = built
        if safras:
            ops[key] = {**info, "sheet": ws.title, "safras": safras}
        else:
            warnings.append(f"Aba '{ws.title}': nenhum bloco de safra utilizável.")

    if not ops:
        raise ValueError(
            "Nenhuma operação reconhecida na planilha. Cada aba precisa ter blocos com título "
            "'SAFRA AAAA-AAAA', cabeçalho iniciado por 'Equipamento' e uma linha 'Total'."
        )
    order = [k for k in CANONICAL_ORDER if k in ops] + [k for k in ops if k not in CANONICAL_ORDER]
    return {"ops": ops, "order": order, "warnings": warnings}
