"""Leitura robusta das planilhas de operação (Excel) -> estrutura de dados neutra.

Aceita layouts diferentes na mesma planilha ou em planilhas diferentes:
  A) uma aba por operação com VÁRIOS blocos de safra (título "SAFRA 2025-2026" + "PERIODO: ...")
  B) uma aba por operação com UM bloco (linha 1: cliente | operação | 25/26 | início | data | fim | data)
Em ambos: cabeçalho iniciado por "Equipamento", linhas dos equipamentos e linha "Total".
Opcional: tabela "Operação Improdutivas/auxiliar" (categoria | horas) abaixo do bloco.

Regras aprendidas nos dashboards anteriores:
- blocos detectados por texto, nunca por posição fixa;
- colunas localizadas pelo NOME do cabeçalho;
- percentuais podem vir como fração (0,49) ou em % (49): escala detectada por coluna;
- abas "calculos"/"cálculos" são ignoradas (benchmark vem da tabela fixa NE);
- "Motor Ligado Parado" ausente (ou só com texto de fórmula) é CALCULADO (ver motor_ligado_parado).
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
    if isinstance(v, (datetime, date)):
        return None
    s = str(v).strip().replace("%", "")
    if not s or s.startswith("#"):
        return None
    if "," in s:  # "1.234,56" (pt-BR)
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


# ------------------------------------------------------ Motor Ligado Parado
def motor_ligado_parado(tempo: float | None, tempo_efetivo: float | None,
                        ef_motor_pct: float | None, hora_parada: float | None) -> float | None:
    """Motor Ligado Parado (%) quando a planilha não informa o valor.

    Fórmula (exemplo da planilha Agrobrava/Colorado):
        MLP = [(Hora Parada − (Tempo − Tempo Efetivo ÷ Ef. Motor)) ÷ (Tempo Efetivo ÷ Ef. Motor)] × 100

    - Tempo Efetivo ÷ Ef. Motor  = horas com o motor LIGADO;
    - Tempo − (horas motor ligado) = horas com o motor DESLIGADO;
    - Hora Parada − (motor desligado) = horas paradas com o motor ligado;
    - dividido pelas horas de motor ligado, em %.
    ef_motor_pct em % (0-100). Resultado limitado a [0, 100]; None se faltar dado.
    """
    if None in (tempo, tempo_efetivo, ef_motor_pct, hora_parada):
        return None
    if ef_motor_pct <= 0 or tempo_efetivo <= 0:
        return None
    motor_on = tempo_efetivo / (ef_motor_pct / 100.0)
    if motor_on <= 0:
        return None
    motor_off = tempo - motor_on
    mlp = (hora_parada - motor_off) / motor_on * 100.0
    return max(0.0, min(100.0, mlp))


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
_ISO_RE = re.compile(r"(\d{4})-(\d{2})-(\d{2})")
_SAFRA_LONG_RE = re.compile(r"(\d{4})\s*[-/–]\s*(\d{4})")
_SAFRA_SHORT_RE = re.compile(r"(?<![\d/])(\d{2})\s*/\s*(\d{2})(?![\d/])")


def _safra_code(text: str) -> str | None:
    t = str(text)
    m = _SAFRA_LONG_RE.search(t)
    if m:
        return f"{m.group(1)[2:]}/{m.group(2)[2:]}"
    m = _SAFRA_SHORT_RE.search(t)
    if m:
        return f"{m.group(1)}/{m.group(2)}"
    return None


def _dates_in(vals: list[Any], where: str, warnings: list[str]) -> list[date]:
    found: list[date] = []
    for v in vals:
        if isinstance(v, datetime):
            found.append(v.date())
        elif isinstance(v, date):
            found.append(v)
        elif isinstance(v, str):
            for d, m, y in _DATE_RE.findall(v):
                try:
                    found.append(date(int(y), int(m), int(d)))
                except ValueError:
                    warnings.append(f"{where}: data inválida '{d}/{m}/{y}' no período.")
            if not _DATE_RE.search(v):
                for y, m, d in _ISO_RE.findall(v):
                    try:
                        found.append(date(int(y), int(m), int(d)))
                    except ValueError:
                        pass
    return found


def _parse_period(vals: list[Any], where: str, warnings: list[str]):
    """Retorna (inicio, fim, dias) ou (None, None, None)."""
    found = _dates_in(vals, where, warnings)
    if len(found) < 2:
        return None, None, None
    ini, fim = found[0], found[1]
    if ini > fim:
        # erro comum: ano errado no início -> recua o ano do início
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
_SOLIDOS_WORDS = ("adubac", "solido", "npk", "lanco", "distribu", "fertiliz", "gesso", "ureia")
_ICONS = [("feij", "🫘"), ("milhet", "🌾"), ("gradag", "🚜"), ("corretiv", "🪨"), ("calag", "🪨"),
          ("aduba", "🧪"), ("distrib", "🧪"), ("plantio", "🌱"), ("colheita", "🚜"), ("subsol", "🚜")]

CANONICAL_ORDER = [r[1] for r in _RULES]


def _slug(text: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "_", _norm(text)).strip("_")
    return s or "operacao"


def _match_rule(norm_text: str):
    for words, key, nome, curto, icone, fam in _RULES:
        if all(w in norm_text for w in words):
            return key, nome, curto, icone, fam
    if any(w in norm_text for w in _SOLIDOS_WORDS):
        return None, None, None, None, "solidos"
    return None


def _clean_sheet_name(name: str) -> str:
    s = re.sub(r"(?i)\b(dados|calculos?|c[áa]lculos?)\b", " ", name)
    s = re.sub(r"\s+", " ", s).strip(" -_")
    return s


def classify_sheet(sheet_name: str, title_texts: list[str] | None = None) -> dict[str, Any]:
    """Define chave, nome, ícone e família de benchmark.

    Dicas escritas na própria planilha (título do bloco) têm efeito:
      - "sem benchmark" / "sem dados de benchmark"  -> operação sem benchmark
      - "usar plantio milho como benchmark/referência" -> usa o benchmark daquela família
    """
    title_norm = _norm(" | ".join(title_texts or []))
    clean = _clean_sheet_name(sheet_name) or sheet_name
    n = _norm(clean)
    info: dict[str, Any] = {"bench_ref": None, "no_bench": False}

    m = _match_rule(n)
    if m and m[0]:
        key, nome, curto, icone, fam = m
    else:
        # nome genérico (limpa a sheet): chave própria, ícone por palavra-chave
        key = _slug(clean)
        nome = " ".join(w.capitalize() if w.islower() or w.isupper() else w for w in clean.split())
        curto = nome
        icone = next((ic for kw, ic in _ICONS if kw in n), "📋")
        fam = m[4] if m else None
        if fam == "solidos":
            icone = "🧪"
    explicit_none = bool(re.search(r"sem (dados de |informacao de )?bench\w*|sem referencia", title_norm))
    hint = re.search(r"usar (.+?) como (?:bench\w*|referencia)", title_norm)
    if explicit_none:
        fam, info["no_bench"] = None, True
    elif hint:
        hm = _match_rule(hint.group(1))
        if hm:
            fam = hm[4]
            info["bench_ref"] = hm[1] if hm[1] else hint.group(1)
            info["bench_ref_nome"] = hm[2] if hm[2] else hint.group(1).title()
    elif fam is None:
        # tenta pelo texto do título (ex.: título "pulverização" em aba chamada "Dados")
        for t in title_texts or []:
            tm = _match_rule(_norm(t))
            if tm and tm[0]:
                key, nome, curto, icone, fam = tm
                break
    return {"key": key, "nome": nome, "curto": curto, "icone": icone, "familia": fam, **info}


# ----------------------------------------------------------------- blocos
def _row_values(ws, r: int, ncols: int) -> list[Any]:
    return [ws.cell(r, c).value for c in range(1, ncols + 1)]


def _is_header(vals: list[Any]) -> bool:
    return any(_norm(v) == "equipamento" for v in vals[:3])


def _is_title_row(vals: list[Any]) -> bool:
    for v in vals:
        if isinstance(v, str):
            n = _norm(v)
            if "safra" in n or "periodo" in n or n in ("inicio", "fim") or _safra_code(v):
                return True
    return False


def _read_improdutivas(ws, start_row: int, ncols: int, nrows: int):
    """Tabela 'Operação Improdutivas/auxiliar' (categoria | horas) logo após o Total."""
    marker = None
    r = start_row
    while r <= min(nrows, start_row + 15):
        rv = _row_values(ws, r, ncols)
        if _is_header(rv):
            return []
        for ci, v in enumerate(rv):
            if isinstance(v, str) and "improdut" in _norm(v):
                marker = (r, ci)
                break
        if marker:
            break
        r += 1
    if not marker:
        return []
    row0, ci = marker
    items: list[tuple[str, float]] = []
    blanks = 0
    rr = row0 + 1
    while rr <= nrows:
        rv = _row_values(ws, rr, ncols)
        if _is_header(rv) or _is_title_row([rv[0]] if rv else []):
            break
        name = rv[ci] if ci < len(rv) else None
        hrs = _num(rv[ci + 1]) if ci + 1 < len(rv) else None
        if name is None or str(name).strip() == "":
            blanks += 1
            if blanks >= 2:
                break
            rr += 1
            continue
        blanks = 0
        n = str(name).strip()
        if hrs is not None and hrs > 0 and not _norm(n).startswith("total"):
            items.append((n, hrs))
        rr += 1
    return items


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
        title_vals: list[Any] = []
        for rr in range(header_row - 1, max(0, header_row - 4), -1):
            tv = _row_values(ws, rr, ncols)
            if _is_title_row(tv):
                title_vals = [v for v in tv if v is not None]
                break
            if _is_header(tv):
                break
        where = f"Aba '{ws.title}' (linha {header_row})"
        code = None
        for t in title_vals:
            if isinstance(t, str):
                code = _safra_code(t)
                if code:
                    break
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
                rr += 1
                continue
            blanks = 0
            if _norm(first).startswith("total"):
                total = rv
                break
            if _is_title_row([v for v in rv if isinstance(v, str)]) and _num(rv[1] if len(rv) > 1 else None) is None:
                break
            rows.append(rv)
            rr += 1
        improd = _read_improdutivas(ws, rr + 1, ncols, nrows) if total is not None else []
        if not rows and total is None:
            warnings.append(f"{where}: bloco sem dados; ignorado.")
        else:
            blocks.append({"code": code, "cols": cols, "rows": rows, "total": total,
                           "title": title_vals, "where": where, "improd": improd})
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


def _safra_order(code: str, ini: date | None) -> int:
    m = re.match(r"^(\d{2})/\d{2}$", code)
    if m:
        return int(m.group(1))
    return (ini.year - 2000) if ini else 0


def _build_safra(block: dict[str, Any], warnings: list[str]) -> dict[str, Any] | None:
    cols, rows, total, where = block["cols"], block["rows"], block["total"], block["where"]
    missing = [f for f in ("rendimento", "area") if f not in cols]
    if missing:
        warnings.append(f"{where}: colunas obrigatórias não encontradas ({', '.join(missing)}); bloco ignorado.")
        return None

    scale = {}
    for f in ("ef_geral", "ef_motor", "sem_apont", "parado"):
        scale[f] = _scale_pct([_get(r, cols, f) for r in rows] + [_get(total, cols, f)])

    def pct(row, f):
        v = _get(row, cols, f)
        return None if v is None else v * scale[f]

    origem = {"planilha": 0, "calculado": 0}

    def parada(row, ef_motor_pct):
        informed = pct(row, "parado")
        if informed is not None:
            origem["planilha"] += 1
            return informed
        calc = motor_ligado_parado(_get(row, cols, "tempo"), _get(row, cols, "tempo_efetivo"),
                                   ef_motor_pct, _get(row, cols, "hora_parada"))
        if calc is not None:
            origem["calculado"] += 1
        return calc

    equip = []
    for r in rows:
        area, rend = _get(r, cols, "area"), _get(r, cols, "rendimento")
        if area is None and rend is None:
            continue
        efm = pct(r, "ef_motor")
        equip.append({
            "eq": str(r[0]).strip(), "area": area or 0.0, "rend": rend or 0.0,
            "ef_motor": efm, "ef_geral": pct(r, "ef_geral"),
            "consumo": _get(r, cols, "consumo"), "vel": _get(r, cols, "vel"),
            "rpm": _get(r, cols, "rpm"), "parada": parada(r, efm),
        })
    equip.sort(key=lambda e: -e["area"])

    if total is not None:
        efm_t = pct(total, "ef_motor")
        res = {
            "area": _get(total, cols, "area"), "rendimento": _get(total, cols, "rendimento"),
            "ef_geral": pct(total, "ef_geral"), "ef_motor": efm_t,
            "consumo": _get(total, cols, "consumo"), "vel": _get(total, cols, "vel"),
            "sem_apont": pct(total, "sem_apont"), "parada": parada(total, efm_t),
        }
    else:
        warnings.append(f"{where}: linha 'Total' ausente; indicadores calculados a partir dos equipamentos.")
        sc = lambda f, v: None if v is None else v * scale[f]  # noqa: E731
        efm_t = sc("ef_motor", _weighted(rows, cols, "ef_motor", "tempo"))
        res = {
            "area": sum(e["area"] for e in equip),
            "rendimento": _weighted(rows, cols, "rendimento", "tempo_efetivo"),
            "ef_geral": sc("ef_geral", _weighted(rows, cols, "ef_geral", "tempo")),
            "ef_motor": efm_t,
            "consumo": _weighted(rows, cols, "consumo", "area"),
            "vel": _weighted(rows, cols, "vel", "tempo_efetivo"),
            "sem_apont": sc("sem_apont", _weighted(rows, cols, "sem_apont", "tempo")),
            "parada": None,
        }
        # parada do total: média ponderada pelo tempo dos equipamentos
        num = den = 0.0
        for e, r in zip(equip, rows):
            t = _get(r, cols, "tempo")
            if e["parada"] is not None and t:
                num += e["parada"] * t
                den += t
        res["parada"] = num / den if den else None
    if res["area"] is None:
        res["area"] = sum(e["area"] for e in equip)
    if res["rendimento"] is None:
        warnings.append(f"{where}: rendimento total não encontrado; bloco ignorado.")
        return None

    ini, fim, dias = _parse_period(block["title"], where, warnings)
    res["inicio"] = ini.strftime("%d/%m/%Y") if ini else None
    res["fim"] = fim.strftime("%d/%m/%Y") if fim else None
    res["dias"] = dias
    code = block["code"]
    if code is None:
        code = f"{ini:%m/%y}-{fim:%m/%y}" if ini and fim else "s/d"
        warnings.append(f"{where}: safra não identificada no título; usado o rótulo '{code}'.")
    return {
        "code": code, "resumo": res, "equip": equip, "improdutivas": block["improd"],
        "parada_origem": "planilha" if origem["planilha"] else ("calculado" if origem["calculado"] else None),
        "ord": _safra_order(code, ini),
    }


# --------------------------------------------------------------- API pública
def parse_workbook(path_or_file, label: str = "") -> dict[str, Any]:
    """Lê UM Excel e devolve {'ops': {key: {...}}, 'order': [...], 'warnings': [...]}.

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
        titles = [str(v) for b in blocks for v in b["title"] if isinstance(v, str)]
        info = classify_sheet(ws.title, titles)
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
            code = built.pop("code")
            if code in safras:
                warnings.append(f"{b['where']}: safra {code} repetida na aba; mantida a primeira ocorrência.")
                continue
            safras[code] = built
        if safras:
            ops[key] = {**info, "sheet": ws.title, "safras": safras}
        else:
            warnings.append(f"Aba '{ws.title}': nenhum bloco utilizável.")

    if not ops:
        raise ValueError(
            "Nenhuma operação reconhecida na planilha. Cada aba precisa ter um cabeçalho iniciado por "
            "'Equipamento', uma linha 'Total' e a safra identificada no título (ex.: 'SAFRA 2025-2026' ou '25/26')."
        )
    if label:
        warnings = [f"[{label}] {w}" for w in warnings]
    order = [k for k in CANONICAL_ORDER if k in ops] + [k for k in ops if k not in CANONICAL_ORDER]
    return {"ops": ops, "order": order, "warnings": warnings}


def parse_workbooks(files: list[tuple[str, Any]]) -> dict[str, Any]:
    """Lê VÁRIOS Excels e junta tudo num único conjunto de dados.

    files: lista de (nome_do_arquivo, arquivo_ou_bytesio).
    Operações com a mesma chave em arquivos diferentes são unidas (safras somadas);
    safra repetida para a mesma operação: mantém a primeira e avisa.
    """
    if not files:
        raise ValueError("Nenhuma planilha enviada.")
    multi = len(files) > 1
    merged: dict[str, dict[str, Any]] = {}
    warnings: list[str] = []
    erros: list[str] = []
    for name, fobj in files:
        try:
            p = parse_workbook(fobj, label=name if multi else "")
        except ValueError as e:
            if not multi:
                raise
            erros.append(f"{name}: {e}")
            continue
        warnings += p["warnings"]
        for key in p["order"]:
            op = p["ops"][key]
            if key not in merged:
                merged[key] = {**op, "arquivos": [name]}
                continue
            tgt = merged[key]
            tgt["arquivos"].append(name)
            for code, s in op["safras"].items():
                if code in tgt["safras"]:
                    warnings.append(f"[{name}] {op['nome']}: safra {code} já veio de outro arquivo; mantida a primeira.")
                else:
                    tgt["safras"][code] = s
    if not merged:
        raise ValueError("Nenhuma operação reconhecida nos arquivos enviados. " + " | ".join(erros))
    warnings += [f"Arquivo ignorado - {e}" for e in erros]
    order = [k for k in CANONICAL_ORDER if k in merged] + [k for k in merged if k not in CANONICAL_ORDER]
    return {"ops": merged, "order": order, "warnings": warnings}
