"""Gerador de relatórios HTML de operações agrícolas (Solinftec) — Streamlit.

Dois relatórios:
  1) Dashboard de operações/safras: um ou vários Excels; compara safras e/ou benchmark Nordeste, ou só mostra
     os dados do período; inclui tempos improdutivos (gargalos) e Motor Ligado Parado.
  2) Parametrização de RPM: comparativo "Antes" x "Depois" por equipamento/processo.

Segredo (Streamlit Cloud > Settings > Secrets):  APP_PASSWORD = "sua-senha"
Local: variável de ambiente APP_PASSWORD ou .streamlit/secrets.toml.
Os arquivos enviados são processados em memória e não são armazenados.
"""
from __future__ import annotations

import hmac
import io
import os
import re
import time
import unicodedata
from datetime import date, datetime

import streamlit as st

from generator import build_dashboard, build_parametrizacao, parse_parametrizacao, parse_workbooks
from generator.benchmarks import CHM_PADRAO, DIESEL_PADRAO
from generator.bruto import eh_bruto, parse_bruto
from generator.modelos import modelo_operacoes, modelo_parametrizacao

st.set_page_config(page_title="Relatórios Operacionais", page_icon="🌾", layout="centered")
MAX_TENTATIVAS, BLOQUEIO_S = 5, 300


def _senha_correta() -> str:
    try:
        pw = st.secrets["APP_PASSWORD"]
    except Exception:  # noqa: BLE001
        pw = os.environ.get("APP_PASSWORD", "")
    return str(pw)


def _tela_login() -> None:
    st.title("Relatórios Operacionais")
    esperada = _senha_correta()
    if not esperada:
        st.error("Senha de acesso não configurada no servidor (secret APP_PASSWORD).")
        st.stop()
    st.session_state.setdefault("falhas", [])
    agora = time.time()
    st.session_state["falhas"] = [t for t in st.session_state["falhas"] if agora - t < BLOQUEIO_S]
    bloqueado = len(st.session_state["falhas"]) >= MAX_TENTATIVAS
    with st.form("login"):
        senha = st.text_input("Senha", type="password")
        ok = st.form_submit_button("Entrar", disabled=bloqueado)
    if bloqueado:
        st.error("Muitas tentativas. Aguarde alguns minutos e tente de novo.")
    elif ok:
        if hmac.compare_digest(senha.encode(), esperada.encode()):
            st.session_state["auth"] = True
            st.session_state["falhas"] = []
            st.rerun()
        st.session_state["falhas"].append(time.time())
        time.sleep(1)
        st.error("Senha incorreta.")
    st.stop()


def _slug(s: str) -> str:
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"[^a-zA-Z0-9]+", "_", s).strip("_").lower() or "relatorio"


def _fazenda_do_arquivo(nome: str) -> str:
    stem = re.sub(r"\.[^.]+$", "", nome or "")
    stem = re.split(r"\s+-\s+", stem)[0]
    return stem.replace("_", " ").strip()[:80]


def _arquivos(lista) -> list[tuple[str, io.BytesIO]]:
    return [(a.name, io.BytesIO(a.getvalue())) for a in lista]


def _mostrar_resultado(chave: str, rotulo_download: str, previa: bool) -> None:
    res = st.session_state.get(chave)
    if not res:
        return
    st.success(res["resumo"])
    for a in res["avisos"]:
        st.warning(a)
    st.download_button(rotulo_download, data=res["html"].encode("utf-8"), file_name=res["arquivo"],
                       mime="text/html", key=f"dl_{chave}")
    if previa:
        st.components.v1.html(res["html"], height=900, scrolling=True)


# ----------------------------------------------------------------- aba 1
def _aba_operacoes() -> None:
    st.caption("Envie uma ou mais planilhas de operações (os dados podem estar divididos em vários arquivos). "
               "O relatório se adapta ao que existir: várias safras, uma safra só, só benchmark ou sem comparação.")
    arqs = st.file_uploader("Planilhas Excel (.xlsx)", type=["xlsx", "xlsm"], accept_multiple_files=True, key="up_ops")
    padrao = _fazenda_do_arquivo(arqs[0].name) if arqs else ""
    fazenda = st.text_input("Nome da fazenda / cliente", value=padrao, max_chars=80,
                            key=f"faz_{padrao}", placeholder="Se vazio, usa o nome do primeiro arquivo")
    c1, c2 = st.columns(2)
    comp_safras = c1.checkbox("Comparar safras (quando houver mais de uma)", value=True,
                              help="Desmarcado: usa só a safra mais recente de cada operação.")
    comp_bench = c2.checkbox("Comparar com benchmark Nordeste", value=True,
                             help="Desmarcado: mostra só os dados operacionais, sem oportunidades vs Top 5.")
    bruto = bool(arqs) and any(eh_bruto(io.BytesIO(a.getvalue())) for a in arqs)
    usar_corte, corte = False, date.today()
    if bruto:
        st.info("Dados brutos diários detectados (Processo / Equipamento / Data). Informe a data limite para "
                "comparar **Antes x Depois**, ou deixe desmarcado para consolidar o período inteiro.")
        usar_corte = st.checkbox("Comparar Antes x Depois com data limite", value=True, key="corte_ops")
        corte = st.date_input("Início do 'Depois' (data limite)", value=date.today(), format="DD/MM/YYYY",
                              key="dt_ops", disabled=not usar_corte)
    c3, c4 = st.columns(2)
    chm = c3.number_input("Custo hora-máquina (R$/h)", min_value=1.0, value=float(CHM_PADRAO), step=10.0)
    diesel = c4.number_input("Diesel (R$/L)", min_value=0.1, value=float(DIESEL_PADRAO), step=0.1)
    previa = st.checkbox("Mostrar pré-visualização abaixo", value=False, key="prev_ops")
    with st.expander("Como organizar a planilha"):
        st.markdown(
            "- Uma aba por operação. Cada bloco tem cabeçalho começando por **Equipamento** e uma linha **Total**.\n"
            "- Safra no título do bloco (**SAFRA 2025-2026** ou **25/26**) e período (**início/fim** ou **PERIODO: dd/mm/aaaa A dd/mm/aaaa**).\n"
            "- Tempos improdutivos (opcional): tabela *Operação Improdutivas/auxiliar* abaixo do Total.\n"
            "- **Motor Ligado Parado**: usado da planilha quando numérico; se ausente, é calculado por "
            "`[(Hora Parada − (Tempo − Tempo Efetivo ÷ Ef. Motor)) ÷ (Tempo Efetivo ÷ Ef. Motor)] × 100`.\n"
            "- Escreva *sem benchmark* no título de operações sem referência, ou *usar plantio milho como benchmark* para emprestar uma.\n"
            "- Abas iniciadas por `calculos` são ignoradas. O benchmark Nordeste é fixo e nunca lido da planilha."
        )
    st.download_button("📄 Baixar planilha-modelo", data=modelo_operacoes(), file_name="modelo_operacoes.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="modelo_ops")

    if st.button("Gerar dashboard", type="primary", disabled=not arqs, key="go_ops"):
        nome = fazenda.strip() or padrao or "Fazenda"
        try:
            with st.spinner("Lendo as planilhas e gerando o dashboard..."):
                if bruto:
                    parsed = parse_bruto(_arquivos(arqs), corte) if usar_corte else None
                    if parsed is None:
                        parsed = parse_bruto(_arquivos(arqs), date(2100, 1, 1), _unico=True)
                else:
                    parsed = parse_workbooks(_arquivos(arqs))
                html, avisos = build_dashboard(parsed, nome, chm, diesel, comp_safras, comp_bench)
            st.session_state["res_ops"] = {
                "html": html, "avisos": avisos, "arquivo": f"dashboard_{_slug(nome)}_{datetime.now():%Y%m%d}.html",
                "resumo": f"Dashboard gerado com {len(parsed['order'])} operações a partir de {len(arqs)} arquivo(s).",
            }
        except ValueError as e:
            st.session_state.pop("res_ops", None)
            st.error(str(e))
        except Exception:  # noqa: BLE001
            st.session_state.pop("res_ops", None)
            st.error("Erro inesperado ao processar as planilhas. Confira o formato dos arquivos.")
    _mostrar_resultado("res_ops", "⬇️ Baixar dashboard (HTML)", previa)


# ----------------------------------------------------------------- aba 2
def _aba_parametrizacao() -> None:
    st.caption("Comparativo de parâmetros operacionais (RPM, velocidade, consumo, rendimento) entre dois períodos — "
               "'Antes' e 'Depois' da parametrização — por equipamento e processo.")
    arqs = st.file_uploader("Planilhas Excel (.xlsx) com os dados diários", type=["xlsx", "xlsm"],
                            accept_multiple_files=True, key="up_par")
    titulo = st.text_input("Título do relatório (opcional)", max_chars=120, key="tit_par",
                           placeholder="Ex.: Pulverizadores PV-01 e PV-02")
    c1, c2 = st.columns(2)
    meta = c1.number_input("Meta de RPM (0 = usar a da planilha)", min_value=0.0, value=0.0, step=50.0, key="meta_par")
    usar_corte = c2.checkbox("Informar aqui o início do período 'Depois'", value=False, key="corte_par",
                             help="Use se a planilha não tiver coluna Período nem períodos declarados.")
    corte = c2.date_input("Início do 'Depois'", value=date.today(), format="DD/MM/YYYY", key="dt_par",
                          disabled=not usar_corte)
    previa = st.checkbox("Mostrar pré-visualização abaixo", value=False, key="prev_par")
    with st.expander("Como organizar a planilha"):
        st.markdown(
            "- Uma tabela com as colunas **Equipamento, Data, Horas, RPM** (obrigatórias) e, de preferência, "
            "**Processo, Estado** (Efetivo/Deslocamento/Parado), **Velocidade (km/h), Consumo (l/h), Litros, Área (ha)**.\n"
            "- Os períodos são anunciados na planilha: linhas **Meta RPM | 2100**, **Antes | início | fim** e "
            "**Depois | início | fim** (em qualquer aba, ou numa aba *Parâmetros*), ou numa coluna **Período** (Antes/Depois).\n"
            "- Vários arquivos são somados num só relatório."
        )
    st.download_button("📄 Baixar planilha-modelo", data=modelo_parametrizacao(), file_name="modelo_parametrizacao.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="modelo_par")

    if st.button("Gerar relatório de parametrização", type="primary", disabled=not arqs, key="go_par"):
        try:
            with st.spinner("Lendo as planilhas e gerando o relatório..."):
                parsed = parse_parametrizacao(_arquivos(arqs), meta_rpm=meta or None,
                                              depois_inicio=corte if usar_corte else None)
                html, avisos = build_parametrizacao(parsed, titulo)
            nome = titulo or "parametrizacao"
            st.session_state["res_par"] = {
                "html": html, "avisos": avisos, "arquivo": f"parametrizacao_rpm_{_slug(nome)}_{datetime.now():%Y%m%d}.html",
                "resumo": f"Relatório gerado com {len(parsed['rows'])} linhas de dados.",
            }
        except ValueError as e:
            st.session_state.pop("res_par", None)
            st.error(str(e))
        except Exception:  # noqa: BLE001
            st.session_state.pop("res_par", None)
            st.error("Erro inesperado ao processar as planilhas. Confira o formato dos arquivos.")
    _mostrar_resultado("res_par", "⬇️ Baixar relatório (HTML)", previa)


def _painel() -> None:
    topo = st.columns([4, 1])
    topo[0].title("Relatórios Operacionais")
    if topo[1].button("Sair"):
        st.session_state.clear()
        st.rerun()
    st.caption("Os arquivos enviados são processados em memória e não são armazenados.")
    t1, t2 = st.tabs(["📊 Dashboard de operações / safras", "⚙️ Parametrização de RPM (antes x depois)"])
    with t1:
        _aba_operacoes()
    with t2:
        _aba_parametrizacao()


if not st.session_state.get("auth"):
    _tela_login()
_painel()
