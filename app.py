"""Gerador de dashboards de safra (Solinftec) — versão Streamlit.

Fluxo: senha -> envia o Excel das safras -> gera o dashboard HTML -> baixa.
O Excel é processado em memória e não é armazenado.

Segredo (Streamlit Cloud > Settings > Secrets):  APP_PASSWORD = "sua-senha"
Local: variável de ambiente APP_PASSWORD ou arquivo .streamlit/secrets.toml
"""
from __future__ import annotations

import hmac
import io
import os
import re
import time
import unicodedata
from datetime import datetime

import streamlit as st

from generator import build_dashboard, parse_workbook
from generator.benchmarks import CHM_PADRAO, DIESEL_PADRAO

st.set_page_config(page_title="Dashboards de Safra", page_icon="🌾", layout="centered")

MAX_TENTATIVAS, BLOQUEIO_S = 5, 300


def _senha_correta() -> str:
    try:
        pw = st.secrets["APP_PASSWORD"]
    except Exception:  # noqa: BLE001
        pw = os.environ.get("APP_PASSWORD", "")
    return str(pw)


def _tela_login() -> None:
    st.title("Dashboards de Safra")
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
    return re.sub(r"[^a-zA-Z0-9]+", "_", s).strip("_").lower() or "fazenda"


def _fazenda_do_arquivo(nome: str) -> str:
    stem = re.sub(r"\.[^.]+$", "", nome or "")
    stem = re.split(r"\s+-\s+", stem)[0]
    return stem.replace("_", " ").strip()[:80]


def _painel() -> None:
    topo = st.columns([4, 1])
    topo[0].title("Dashboards de Safra")
    if topo[1].button("Sair"):
        st.session_state.clear()
        st.rerun()
    st.caption("Envie a planilha Excel de apontamentos das safras e baixe o dashboard executivo em HTML. "
               "O arquivo enviado não é armazenado.")

    arq = st.file_uploader("Planilha Excel das safras (.xlsx)", type=["xlsx", "xlsm"])
    padrao = _fazenda_do_arquivo(arq.name) if arq else ""
    fazenda = st.text_input("Nome da fazenda / cliente", value=padrao, max_chars=80,
                            key=f"fazenda_{padrao}", placeholder="Se vazio, usa o nome do arquivo")
    c1, c2 = st.columns(2)
    chm = c1.number_input("Custo hora-máquina (R$/h)", min_value=1.0, value=float(CHM_PADRAO), step=10.0)
    diesel = c2.number_input("Diesel (R$/L)", min_value=0.1, value=float(DIESEL_PADRAO), step=0.1)
    st.caption("Valores iniciais dos cálculos financeiros; podem ser alterados depois dentro do dashboard.")
    previa = st.checkbox("Mostrar pré-visualização abaixo", value=False)

    with st.expander("Como a planilha deve estar organizada"):
        st.markdown(
            "- Uma aba por operação (Plantio de Soja, Colheita de Milho, Pulverização, KCl...).\n"
            "- Em cada aba, um bloco por safra: título com **SAFRA AAAA-AAAA** e **PERIODO: dd/mm/aaaa A dd/mm/aaaa**, "
            "cabeçalho começando por **Equipamento** e uma linha **Total**.\n"
            "- Abas iniciadas por `calculos` são ignoradas. O benchmark Nordeste é fixo e não é lido da planilha."
        )

    if st.button("Gerar dashboard", type="primary", disabled=arq is None):
        nome_fazenda = fazenda.strip() or padrao or "Fazenda"
        try:
            with st.spinner("Lendo a planilha e gerando o dashboard..."):
                parsed = parse_workbook(io.BytesIO(arq.getvalue()))
                html, avisos = build_dashboard(parsed, nome_fazenda, chm, diesel)
            st.session_state["resultado"] = {
                "html": html, "avisos": avisos, "ops": parsed["order"],
                "arquivo": f"dashboard_{_slug(nome_fazenda)}_{datetime.now():%Y%m%d}.html",
            }
        except ValueError as e:
            st.session_state.pop("resultado", None)
            st.error(str(e))
        except Exception:  # noqa: BLE001
            st.session_state.pop("resultado", None)
            st.error("Erro inesperado ao processar a planilha. Confira o formato do arquivo.")

    res = st.session_state.get("resultado")
    if res:
        st.success(f"Dashboard gerado com {len(res['ops'])} operações.")
        for a in res["avisos"]:
            st.warning(a)
        st.download_button("⬇️ Baixar dashboard (HTML)", data=res["html"].encode("utf-8"),
                           file_name=res["arquivo"], mime="text/html")
        if previa:
            st.components.v1.html(res["html"], height=900, scrolling=True)


if not st.session_state.get("auth"):
    _tela_login()
_painel()
