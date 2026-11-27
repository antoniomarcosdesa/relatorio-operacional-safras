# Relatórios Operacionais (Streamlit)

Site com senha que gera relatórios HTML a partir de planilhas Excel.

## Relatórios
1. **Dashboard de operações / safras** — um ou vários .xlsx; compara safras, compara só com o benchmark Nordeste (fixo) ou não compara. Inclui tempos improdutivos (gargalos), oportunidades vs Top 5 e Motor Ligado Parado (usa o valor da planilha; se faltar, calcula `[(Hora Parada − (Tempo − Tempo Efetivo ÷ Ef. Motor)) ÷ (Tempo Efetivo ÷ Ef. Motor)] × 100`).
2. **Parametrização de RPM (antes x depois)** — compara equipamentos/processos entre períodos declarados na planilha (`Meta RPM`, `Antes`, `Depois` ou coluna Período). Usa Chart.js via CDN (precisa de internet ao abrir o HTML).

**Dados brutos diários** (Processo / Equipamento / Data): o site detecta o formato e pede uma *data limite*; os indicadores são recalculados por equipamento em **Antes x Depois**. Vários arquivos são unidos.

Cada aba do site tem botão para baixar uma planilha-modelo.

## Deploy (GitHub + Streamlit Community Cloud)
1. Suba esta pasta para um repositório GitHub (sem `.streamlit/secrets.toml`).
2. share.streamlit.io → New app → repositório, branch, arquivo `app.py`.
3. Settings → Secrets: `APP_PASSWORD = "sua-senha"`.

## Local
```
pip install -r requirements.txt
APP_PASSWORD=teste streamlit run app.py
python -m pytest tests
```
Arquivos enviados são processados em memória e não são armazenados.
