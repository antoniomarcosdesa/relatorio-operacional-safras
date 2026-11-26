# Dashboards de Safra — Solinftec (Streamlit)

App com senha: você envia a planilha Excel das safras e baixa o dashboard executivo em HTML
(resumo geral, abas por operação, ganhos financeiros, oportunidade vs Top 5, equipamentos com RPM, aba de Metas, modo claro/escuro e apresentação).
O Excel é processado em memória e **não é armazenado**.

## Colocar no ar (GitHub + Streamlit Community Cloud)
1. Crie um repositório no GitHub (sugestão: `dashboards-safra`) e envie TODO o conteúdo desta pasta (mantenha as pastas `generator/`, `templates/` e `.streamlit/`).
2. Em https://share.streamlit.io: **Create app** > escolha o repositório > branch `main` > Main file path: `app.py`.
3. Antes de abrir: **Advanced settings > Secrets** e cole:
   ```toml
   APP_PASSWORD = "sua-senha-forte"
   ```
4. Deploy. Para trocar a senha depois: App > Settings > Secrets.
Qualquer `git push` no repositório atualiza o app sozinho.

## Rodar no seu computador
```bash
pip install -r requirements.txt
export APP_PASSWORD="sua-senha"      # Windows (cmd): set APP_PASSWORD=sua-senha
streamlit run app.py
python -m pytest -q tests            # testes
```

## Formato esperado da planilha
- Uma aba por operação (Plantio de Soja, Plantio de Milho, Colheita de Soja/Milho, Pulverização, KCl, Nitrogenado...). Nomes fora desses viram abas próprias **sem benchmark**.
- Em cada aba, um bloco por safra: título com `SAFRA 2025-2026` e `PERIODO: dd/mm/aaaa A dd/mm/aaaa`, cabeçalho iniciando em `Equipamento`, linhas dos equipamentos e linha `Total`.
- Colunas são localizadas pelo nome (Rendimento Real, Eficiência Geral, Eficiência de Motor, Sem Apontamento, Velocidade, RPM, Consumo, Área Operacional...).
- Abas começando com `calculos` são ignoradas.

## Regras embutidas
- **Benchmark Nordeste fixo** em `generator/benchmarks.py` (nunca lido da planilha).
- Cálculo financeiro: soma das transições consecutivas entre safras; oportunidade vs Top 5 usa a safra mais recente.
- Percentuais em fração (0,49) ou em % (49) são detectados automaticamente.
- Datas de período inconsistentes são corrigidas e listadas como aviso no dashboard.

## Estrutura
```
app.py                              interface Streamlit (senha, upload, download)
generator/parser.py                 lê o Excel
generator/builder.py                monta o HTML a partir do molde
generator/benchmarks.py             benchmark NE fixo
templates/dashboard_template.html   molde do dashboard (baseado no Aliança)
.streamlit/config.toml              tema escuro e limite de upload
tests/                              testes automatizados
```
