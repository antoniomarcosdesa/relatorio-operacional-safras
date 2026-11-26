"""Tabela FIXA de benchmark da região Nordeste (NE).

Regra do projeto: o benchmark NUNCA vem da planilha enviada pelo usuário.
Os valores abaixo são a referência oficial; (bench = médio, top5 = Top 5).
Valores de Eficiência Geral conferem com as abas de cálculo da planilha da Aliança.
"""

BENCHMARK_NE = {
    "plantio_soja": {
        "bench": {"rendimento": 6.0, "ef_motor": 48.4, "ef_geral": 38.8, "consumo": 5.05, "parada": 33.7},
        "top5": {"rendimento": 10.0, "ef_motor": 60.11, "ef_geral": 56.1, "consumo": 3.73, "parada": 20.0},
    },
    "plantio_milho": {
        "bench": {"rendimento": 6.4, "ef_motor": 47.9, "ef_geral": 37.8, "consumo": 4.95, "parada": 33.5},
        "top5": {"rendimento": 10.3, "ef_motor": 63.3, "ef_geral": 66.8, "consumo": 3.41, "parada": 18.2},
    },
    "colheita_soja": {
        "bench": {"rendimento": 3.6, "ef_motor": 55.9, "ef_geral": 40.5, "consumo": 11.83, "parada": 16.3},
        "top5": {"rendimento": 5.13, "ef_motor": 68.7, "ef_geral": 55.1, "consumo": 8.88, "parada": 8.4},
    },
    "colheita_milho": {
        "bench": {"rendimento": 3.8, "ef_motor": 60.44, "ef_geral": 48.9, "consumo": 10.66, "parada": 15.7},
        "top5": {"rendimento": 4.85, "ef_motor": 70.54, "ef_geral": 61.2, "consumo": 8.70, "parada": 7.9},
    },
    "pulverizacao": {
        "bench": {"rendimento": 22.5, "ef_motor": 45.88, "ef_geral": 34.0, "consumo": 0.58, "parada": 30.3},
        "top5": {"rendimento": 36.3, "ef_motor": 63.08, "ef_geral": 58.9, "consumo": 0.42, "parada": 18.9},
    },
    "solidos": {  # KCl, nitrogenado, NPK, adubação a lanço em geral
        "bench": {"rendimento": 22.3, "ef_motor": 51.1, "ef_geral": 37.6, "consumo": 0.67, "parada": 25.9},
        "top5": {"rendimento": 29.8, "ef_motor": 55.5, "ef_geral": 45.1, "consumo": 0.52, "parada": 18.3},
    },
}

CHM_PADRAO = 400   # custo hora-máquina padrão (R$/h) — editável no dashboard
DIESEL_PADRAO = 7  # R$/L — editável no dashboard
