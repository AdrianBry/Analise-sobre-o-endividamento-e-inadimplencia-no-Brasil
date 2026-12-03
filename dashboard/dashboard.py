# -*- coding: utf-8 -*-
"""
DASHBOARD INTERATIVO — INADIMPLÊNCIA BRASILEIRA

Execução:
    python -m streamlit run dashboard/dashboard.py

Arquivos de entrada:
    dataset/base_inadimplencia.xlsx
    dataset/indicadores_bcb.xlsx

Funcionalidades:
    - Inadimplência por estado e região;
    - Indicadores socioeconômicos;
    - Evolução histórica;
    - Comparação entre períodos;
    - Indicadores nacionais do Banco Central;
    - Comparação entre indicadores do BCB e média simples das 27 UFs;
    - Correlações exploratórias;
    - Exportação dos dados filtrados em CSV.

Observação metodológica:
    A média das 27 UFs é uma média aritmética simples.
    Não representa a taxa nacional oficial ponderada pela população
    ou pelo volume de crédito.
"""

from pathlib import Path
from io import BytesIO
import unicodedata
import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st


# =============================================================================
# 1. CONFIGURAÇÕES GERAIS
# =============================================================================

# Pasta onde está o arquivo dashboard_inadimplencia.py
PASTA_PROJETO = Path(__file__).resolve().parent

# Diretório principal do projeto
PASTA_RAIZ = PASTA_PROJETO.parent

# Localização das bases de dados.
# O repositório pode conter nomes de pastas com acentos/espaços (ex.: "Análise PEIC")
# ou sem acentos/com underscores (ex.: "Analise_PEIC"). Em Linux, esses nomes
# são diferentes; por isso localizamos as pastas normalizando os nomes.
def _normalizar_nome_caminho(nome: str) -> str:
    nome = unicodedata.normalize("NFKD", str(nome))
    nome = "".join(caractere for caractere in nome if not unicodedata.combining(caractere))
    return "".join(caractere.lower() for caractere in nome if caractere.isalnum())


def _localizar_pasta(pasta_pai: Path, nomes_aceitos: tuple[str, ...]) -> Path:
    nomes_normalizados = {_normalizar_nome_caminho(nome) for nome in nomes_aceitos}
    if pasta_pai.exists():
        for candidata in pasta_pai.iterdir():
            if candidata.is_dir() and _normalizar_nome_caminho(candidata.name) in nomes_normalizados:
                return candidata
    # Retorna o caminho convencional para que a mensagem de erro seja clara.
    return pasta_pai / nomes_aceitos[0]


PASTA_INADIMPLENCIA = _localizar_pasta(
    PASTA_RAIZ, ("Análise Inadimplência", "Analise_Inadimplencia")
)
PASTA_PEIC = _localizar_pasta(
    PASTA_RAIZ, ("Análise PEIC", "Analise_PEIC")
)
PASTA_DATASET = PASTA_INADIMPLENCIA / "dataset"

# Arquivos de entrada
ARQ_BASE = PASTA_DATASET / "base_inadimplencia.xlsx"
ARQ_BCB = PASTA_DATASET / "indicadores_bcb.xlsx"
ARQ_PEIC_CANDIDATOS = [
    PASTA_PEIC / "Resultados_Excel" / "Resultados_PEIC.xlsx",
    PASTA_PEIC / "Resultados_Excel" / "Resultados PEIC.xlsx",
    PASTA_DATASET / "Resultados_PEIC.xlsx",
    PASTA_DATASET / "Resultados PEIC.xlsx",
]
ARQ_PEIC = next(
    (arquivo for arquivo in ARQ_PEIC_CANDIDATOS if arquivo.is_file()),
    ARQ_PEIC_CANDIDATOS[0],
)

AZUL = "#17365D"
AZUL_ESCURO = "#064B52"
VERDE = "#159A9C"
LARANJA = "#F15A24"
CINZA = "#5B6573"
VERMELHO = "#C0392B"
