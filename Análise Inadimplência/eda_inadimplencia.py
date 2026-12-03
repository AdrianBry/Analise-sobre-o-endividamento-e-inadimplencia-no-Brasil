# -*- coding: utf-8 -*-
"""
ANÁLISE EXPLORATÓRIA DE DADOS (EDA) — INADIMPLÊNCIA BRASILEIRA

Objetivo:
    Tratar as bases estaduais e do Banco Central, produzir estatísticas
    descritivas, rankings, análises temporais, regionais e correlações,
    além de gerar gráficos, uma planilha Excel e um relatório TXT.

Como executar:
    python eda_inadimplencia.py

AArquivos de entrada:
    dataset/base_inadimplencia.xlsx
    dataset/indicadores_bcb.xlsx

Arquivos gerados:
    Resultados_Excel/Resultados_EDA.xlsx
    Relatorios_TXT/Relatorio_EDA.txt
    Graficos_EDA/

Dependências:
    pandas, numpy, matplotlib e openpyxl.

Nota metodológica:
    A média das taxas das 27 UFs é uma média simples, não ponderada pela
    população. Portanto, não deve ser interpretada como a taxa nacional
    oficial. Os indicadores do BCB utilizados são nacionais.
"""

from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd


# =============================================================================
# 1. CONFIGURAÇÕES
# =============================================================================

PASTA_PROJETO = Path(__file__).resolve().parent

# Pastas do projeto
PASTA_DATASET = PASTA_PROJETO / "dataset"
PASTA_RELATORIOS = PASTA_PROJETO / "Relatorios_TXT"
PASTA_RESULTADOS = PASTA_PROJETO / "Resultados_Excel"
PASTA_GRAFICOS = PASTA_PROJETO / "Graficos_EDA"

# Criação automática das pastas, caso não existam
PASTA_DATASET.mkdir(parents=True, exist_ok=True)
PASTA_RELATORIOS.mkdir(parents=True, exist_ok=True)
PASTA_RESULTADOS.mkdir(parents=True, exist_ok=True)
PASTA_GRAFICOS.mkdir(parents=True, exist_ok=True)

# Arquivos de entrada
ARQUIVO_BASE = PASTA_DATASET / "base_inadimplencia.xlsx"
ARQUIVO_BCB = PASTA_DATASET / "indicadores_bcb.xlsx"

# Arquivos de saída
ARQUIVO_EXCEL = PASTA_RESULTADOS / "Resultados_EDA.xlsx"
ARQUIVO_RELATORIO = PASTA_RELATORIOS / "Relatorio_EDA.txt"

ANO_INICIAL = 2016
ANO_FINAL = 2025

CORES = {
    "azul": "#17365D",
    "verde": "#159A9C",
    "laranja": "#F15A24",
    "vermelho": "#C0392B",
    "cinza": "#777777",
}

REGIOES = {
    "Acre": "Norte",
    "Amapá": "Norte",
    "Amazonas": "Norte",
    "Pará": "Norte",
    "Rondônia": "Norte",
    "Roraima": "Norte",
    "Tocantins": "Norte",
    "Alagoas": "Nordeste",
    "Bahia": "Nordeste",
    "Ceará": "Nordeste",
    "Maranhão": "Nordeste",
    "Paraíba": "Nordeste",
    "Pernambuco": "Nordeste",
    "Piauí": "Nordeste",
    "Rio Grande do Norte": "Nordeste",
    "Sergipe": "Nordeste",
    "Espírito Santo": "Sudeste",
    "Minas Gerais": "Sudeste",
    "Rio de Janeiro": "Sudeste",
    "São Paulo": "Sudeste",
    "Paraná": "Sul",
    "Rio Grande do Sul": "Sul",
    "Santa Catarina": "Sul",
    "Distrito Federal": "Centro-Oeste",
    "Goiás": "Centro-Oeste",
    "Mato Grosso": "Centro-Oeste",
    "Mato Grosso do Sul": "Centro-Oeste",
}

UFS_VALIDAS = set(REGIOES)

VARIAVEIS_DESCRITIVAS = [
    "Inadimplência (%)",
    "Taxa de Desocupação",
    "Índice de Gini",
    "Rendimento médio mensal real domiciliar per capita (R$)",
    "População residente",
]

VARIAVEIS_CORRELACAO = [
    "Inadimplência (%)",
    "Taxa de Desocupação",
    "Índice de Gini",
    "Rendimento médio mensal real domiciliar per capita (R$)",
]

ORDEM_PERIODOS = [
    "Pré-pandemia",
    "Pandemia",
    "Pós-período crítico",
]

# =============================================================================
# 2. FUNÇÕES AUXILIARES
# =============================================================================

def exibir_etapa(titulo: str) -> None:
    """Exibe um título padronizado no terminal."""
    print("\n" + "=" * 72)
    print(titulo)
    print("=" * 72)


def validar_arquivo(caminho: Path) -> None:
    """Verifica a existência de um arquivo de entrada obrigatório."""
    if not caminho.exists():
        raise FileNotFoundError(
            f"Arquivo não encontrado: {caminho}\n"
            "Confira se ele está na mesma pasta deste programa."
        )


def converter_numero(valor):
    """
    Converte valores numéricos para float.

    Trata percentuais, moeda e números no padrão brasileiro
    (por exemplo, '1.234,56'). Valores inválidos viram NaN.
    """
    if pd.isna(valor):
        return np.nan

    if isinstance(valor, (int, float, np.number)):
        return float(valor)

    texto = (
        str(valor)
        .strip()
        .replace("%", "")
        .replace("R$", "")
        .replace(" ", "")
    )

    if texto in ("", "-", "nan", "None", "<NA>"):
        return np.nan

    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")

    return pd.to_numeric(texto, errors="coerce")


def classificar_periodo(ano: int) -> str:
    """Classifica o ano nos períodos históricos definidos no estudo."""
    if 2016 <= ano <= 2019:
        return "Pré-pandemia"
    if 2020 <= ano <= 2021:
        return "Pandemia"
    if 2022 <= ano <= 2025:
        return "Pós-período crítico"
    return "Fora do período"


def salvar_grafico(nome_arquivo: str) -> None:
    """Ajusta o layout, salva o gráfico e libera a memória da figura."""
    plt.tight_layout()
    plt.savefig(
        PASTA_GRAFICOS / nome_arquivo,
        dpi=160,
        bbox_inches="tight",
    )
    plt.close()


# =============================================================================
# 3. IMPORTAÇÃO E TRATAMENTO DAS BASES
# =============================================================================

def localizar_cabecalho_base(bruto: pd.DataFrame) -> int:
    """Localiza a linha de cabeçalho da base estadual."""
    for indice in range(len(bruto)):
        valores = (
            bruto.iloc[indice]
            .fillna("")
            .astype(str)
            .str.strip()
            .tolist()
        )

        if (
            "Ano" in valores
            and any("Unidade da Federação" in valor for valor in valores)
            and any("Inadimplência" in valor for valor in valores)
        ):
            return indice

    raise ValueError(
        "Não foi possível localizar o cabeçalho da base estadual. "
        "Confira os nomes das colunas na planilha."
    )


def carregar_base_estadual() -> pd.DataFrame:
    """Importa, valida e trata os registros estaduais de inadimplência."""
    exibir_etapa("1. IMPORTAÇÃO DA BASE ESTADUAL")
    validar_arquivo(ARQUIVO_BASE)

    bruto = pd.read_excel(ARQUIVO_BASE, sheet_name=0, header=None)
    linha_cabecalho = localizar_cabecalho_base(bruto)

    df = bruto.iloc[linha_cabecalho + 1:].copy()
    df.columns = (
        bruto.iloc[linha_cabecalho]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # Remove colunas sem nome ou criadas vazias na exportação.
    df = df.loc[
        :,
        (df.columns != "") & (~df.columns.str.startswith("Unnamed")),
    ].copy()

    df.columns = df.columns.astype(str).str.strip()
    df = df.rename(
        columns={"Inadimplencia (%)": "Inadimplência (%)"}
    )

    colunas_obrigatorias = [
        "Ano",
        "Unidade da Federação",
        "Inadimplência (%)",
    ]
    ausentes = [
        coluna for coluna in colunas_obrigatorias
        if coluna not in df.columns
    ]
    if ausentes:
        raise ValueError(
            f"Colunas obrigatórias ausentes na base estadual: {ausentes}\n"
            f"Colunas encontradas: {df.columns.tolist()}"
        )

    # Converte as colunas numéricas que estiverem presentes na planilha.
    colunas_numericas = [
        "Ano",
        "Taxa de Desocupação",
        "Inadimplência (%)",
        "Brasil (%)",
        "Diferença (p.p.)",
        "Índice de Gini",
        "População residente",
        "Rendimento médio mensal real domiciliar per capita (R$)",
    ]
    for coluna in colunas_numericas:
        if coluna in df.columns:
            df[coluna] = df[coluna].apply(converter_numero)

    df["Unidade da Federação"] = (
        df["Unidade da Federação"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # Mantém somente as 27 UFs e o período de análise do projeto.
    quantidade_antes = len(df)
    df = df[df["Unidade da Federação"].isin(UFS_VALIDAS)].copy()
    df = df.dropna(subset=["Ano", "Inadimplência (%)"]).copy()
    df["Ano"] = df["Ano"].astype(int)
    df = df[df["Ano"].between(ANO_INICIAL, ANO_FINAL)].copy()

    # Evita que uma UF tenha peso duplicado no mesmo ano.
    duplicadas_uf_ano = int(
        df.duplicated(["Ano", "Unidade da Federação"]).sum()
    )
    df = df.drop_duplicates(
        ["Ano", "Unidade da Federação"],
        keep="first",
    )

    df["Região"] = df["Unidade da Federação"].map(REGIOES)
    df["Período"] = df["Ano"].apply(classificar_periodo)

    df = df.sort_values(
        ["Ano", "Unidade da Federação"]
    ).reset_index(drop=True)

    print(f"Registros válidos: {len(df)}")
    print(f"Linhas descartadas no tratamento: {quantidade_antes - len(df)}")
    print(f"Duplicidades UF-ano removidas: {duplicadas_uf_ano}")
    print(f"UFs identificadas: {df['Unidade da Federação'].nunique()}")
    print(f"Anos disponíveis: {sorted(df['Ano'].unique().tolist())}")

    return df


def localizar_cabecalho_bcb(bruto: pd.DataFrame) -> int:
    """Procura o cabeçalho da planilha mensal do Banco Central."""
    for indice in range(min(30, len(bruto))):
        valores = (
            bruto.iloc[indice]
            .fillna("")
            .astype(str)
            .str.strip()
            .str.lower()
        )
        texto = " ".join(valores.tolist())

        if (
            "data" in texto
            and "comprometimento" in texto
            and "endividamento" in texto
        ):
            return indice

    raise ValueError(
        "Não foi possível identificar o cabeçalho do BCB. "
        "Verifique as primeiras linhas da planilha."
    )


def carregar_bcb() -> pd.DataFrame:
    """Importa e trata a série mensal de comprometimento e endividamento."""
    exibir_etapa("2. IMPORTAÇÃO DOS INDICADORES DO BANCO CENTRAL")
    validar_arquivo(ARQUIVO_BCB)

    bruto = pd.read_excel(ARQUIVO_BCB, sheet_name=0, header=None)
    linha_cabecalho = localizar_cabecalho_bcb(bruto)

    bcb = bruto.iloc[linha_cabecalho + 1:].copy()
    bcb.columns = (
        bruto.iloc[linha_cabecalho]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
    )

    # Remove colunas vazias e nomes duplicados.
    bcb = bcb.loc[:, bcb.columns != ""]
    bcb = bcb.loc[:, ~bcb.columns.duplicated()]
    bcb = bcb.dropna(how="all").reset_index(drop=True)
    bcb.columns = bcb.columns.astype(str).str.strip()

    coluna_data = next(
        (coluna for coluna in bcb.columns if coluna.lower() == "data"),
        None,
    )
    coluna_comprometimento = next(
        (
            coluna for coluna in bcb.columns
            if "comprometimento" in coluna.lower()
        ),
        None,
    )
    coluna_endividamento = next(
        (
            coluna for coluna in bcb.columns
            if "endividamento" in coluna.lower()
        ),
        None,
    )

    if any(
        coluna is None
        for coluna in [
            coluna_data,
            coluna_comprometimento,
            coluna_endividamento,
        ]
    ):
        raise ValueError(
            "Não foram encontradas as colunas Data, Comprometimento e "
            f"Endividamento. Colunas encontradas: {bcb.columns.tolist()}"
        )

    bcb = bcb.rename(
        columns={
            coluna_data: "Data",
            coluna_comprometimento: "Comprometimento (%)",
            coluna_endividamento: "Endividamento (%)",
        }
    )

    bcb["Data"] = pd.to_datetime(
        bcb["Data"],
        errors="coerce",
        dayfirst=True,
    )

    for coluna in ["Comprometimento (%)", "Endividamento (%)"]:
        bcb[coluna] = bcb[coluna].apply(converter_numero)

    bcb = bcb.dropna(subset=["Data"]).copy()
    bcb["Ano"] = bcb["Data"].dt.year
    bcb["Mês"] = bcb["Data"].dt.month
    bcb = bcb[
        bcb["Ano"].between(ANO_INICIAL, ANO_FINAL)
    ].copy()

    bcb = bcb.sort_values("Data").reset_index(drop=True)

    print(f"Registros mensais válidos: {len(bcb)}")
    print(f"Período disponível: {bcb['Data'].min()} a {bcb['Data'].max()}")

    return bcb


# =============================================================================
# 4. PREPARAÇÃO E COMPARAÇÃO DOS INDICADORES
# =============================================================================

def preparar_bcb_setembro(bcb: pd.DataFrame) -> pd.DataFrame:
    """Seleciona setembro de cada ano e calcula uma observação anual."""
    setembro = bcb[bcb["Mês"] == 9].copy()

    setembro = (
        setembro.groupby("Ano")[
            ["Comprometimento (%)", "Endividamento (%)"]
        ]
        .mean()
        .reset_index()
    )

    setembro["Período"] = setembro["Ano"].apply(classificar_periodo)

    return setembro.sort_values("Ano").reset_index(drop=True)


def comparar_bases(
    df: pd.DataFrame,
    bcb_setembro: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Compara a média estadual anual com os indicadores nacionais do BCB.

    A média estadual é simples, atribuindo o mesmo peso a cada UF.
    """
    anual = (
        df.groupby("Ano")["Inadimplência (%)"]
        .agg(
            Media_Estados="mean",
            Mediana="median",
            Maior_Taxa="max",
            Menor_Taxa="min",
            Quantidade_UFs="count",
        )
        .reset_index()
    )
    anual["Período"] = anual["Ano"].apply(classificar_periodo)

    comparacao = anual.merge(
        bcb_setembro,
        on=["Ano", "Período"],
        how="inner",
    ).sort_values("Ano").reset_index(drop=True)

    colunas_indicadores = [
        "Media_Estados",
        "Comprometimento (%)",
        "Endividamento (%)",
    ]

    # Variações anuais em pontos percentuais.
    for coluna in colunas_indicadores:
        comparacao[f"Variação {coluna} (p.p.)"] = (
            comparacao[coluna].diff()
        )

    # Índices relativos com base no primeiro ano disponível (normalmente 2016).
    for coluna in colunas_indicadores:
        valores_base = comparacao[coluna].dropna()

        if not valores_base.empty and valores_base.iloc[0] != 0:
            valor_inicial = valores_base.iloc[0]
            comparacao[f"Índice {coluna}"] = (
                comparacao[coluna] / valor_inicial
            ) * 100
        else:
            comparacao[f"Índice {coluna}"] = np.nan

    return anual, comparacao


# =============================================================================
# 5. CÁLCULO DAS TABELAS E INDICADORES DA EDA
# =============================================================================

def calcular_resultados(
    df: pd.DataFrame,
    bcb: pd.DataFrame,
    bcb_setembro: pd.DataFrame,
) -> dict:
    """Calcula as estatísticas, rankings, agrupamentos e correlações."""
    exibir_etapa("3. CÁLCULO DAS ANÁLISES EXPLORATÓRIAS")

    variaveis_disponiveis = [
        coluna for coluna in VARIAVEIS_DESCRITIVAS
        if coluna in df.columns
    ]
    descricao = df[variaveis_disponiveis].describe().T

    dados_ausentes = df.isna().sum().to_frame("Valores ausentes")
    dados_ausentes["Percentual ausente (%)"] = (
        dados_ausentes["Valores ausentes"] / len(df) * 100
    )

    ultimo_ano = int(df["Ano"].max())
    dados_ultimo_ano = df[df["Ano"] == ultimo_ano].copy()

    ranking_maior = dados_ultimo_ano.sort_values(
        "Inadimplência (%)",
        ascending=False,
    ).reset_index(drop=True)

    ranking_menor = dados_ultimo_ano.sort_values(
        "Inadimplência (%)",
        ascending=True,
    ).reset_index(drop=True)

    anual, comparacao = comparar_bases(df, bcb_setembro)

    # Médias anuais agrupadas nos três períodos históricos.
    periodos = (
        anual.groupby("Período")["Media_Estados"]
        .agg(
            Média="mean",
            Mediana="median",
            Mínimo="min",
            Máximo="max",
            Anos="count",
        )
        .reset_index()
    )
    periodos["Ordem"] = periodos["Período"].map(
        {nome: indice for indice, nome in enumerate(ORDEM_PERIODOS)}
    )
    periodos = (
        periodos.sort_values("Ordem")
        .drop(columns="Ordem")
        .reset_index(drop=True)
    )

    # Evolução e resumo das médias por região.
    evolucao_regional = (
        df.groupby(["Ano", "Região"])["Inadimplência (%)"]
        .mean()
        .reset_index()
    )

    ranking_regional = (
        df.groupby("Região")["Inadimplência (%)"]
        .agg(
            Média="mean",
            Mediana="median",
            Máximo="max",
            Mínimo="min",
        )
        .reset_index()
        .sort_values("Média", ascending=False)
    )

    # Correlações estaduais, usando os pares de valores disponíveis.
    colunas_correlacao = [
        coluna for coluna in VARIAVEIS_CORRELACAO
        if coluna in df.columns
    ]
    correlacao_pearson = df[colunas_correlacao].corr(method="pearson")
    correlacao_spearman = df[colunas_correlacao].corr(method="spearman")

    # Correlações anuais entre indicadores nacionais e média simples das UFs.
    colunas_bcb = [
        "Media_Estados",
        "Comprometimento (%)",
        "Endividamento (%)",
    ]
    correlacao_bcb_pearson = comparacao[colunas_bcb].corr(
        method="pearson"
    )
    correlacao_bcb_spearman = comparacao[colunas_bcb].corr(
        method="spearman"
    )

    return {
        "descricao": descricao,
        "dados_ausentes": dados_ausentes,
        "ultimo_ano": ultimo_ano,
        "ranking_maior": ranking_maior,
        "ranking_menor": ranking_menor,
        "anual": anual,
        "comparacao": comparacao,
        "periodos": periodos,
        "evolucao_regional": evolucao_regional,
        "ranking_regional": ranking_regional,
        "correlacao_pearson": correlacao_pearson,
        "correlacao_spearman": correlacao_spearman,
        "correlacao_bcb_pearson": correlacao_bcb_pearson,
        "correlacao_bcb_spearman": correlacao_bcb_spearman,
        "bcb_mensal": bcb,
        "bcb_setembro": bcb_setembro,
    }


# =============================================================================
# 6. GERAÇÃO DOS GRÁFICOS
# =============================================================================

def gerar_graficos(df: pd.DataFrame, resultados: dict) -> None:
    """Gera os 13 gráficos da análise exploratória."""
    exibir_etapa("4. GERAÇÃO DOS GRÁFICOS")
    PASTA_GRAFICOS.mkdir(parents=True, exist_ok=True)

    anual = resultados["anual"]
    comparacao = resultados["comparacao"]
    periodos = resultados["periodos"]
    evolucao_regional = resultados["evolucao_regional"]
    ranking_maior = resultados["ranking_maior"]
    correlacao = resultados["correlacao_pearson"]
    ultimo_ano = resultados["ultimo_ano"]

    # Gráfico 1: evolução anual da média estadual.
    plt.figure(figsize=(10, 5))
    plt.plot(
        anual["Ano"],
        anual["Media_Estados"],
        marker="o",
        color=CORES["azul"],
        label="Média simples das UFs",
    )
    plt.xlabel("Ano (referência: setembro)")
    plt.ylabel("Inadimplência (%)")
    plt.title("Evolução da inadimplência média estadual")
    plt.grid(alpha=0.25)
    plt.legend()
    salvar_grafico("01_evolucao_anual.png")

    # Gráfico 2: ranking das UFs no ano mais recente.
    plt.figure(figsize=(10, 8))
    ranking = ranking_maior.sort_values("Inadimplência (%)")
    plt.barh(
        ranking["Unidade da Federação"],
        ranking["Inadimplência (%)"],
        color=CORES["azul"],
    )
    plt.xlabel("Inadimplência (%)")
    plt.title(f"Ranking estadual da inadimplência — {ultimo_ano}")
    plt.grid(axis="x", alpha=0.2)
    salvar_grafico("02_ranking_ufs.png")

    # Gráfico 3: evolução anual por região.
    plt.figure(figsize=(11, 6))
    for regiao, grupo in evolucao_regional.groupby("Região"):
        plt.plot(
            grupo["Ano"],
            grupo["Inadimplência (%)"],
            marker="o",
            label=regiao,
        )
    plt.xlabel("Ano")
    plt.ylabel("Inadimplência média (%)")
    plt.title("Evolução da inadimplência por região")
    plt.grid(alpha=0.25)
    plt.legend()
    salvar_grafico("03_regioes.png")

    # Gráfico 4: distribuição das observações estaduais por região.
    ordem_regioes = [
        "Norte",
        "Nordeste",
        "Centro-Oeste",
        "Sudeste",
        "Sul",
    ]
    dados_boxplot = [
        df.loc[df["Região"] == regiao, "Inadimplência (%)"].dropna()
        for regiao in ordem_regioes
    ]
    plt.figure(figsize=(9, 5))
    plt.boxplot(dados_boxplot, tick_labels=ordem_regioes)
    plt.ylabel("Inadimplência (%)")
    plt.title("Distribuição da inadimplência por região (2016–2025)")
    plt.grid(axis="y", alpha=0.2)
    salvar_grafico("04_distribuicao_regional.png")

    # Gráfico 5: matriz de correlação de Pearson.
    plt.figure(figsize=(9, 7))
    plt.imshow(correlacao, vmin=-1, vmax=1, cmap="RdYlBu_r")
    plt.colorbar(label="Correlação de Pearson")
    plt.xticks(
        range(len(correlacao.columns)),
        correlacao.columns,
        rotation=45,
        ha="right",
    )
    plt.yticks(range(len(correlacao.index)), correlacao.index)

    for linha in range(len(correlacao.index)):
        for coluna in range(len(correlacao.columns)):
            valor = correlacao.iloc[linha, coluna]
            texto = f"{valor:.2f}" if pd.notna(valor) else "NA"
            plt.text(
                coluna,
                linha,
                texto,
                ha="center",
                va="center",
            )

    plt.title("Matriz de correlação — Pearson")
    salvar_grafico("05_correlacao_pearson.png")

    # Gráficos 6 a 8: dispersão entre inadimplência e variáveis socioeconômicas.
    variaveis_dispersao = [
        "Taxa de Desocupação",
        "Índice de Gini",
        "Rendimento médio mensal real domiciliar per capita (R$)",
    ]

    for numero, coluna in enumerate(variaveis_dispersao, start=6):
        if coluna not in df.columns:
            continue

        dados = df[["Inadimplência (%)", coluna]].dropna()
        plt.figure(figsize=(7, 5))
        plt.scatter(
            dados[coluna],
            dados["Inadimplência (%)"],
            alpha=0.65,
            color=CORES["verde"],
        )
        plt.xlabel(coluna)
        plt.ylabel("Inadimplência (%)")
        plt.title(f"Inadimplência × {coluna}")
        plt.grid(alpha=0.2)
        salvar_grafico(f"0{numero}_dispersao.png")

    # Gráfico 9: comprometimento da renda e média estadual.
    plt.figure(figsize=(10, 5))
    plt.plot(
        comparacao["Ano"],
        comparacao["Media_Estados"],
        marker="o",
        label="Inadimplência média das UFs",
    )
    plt.plot(
        comparacao["Ano"],
        comparacao["Comprometimento (%)"],
        marker="s",
        label="Comprometimento de renda (Brasil)",
    )
    plt.xlabel("Ano (setembro)")
    plt.ylabel("Indicadores (%)")
    plt.title("Comprometimento da renda e inadimplência média estadual")
    plt.grid(alpha=0.25)
    plt.legend()
    salvar_grafico("09_bcb_comprometimento.png")

    # Gráfico 10: endividamento nacional e média estadual.
    plt.figure(figsize=(10, 5))
    plt.plot(
        comparacao["Ano"],
        comparacao["Media_Estados"],
        marker="o",
        label="Inadimplência média das UFs",
    )
    plt.plot(
        comparacao["Ano"],
        comparacao["Endividamento (%)"],
        marker="s",
        label="Endividamento (Brasil)",
    )
    plt.xlabel("Ano (setembro)")
    plt.ylabel("Indicadores (%)")
    plt.title("Endividamento nacional e inadimplência média estadual")
    plt.grid(alpha=0.25)
    plt.legend()
    salvar_grafico("10_bcb_endividamento.png")

    # Gráfico 11: índices relativos, com base 2016 = 100.
    plt.figure(figsize=(10, 5))
    colunas_indices = [
        ("Índice Media_Estados", "Inadimplência média das UFs"),
        ("Índice Comprometimento (%)", "Comprometimento"),
        ("Índice Endividamento (%)", "Endividamento"),
    ]
    for coluna, legenda in colunas_indices:
        if coluna in comparacao.columns:
            plt.plot(
                comparacao["Ano"],
                comparacao[coluna],
                marker="o",
                label=legenda,
            )
    plt.axhline(
        100,
        color=CORES["cinza"],
        linestyle="--",
        alpha=0.6,
    )
    plt.xlabel("Ano")
    plt.ylabel("Índice (2016 = 100)")
    plt.title("Evolução relativa dos indicadores")
    plt.grid(alpha=0.25)
    plt.legend()
    salvar_grafico("11_indices_bcb.png")

    # Gráfico 12: destaque visual do período da pandemia.
    plt.figure(figsize=(10, 5))
    plt.plot(
        anual["Ano"],
        anual["Media_Estados"],
        marker="o",
        color=CORES["azul"],
    )
    plt.axvspan(
        2019.5,
        2021.5,
        color=CORES["laranja"],
        alpha=0.18,
        label="Período da pandemia (2020–2021)",
    )
    plt.xlabel("Ano")
    plt.ylabel("Inadimplência média (%)")
    plt.title("Inadimplência antes, durante e após a pandemia")
    plt.grid(alpha=0.25)
    plt.legend()
    salvar_grafico("12_pandemia.png")

    # Gráfico 13: comparação das médias dos períodos históricos.
    plt.figure(figsize=(9, 5))
    plt.bar(
        periodos["Período"],
        periodos["Média"],
        color=[
            CORES["azul"],
            CORES["laranja"],
            CORES["verde"],
        ][:len(periodos)],
    )
    plt.ylabel("Inadimplência média (%)")
    plt.title("Comparação entre os períodos históricos")
    plt.grid(axis="y", alpha=0.2)
    salvar_grafico("13_comparacao_periodos.png")

    print(f"Gráficos salvos em: {PASTA_GRAFICOS}")


# =============================================================================
# 7. GERAÇÃO DO RELATÓRIO TXT
# =============================================================================

def gerar_relatorio(
    df: pd.DataFrame,
    resultados: dict,
) -> None:
    """Escreve no TXT as principais tabelas e observações metodológicas."""
    exibir_etapa("5. GERAÇÃO DO RELATÓRIO TXT")

    descricao = resultados["descricao"]
    ranking_maior = resultados["ranking_maior"]
    ranking_menor = resultados["ranking_menor"]
    anual = resultados["anual"]
    periodos = resultados["periodos"]
    comparacao = resultados["comparacao"]
    ranking_regional = resultados["ranking_regional"]
    dados_ausentes = resultados["dados_ausentes"]
    corr_pearson = resultados["correlacao_pearson"]
    corr_spearman = resultados["correlacao_spearman"]
    corr_bcb_pearson = resultados["correlacao_bcb_pearson"]
    corr_bcb_spearman = resultados["correlacao_bcb_spearman"]

    linhas = [
        "EDA — INADIMPLÊNCIA E INDICADORES SOCIOECONÔMICOS",
        "=" * 72,
        "",
        "1. INFORMAÇÕES GERAIS",
        f"Total de registros estaduais: {len(df)}",
        f"Quantidade de UFs: {df['Unidade da Federação'].nunique()}",
        f"Período: {df['Ano'].min()}–{df['Ano'].max()}",
        (
            "Duplicatas Ano-UF: "
            f"{df.duplicated(['Ano', 'Unidade da Federação']).sum()}"
        ),
        f"Células ausentes: {int(df.isna().sum().sum())}",
        "",
        "2. ESTATÍSTICAS DESCRITIVAS",
        descricao.round(3).to_string(),
        "",
        "3. RANKING DE INADIMPLÊNCIA",
        f"Ano de referência: {resultados['ultimo_ano']}",
        "",
        "Maiores taxas:",
    ]

    for _, linha in ranking_maior.head(10).iterrows():
        linhas.append(
            f"- {linha['Unidade da Federação']}: "
            f"{linha['Inadimplência (%)']:.2f}%"
        )

    linhas.extend(["", "Menores taxas:"])

    for _, linha in ranking_menor.head(10).iterrows():
        linhas.append(
            f"- {linha['Unidade da Federação']}: "
            f"{linha['Inadimplência (%)']:.2f}%"
        )

    linhas.extend([
        "",
        "4. EVOLUÇÃO ANUAL",
        anual.round(3).to_string(),
        "",
        "5. ANÁLISE DOS PERÍODOS HISTÓRICOS",
        periodos.round(3).to_string(),
        "",
        "Períodos considerados:",
        "- Pré-pandemia: 2016–2019.",
        "- Pandemia: 2020–2021.",
        "- Pós-período crítico: 2022–2025.",
        "",
        (
            "A queda observada em 2020 e 2021 coincide temporalmente com "
            "o período da pandemia."
        ),
        (
            "Transferências de renda, renegociações, mudanças no consumo e "
            "alterações no mercado de crédito são hipóteses contextuais, "
            "mas esta análise não permite atribuir causalidade a esses fatores."
        ),
        "",
        "6. COMPARAÇÃO COM O BANCO CENTRAL",
        "Os indicadores nacionais do BCB foram filtrados para setembro.",
        (
            "A inadimplência estadual é representada pela média simples "
            "das taxas das UFs."
        ),
        comparacao.round(3).to_string(),
        "",
        "7. CORRELAÇÕES ENTRE INDICADORES DO BCB E MÉDIA ESTADUAL",
        "Pearson:",
        corr_bcb_pearson.round(3).to_string(),
        "",
        "Spearman:",
        corr_bcb_spearman.round(3).to_string(),
        "",
        "8. CORRELAÇÕES ENTRE INDICADORES ESTADUAIS",
        "Pearson:",
        corr_pearson.round(3).to_string(),
        "",
        "Spearman:",
        corr_spearman.round(3).to_string(),
        "",
        "9. ANÁLISE REGIONAL",
        ranking_regional.round(3).to_string(),
        "",
        "10. DADOS AUSENTES",
        dados_ausentes.to_string(),
        "",
        "11. LIMITAÇÕES METODOLÓGICAS",
        "- A média das 27 UFs é simples e não ponderada pela população.",
        "- A média estadual não equivale necessariamente à taxa nacional oficial.",
        "- Os indicadores do BCB são nacionais.",
        "- Os dados do BCB foram selecionados para setembro.",
        "- Correlação não demonstra causalidade.",
        "- A comparação BCB possui no máximo dez observações anuais.",
        "- Correlações com poucas observações devem ser interpretadas com cautela.",
        "- Endividamento, comprometimento e inadimplência são conceitos distintos.",
        "- Valores ausentes não foram preenchidos artificialmente.",
        "- Os períodos históricos são agrupamentos exploratórios.",
        "",
        "FIM DO RELATÓRIO",
    ])

    ARQUIVO_RELATORIO.write_text(
        "\n".join(linhas),
        encoding="utf-8",
    )

    print(f"Relatório gerado: {ARQUIVO_RELATORIO.name}")


# =============================================================================
# 8. EXPORTAÇÃO DOS RESULTADOS PARA EXCEL
# =============================================================================

def exportar_excel(df: pd.DataFrame, resultados: dict) -> None:
    """Exporta as bases tratadas e os resultados em abas separadas."""
    exibir_etapa("6. EXPORTAÇÃO DA PLANILHA EXCEL")

    tabelas = {
        "Base_Tratada": df,
        "BCB_Mensal": resultados["bcb_mensal"],
        "BCB_Setembro": resultados["bcb_setembro"],
        "Comparacao_BCB": resultados["comparacao"],
        "Evolucao_Anual": resultados["anual"],
        "Periodos_Historicos": resultados["periodos"],
        "Evolucao_Regional": resultados["evolucao_regional"],
        "Ranking_Regional": resultados["ranking_regional"],
        "Ranking_Recente": resultados["ranking_maior"],
        "Menores_Taxas": resultados["ranking_menor"],
        "Estatisticas": resultados["descricao"],
        "Dados_Ausentes": resultados["dados_ausentes"],
        "Pearson": resultados["correlacao_pearson"],
        "Spearman": resultados["correlacao_spearman"],
        "BCB_Pearson": resultados["correlacao_bcb_pearson"],
        "BCB_Spearman": resultados["correlacao_bcb_spearman"],
    }

    with pd.ExcelWriter(ARQUIVO_EXCEL, engine="openpyxl") as escritor:
        for nome_aba, tabela in tabelas.items():
            tabela.to_excel(
                escritor,
                sheet_name=nome_aba,
                index=nome_aba not in {
                    "Estatisticas",
                    "Pearson",
                    "Spearman",
                    "BCB_Pearson",
                    "BCB_Spearman",
                },
            )

    print(f"Planilha gerada: {ARQUIVO_EXCEL.name}")


# =============================================================================
# 9. FUNÇÃO PRINCIPAL
# =============================================================================

def main() -> None:
    """Executa as etapas da EDA na ordem necessária."""
    print("\nINICIANDO A ANÁLISE EXPLORATÓRIA DA INADIMPLÊNCIA")

    # 1. Importação e tratamento das bases.
    df = carregar_base_estadual()
    bcb = carregar_bcb()

    # 2. Preparação dos dados do BCB para setembro.
    bcb_setembro = preparar_bcb_setembro(bcb)
    print(f"Anos do BCB com dados de setembro: {len(bcb_setembro)}")

    # 3. Cálculo de estatísticas, rankings e correlações.
    resultados = calcular_resultados(df, bcb, bcb_setembro)

    # 4. Geração de gráficos, relatório e planilha.
    gerar_graficos(df, resultados)
    gerar_relatorio(df, resultados)
    exportar_excel(df, resultados)

    # 5. Resumo da execução.
    exibir_etapa("EDA CONCLUÍDA")
    print(f"Registros estaduais: {len(df)}")
    print(f"UFs: {df['Unidade da Federação'].nunique()}")
    print(f"Período: {df['Ano'].min()}–{df['Ano'].max()}")
    print(f"Anos do BCB em setembro: {len(bcb_setembro)}")
    print("\nArquivos gerados:")
    print(f"- {ARQUIVO_EXCEL.name}")
    print(f"- {ARQUIVO_RELATORIO.name}")
    print(f"- {PASTA_GRAFICOS.name}/")
    print("\nCorrelação BCB × média estadual (Pearson):")
    print(resultados["correlacao_bcb_pearson"].round(3))
    print("\nMédias por período:")
    print(resultados["periodos"].round(3))


if __name__ == "__main__":
    try:
        main()
    except Exception as erro:
        print("\nERRO DURANTE A EXECUÇÃO")
        print(f"{type(erro).__name__}: {erro}")
        raise
