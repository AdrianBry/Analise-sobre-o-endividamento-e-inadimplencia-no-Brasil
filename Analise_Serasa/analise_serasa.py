# -*- coding: utf-8 -*-
"""
ANÁLISE EXPLORATÓRIA — INADIMPLÊNCIA SERASA

Objetivos:
1. Analisar a evolução dos consumidores inadimplentes.
2. Analisar a participação da inadimplência na população adulta.
3. Investigar a relação entre Selic e inadimplência.
4. Analisar o perfil por faixa etária e gênero.
5. Analisar a distribuição por faixa de renda.
6. Identificar as principais categorias de dívida.
7. Analisar o comprometimento da renda.
8. Gerar gráficos, planilha Excel e relatório TXT.

Execute:
    python analise_serasa.py

Arquivo de entrada:
    dataset/serasa_dados.xlsx

Pastas de saída criadas automaticamente:
    Graficos_Serasa/
    Relatorios_TXT/
    Resultados_Excel/

Bibliotecas:
    pandas
    numpy
    matplotlib
    openpyxl

Instalação:
    python -m pip install pandas numpy matplotlib openpyxl
"""

from pathlib import Path
import warnings
import unicodedata

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt


warnings.filterwarnings("ignore", category=FutureWarning)


# ============================================================
# 1. CONFIGURAÇÕES E ORGANIZAÇÃO DAS PASTAS
# ============================================================

PASTA = Path(__file__).resolve().parent

PASTA_DATASET = PASTA / "dataset"
PASTA_GRAFICOS = PASTA / "Graficos_Serasa"
PASTA_RELATORIOS = PASTA / "Relatorios_TXT"
PASTA_RESULTADOS = PASTA / "Resultados_Excel"

NOME_ARQUIVO = "serasa_dados.xlsx"

ARQUIVO = PASTA_DATASET / NOME_ARQUIVO

ARQUIVO_EXCEL = (
    PASTA_RESULTADOS / "Resultados_Serasa.xlsx"
)

ARQUIVO_RELATORIO = (
    PASTA_RELATORIOS / "Relatorio_Serasa.txt"
)

# Criar automaticamente as pastas de saída.
for pasta in [
    PASTA_GRAFICOS,
    PASTA_RELATORIOS,
    PASTA_RESULTADOS
]:
    pasta.mkdir(parents=True, exist_ok=True)

# Configurações dos gráficos.
plt.rcParams["figure.figsize"] = (11, 6)
plt.rcParams["axes.grid"] = True
plt.rcParams["grid.alpha"] = 0.3
plt.rcParams["font.family"] = "Arial"


# ============================================================
# 2. FUNÇÕES AUXILIARES
# ============================================================

def normalizar_texto(texto):
    """Padroniza textos, removendo acentos e diferenças de caixa."""

    texto = str(texto).strip().lower()

    texto = unicodedata.normalize("NFKD", texto)

    return "".join(
        caractere
        for caractere in texto
        if not unicodedata.combining(caractere)
    )


def formatar_numero(valor, casas=2):
    """Formata números no padrão brasileiro."""

    if pd.isna(valor):
        return "N/D"

    return (
        f"{valor:,.{casas}f}"
        .replace(",", "X")
        .replace(".", ",")
        .replace("X", ".")
    )


def formatar_percentual(valor, casas=2):

    if pd.isna(valor):
        return "N/D"

    return f"{formatar_numero(valor, casas)}%"


def formatar_moeda(valor):

    if pd.isna(valor):
        return "N/D"

    return f"R$ {formatar_numero(valor, 2)}"


def variacao_percentual(inicial, final):

    if pd.isna(inicial) or pd.isna(final) or inicial == 0:
        return np.nan

    return ((final / inicial) - 1) * 100


def variacao_pontos(inicial, final):

    if pd.isna(inicial) or pd.isna(final):
        return np.nan

    return final - inicial


def salvar_grafico(nome):
    """Salva e fecha o gráfico atual."""

    caminho = PASTA_GRAFICOS / nome

    plt.tight_layout()

    plt.savefig(
        caminho,
        dpi=300,
        bbox_inches="tight"
    )

    plt.close()

    print(f"Gráfico salvo: {caminho.name}")


def adicionar_secao(relatorio, titulo):

    relatorio.append("")
    relatorio.append("=" * 75)
    relatorio.append(titulo.upper())
    relatorio.append("=" * 75)


def validar_colunas(dados, colunas, nome_aba):

    faltantes = [
        coluna
        for coluna in colunas
        if coluna not in dados.columns
    ]

    if faltantes:
        raise ValueError(
            f"Colunas ausentes na aba '{nome_aba}': {faltantes}"
        )


def converter_numerico(dados, colunas):

    for coluna in colunas:

        if coluna in dados.columns:

            dados[coluna] = pd.to_numeric(
                dados[coluna],
                errors="coerce"
            )

    return dados


def calcular_correlacao(serie1, serie2, metodo):

    base = pd.concat(
        [serie1, serie2],
        axis=1
    ).dropna()

    if len(base) < 3:
        return np.nan, len(base)

    if base.iloc[:, 0].nunique() < 2:
        return np.nan, len(base)

    if base.iloc[:, 1].nunique() < 2:
        return np.nan, len(base)

    return (
        base.iloc[:, 0].corr(
            base.iloc[:, 1],
            method=metodo
        ),
        len(base)
    )


def verificar_dados_vazios(dados, nome):

    if dados.empty:
        raise ValueError(
            f"A tabela '{nome}' está vazia."
        )


def salvar_relatorio(linhas):

    with open(
        ARQUIVO_RELATORIO,
        "w",
        encoding="utf-8"
    ) as arquivo:

        arquivo.write("\n".join(linhas))

    print(f"Relatório salvo: {ARQUIVO_RELATORIO}")


# ============================================================
# 3. IMPORTAÇÃO DOS DADOS
# ============================================================

def carregar_dados():

    print("\nIMPORTANDO DADOS DA SERASA...")

    if not ARQUIVO.exists():

        raise FileNotFoundError(
            f"\nArquivo não encontrado: {ARQUIVO}\n"
            f"Coloque '{NOME_ARQUIVO}' dentro da pasta dataset."
        )

    try:

        abas = pd.read_excel(
            ARQUIVO,
            sheet_name=None
        )

    except Exception as erro:

        raise RuntimeError(
            f"Não foi possível ler a planilha: {erro}"
        ) from erro

    necessarias = [
        "Comparacao_2016_2026",
        "Serie_Anual",
        "Populacao_Adulta",
        "Faixa_Etaria",
        "Genero",
        "Faixa_Renda",
        "Categorias_Divida",
        "Setor_Financeiro",
        "Comprometimento_Renda",
        "Renda_4_0",
        "Documentacao"
    ]

    faltantes = [
        aba
        for aba in necessarias
        if aba not in abas
    ]

    if faltantes:

        raise ValueError(
            f"Abas não encontradas na planilha: {faltantes}"
        )

    dados = {
        nome: abas[nome].copy()
        for nome in necessarias
    }

    for nome, tabela in dados.items():

        verificar_dados_vazios(
            tabela,
            nome
        )

    print("\nPlanilha importada com sucesso!")

    print(f"Arquivo: {ARQUIVO.name}")
    print(f"Quantidade de abas utilizadas: {len(dados)}")

    return dados


# ============================================================
# 4. TRATAMENTO DOS DADOS
# ============================================================

def tratar_dados(abas):

    print("\nTRATANDO OS DADOS...")

    # Colunas numéricas por tabela.
    colunas_numericas = {

        "Comparacao_2016_2026": [
            "2016",
            "2026"
        ],

        "Serie_Anual": [
            "Ano",
            "Consumidores inadimplentes (milhões)",
            "Taxa Selic (%)"
        ],

        "Populacao_Adulta": [
            "Ano",
            "Inadimplentes na população adulta (%)"
        ],

        "Faixa_Etaria": [
            "Ano inicial",
            "Participação inicial (%)",
            "Inadimplentes inicial (milhões)",
            "Ano final",
            "Participação final (%)",
            "Inadimplentes final (milhões)",
            "Variação participação (p.p.)"
        ],

        "Genero": [
            "Ano",
            "Participação entre inadimplentes (%)",
            "Inadimplentes (milhões)"
        ],

        "Faixa_Renda": [
            "Participação na inadimplência (%)"
        ],

        "Categorias_Divida": [
            "2016 (%)",
            "2026 (%)",
            "Variação informada (p.p.)"
        ],

        "Setor_Financeiro": [
            "Percentual (%)"
        ],

        "Comprometimento_Renda": [
            "Valor"
        ],

        "Renda_4_0": [
            "Comprometimento de renda (%)"
        ]
    }

    # Validar e converter colunas.
    for nome_aba, colunas in colunas_numericas.items():

        validar_colunas(
            abas[nome_aba],
            colunas,
            nome_aba
        )

        abas[nome_aba] = converter_numerico(
            abas[nome_aba],
            colunas
        )

    # Copiar tabelas tratadas.
    comparacao = abas["Comparacao_2016_2026"].copy()
    serie = abas["Serie_Anual"].copy()
    populacao = abas["Populacao_Adulta"].copy()
    idade = abas["Faixa_Etaria"].copy()
    genero = abas["Genero"].copy()
    renda = abas["Faixa_Renda"].copy()
    categorias = abas["Categorias_Divida"].copy()
    setor = abas["Setor_Financeiro"].copy()
    comprometimento = abas["Comprometimento_Renda"].copy()
    renda_4 = abas["Renda_4_0"].copy()
    documentacao = abas["Documentacao"].copy()

    # Remover registros sem ano.
    serie = serie.dropna(subset=["Ano"])
    populacao = populacao.dropna(subset=["Ano"])

    # Ordenar séries cronologicamente.
    serie = serie.sort_values("Ano").reset_index(drop=True)
    populacao = populacao.sort_values("Ano").reset_index(drop=True)

    if serie.empty:
        raise ValueError("A série anual não possui anos válidos.")

    if populacao.empty:
        raise ValueError("A população adulta não possui anos válidos.")

    # Verificar duplicidades de ano.
    if serie["Ano"].duplicated().any():

        warnings.warn(
            "Existem anos duplicados na aba Serie_Anual. "
            "Os registros foram mantidos."
        )

    print("Tratamento concluído.")

    return {
        "comparacao": comparacao,
        "serie": serie,
        "populacao": populacao,
        "idade": idade,
        "genero": genero,
        "renda": renda,
        "categorias": categorias,
        "setor": setor,
        "comprometimento": comprometimento,
        "renda_4": renda_4,
        "documentacao": documentacao
    }


# ============================================================
# 5. COMPARAÇÃO ENTRE 2016 E 2026
# ============================================================

def analisar_comparacao(comparacao):

    print("\nCOMPARAÇÃO ENTRE 2016 E 2026")

    comparacao["Variação absoluta"] = (
        comparacao["2026"] - comparacao["2016"]
    )

    comparacao["Crescimento recalculado (%)"] = comparacao.apply(
        lambda linha: variacao_percentual(
            linha["2016"],
            linha["2026"]
        ),
        axis=1
    )

    return comparacao


# ============================================================
# 6. EVOLUÇÃO ANUAL DA INADIMPLÊNCIA
# ============================================================

def analisar_serie_anual(serie):

    print("\nEVOLUÇÃO ANUAL DA INADIMPLÊNCIA")

    col_inadimplentes = "Consumidores inadimplentes (milhões)"
    col_selic = "Taxa Selic (%)"

    serie["Variação anual (milhões)"] = (
        serie[col_inadimplentes].diff()
    )

    serie["Variação anual (%)"] = (
        serie[col_inadimplentes].pct_change() * 100
    )

    base = serie.dropna(
        subset=[col_inadimplentes]
    )

    if base.empty:
        raise ValueError(
            "Não há valores de consumidores inadimplentes."
        )

    primeiro_ano = base.iloc[0]
    ultimo_ano = base.iloc[-1]

    crescimento = variacao_percentual(
        primeiro_ano[col_inadimplentes],
        ultimo_ano[col_inadimplentes]
    )

    aumento = (
        ultimo_ano[col_inadimplentes]
        - primeiro_ano[col_inadimplentes]
    )

    pearson, n_pearson = calcular_correlacao(
        serie[col_inadimplentes],
        serie[col_selic],
        "pearson"
    )

    spearman, n_spearman = calcular_correlacao(
        serie[col_inadimplentes],
        serie[col_selic],
        "spearman"
    )

    correlacoes = pd.DataFrame({
        "Indicadores": [
            "Consumidores inadimplentes x Selic"
        ],
        "Pearson": [pearson],
        "Spearman": [spearman],
        "Quantidade de observações Pearson": [n_pearson],
        "Quantidade de observações Spearman": [n_spearman]
    })

    print(
        f"Crescimento no período: {formatar_percentual(crescimento)}"
    )

    print(
        f"Aumento absoluto: {formatar_numero(aumento)} milhões"
    )

    print(
        f"Correlação de Pearson: {formatar_numero(pearson, 4)}"
    )

    print(
        f"Correlação de Spearman: {formatar_numero(spearman, 4)}"
    )

    return (
        serie,
        correlacoes,
        primeiro_ano,
        ultimo_ano,
        crescimento,
        aumento
    )


# ============================================================
# 7. EVOLUÇÃO DA POPULAÇÃO ADULTA INADIMPLENTE
# ============================================================

def analisar_populacao_adulta(populacao):

    primeiro = populacao.iloc[0]
    ultimo = populacao.iloc[-1]

    coluna = "Inadimplentes na população adulta (%)"

    variacao = variacao_pontos(
        primeiro[coluna],
        ultimo[coluna]
    )

    return primeiro, ultimo, variacao


# ============================================================
# 8. PERFIL POR FAIXA ETÁRIA
# ============================================================

def analisar_idade(idade):

    idade = idade.copy()

    colunas = [
        "Faixa etária",
        "Ano inicial",
        "Participação inicial (%)",
        "Inadimplentes inicial (milhões)",
        "Ano final",
        "Participação final (%)",
        "Inadimplentes final (milhões)"
    ]

    validar_colunas(
        idade,
        colunas,
        "Faixa_Etaria"
    )

    idade["Variação absoluta de pessoas (milhões)"] = (
        idade["Inadimplentes final (milhões)"]
        - idade["Inadimplentes inicial (milhões)"]
    )

    idade["Crescimento de pessoas (%)"] = idade.apply(
        lambda linha: variacao_percentual(
            linha["Inadimplentes inicial (milhões)"],
            linha["Inadimplentes final (milhões)"]
        ),
        axis=1
    )

    idade["Variação de participação recalculada (p.p.)"] = (
        idade["Participação final (%)"]
        - idade["Participação inicial (%)"]
    )

    return idade


# ============================================================
# 9. PERFIL POR GÊNERO
# ============================================================

def analisar_genero(genero):

    genero = genero.copy()

    validar_colunas(
        genero,
        [
            "Gênero",
            "Ano",
            "Participação entre inadimplentes (%)"
        ],
        "Genero"
    )

    if "Inadimplentes (milhões)" not in genero.columns:
        genero["Inadimplentes (milhões)"] = np.nan

    genero_pivot = genero.pivot_table(
        index="Gênero",
        columns="Ano",
        values="Participação entre inadimplentes (%)",
        aggfunc="first"
    ).reset_index()

    return genero, genero_pivot


# ============================================================
# 10. PERFIL POR FAIXA DE RENDA
# ============================================================

def analisar_renda(renda):

    renda = renda.copy()

    validar_colunas(
        renda,
        [
            "Faixa de renda",
            "Participação na inadimplência (%)"
        ],
        "Faixa_Renda"
    )

    renda = renda.sort_values(
        "Participação na inadimplência (%)",
        ascending=False
    ).reset_index(drop=True)

    faixas_baixa_renda = [
        "Até 1 salário mínimo",
        "2 salários mínimos"
    ]

    participacao = renda.loc[
        renda["Faixa de renda"].isin(faixas_baixa_renda),
        "Participação na inadimplência (%)"
    ].sum()

    return renda, participacao


# ============================================================
# 11. CATEGORIAS DAS DÍVIDAS
# ============================================================

def analisar_categorias(categorias):

    categorias = categorias.copy()

    validar_colunas(
        categorias,
        [
            "Categoria da dívida",
            "2016 (%)",
            "2026 (%)"
        ],
        "Categorias_Divida"
    )

    categorias["Variação recalculada (p.p.)"] = (
        categorias["2026 (%)"] - categorias["2016 (%)"]
    )

    categorias["Crescimento relativo (%)"] = categorias.apply(
        lambda linha: variacao_percentual(
            linha["2016 (%)"],
            linha["2026 (%)"]
        ),
        axis=1
    )

    categorias = categorias.sort_values(
        "2026 (%)",
        ascending=False
    ).reset_index(drop=True)

    maior_categoria = (
        categorias.iloc[0]
        if not categorias.empty
        else None
    )

    return categorias, maior_categoria


# ============================================================
# 12. SETOR FINANCEIRO
# ============================================================

def analisar_setor(setor):

    setor = setor.copy()

    validar_colunas(
        setor,
        [
            "Indicador",
            "Período/recorte",
            "Percentual (%)",
            "Qualificador"
        ],
        "Setor_Financeiro"
    )

    setor["Percentual (%)"] = pd.to_numeric(
        setor["Percentual (%)"],
        errors="coerce"
    )

    return setor


# ============================================================
# 13. COMPROMETIMENTO DA RENDA
# ============================================================

def analisar_comprometimento(comprometimento, renda_4):

    comprometimento = comprometimento.copy()
    renda_4 = renda_4.copy()

    validar_colunas(
        comprometimento,
        ["Indicador", "Valor", "Referência"],
        "Comprometimento_Renda"
    )

    validar_colunas(
        renda_4,
        [
            "Faixa de salário mínimo",
            "Comprometimento de renda (%)"
        ],
        "Renda_4_0"
    )

    renda_4 = renda_4.sort_values(
        "Comprometimento de renda (%)",
        ascending=False
    ).reset_index(drop=True)

    maior = renda_4.iloc[0] if not renda_4.empty else None
    menor = renda_4.iloc[-1] if not renda_4.empty else None

    return comprometimento, renda_4, maior, menor


# ============================================================
# 14. GERAÇÃO DOS GRÁFICOS
# ============================================================

def gerar_graficos(resultados):

    print("\nGERANDO GRÁFICOS...")

    serie = resultados["serie"]
    populacao = resultados["populacao"]
    idade = resultados["idade"]
    genero = resultados["genero"]
    renda = resultados["renda"]
    categorias = resultados["categorias"]
    setor = resultados["setor"]
    comprometimento = resultados["comprometimento"]
    renda_4 = resultados["renda_4"]

    col_inadimplentes = "Consumidores inadimplentes (milhões)"
    col_selic = "Taxa Selic (%)"

    # --------------------------------------------------------
    # 1. Evolução dos consumidores inadimplentes
    # --------------------------------------------------------

    base = serie.dropna(
        subset=["Ano", col_inadimplentes]
    )

    if not base.empty:

        plt.figure(figsize=(11, 6))

        plt.plot(
            base["Ano"],
            base[col_inadimplentes],
            marker="o",
            linewidth=2
        )

        plt.title(
            "Evolução dos consumidores inadimplentes — Serasa"
        )

        plt.xlabel("Ano")
        plt.ylabel("Consumidores inadimplentes (milhões)")
        plt.xticks(base["Ano"])
        plt.grid(alpha=0.3)

        salvar_grafico(
            "01_evolucao_inadimplentes.png"
        )

    # --------------------------------------------------------
    # 2. População adulta inadimplente
    # --------------------------------------------------------

    base = populacao.dropna(
        subset=[
            "Ano",
            "Inadimplentes na população adulta (%)"
        ]
    )

    if not base.empty:

        plt.figure(figsize=(11, 6))

        plt.plot(
            base["Ano"],
            base["Inadimplentes na população adulta (%)"],
            marker="o",
            linewidth=2
        )

        plt.title(
            "Inadimplentes na população adulta"
        )

        plt.xlabel("Ano")
        plt.ylabel("Participação (%)")
        plt.xticks(base["Ano"])
        plt.grid(alpha=0.3)

        salvar_grafico(
            "02_populacao_adulta.png"
        )

    # --------------------------------------------------------
    # 3. Selic x consumidores inadimplentes
    # --------------------------------------------------------

    base = serie[
        [col_selic, col_inadimplentes]
    ].dropna()

    if len(base) >= 2:

        plt.figure(figsize=(9, 6))

        plt.scatter(
            base[col_selic],
            base[col_inadimplentes]
        )

        plt.title(
            "Taxa Selic e consumidores inadimplentes"
        )

        plt.xlabel("Taxa Selic (%)")
        plt.ylabel("Inadimplentes (milhões)")
        plt.grid(alpha=0.3)

        salvar_grafico(
            "03_selic_inadimplencia.png"
        )

    # --------------------------------------------------------
    # 4. Faixa etária
    # --------------------------------------------------------

    if not idade.empty:

        plt.figure(figsize=(10, 6))

        posicoes = np.arange(len(idade))
        largura = 0.35

        plt.bar(
            posicoes - largura / 2,
            idade["Participação inicial (%)"],
            largura,
            label="Ano inicial"
        )

        plt.bar(
            posicoes + largura / 2,
            idade["Participação final (%)"],
            largura,
            label="Ano final"
        )

        plt.title(
            "Participação dos inadimplentes por faixa etária"
        )

        plt.xlabel("Faixa etária")
        plt.ylabel("Participação (%)")

        plt.xticks(
            posicoes,
            idade["Faixa etária"],
            rotation=15
        )

        plt.legend()
        plt.grid(axis="y", alpha=0.3)

        salvar_grafico(
            "04_faixa_etaria.png"
        )

    # --------------------------------------------------------
    # 5. Participação por gênero
    # --------------------------------------------------------

    genero_grafico = genero.pivot_table(
        index="Gênero",
        columns="Ano",
        values="Participação entre inadimplentes (%)",
        aggfunc="first"
    )

    if not genero_grafico.empty:

        genero_grafico.plot(
            kind="bar",
            figsize=(9, 6)
        )

        plt.title(
            "Participação entre inadimplentes por gênero"
        )

        plt.xlabel("Gênero")
        plt.ylabel("Participação (%)")
        plt.xticks(rotation=0)
        plt.grid(axis="y", alpha=0.3)
        plt.legend(title="Ano")

        salvar_grafico(
            "05_genero.png"
        )

    # --------------------------------------------------------
    # 6. Faixa de renda
    # --------------------------------------------------------

    if not renda.empty:

        plt.figure(figsize=(10, 6))

        plt.barh(
            renda["Faixa de renda"],
            renda["Participação na inadimplência (%)"]
        )

        plt.title(
            "Distribuição da inadimplência por faixa de renda"
        )

        plt.xlabel("Participação (%)")
        plt.ylabel("Faixa de renda")

        plt.gca().invert_yaxis()

        plt.grid(axis="x", alpha=0.3)

        salvar_grafico(
            "06_faixa_renda.png"
        )

    # --------------------------------------------------------
    # 7. Categorias de dívida
    # --------------------------------------------------------

    if not categorias.empty:

        plt.figure(figsize=(10, 6))

        posicoes = np.arange(len(categorias))
        largura = 0.35

        plt.bar(
            posicoes - largura / 2,
            categorias["2016 (%)"],
            largura,
            label="2016"
        )

        plt.bar(
            posicoes + largura / 2,
            categorias["2026 (%)"],
            largura,
            label="2026"
        )

        plt.title(
            "Participação das categorias de dívida"
        )

        plt.xlabel("Categoria")
        plt.ylabel("Participação (%)")

        plt.xticks(
            posicoes,
            categorias["Categoria da dívida"],
            rotation=25,
            ha="right"
        )

        plt.legend()
        plt.grid(axis="y", alpha=0.3)

        salvar_grafico(
            "07_categorias_divida.png"
        )

    # --------------------------------------------------------
    # 8. Comprometimento da renda por faixa salarial
    # --------------------------------------------------------

    if not renda_4.empty:

        plt.figure(figsize=(10, 6))

        plt.bar(
            renda_4["Faixa de salário mínimo"],
            renda_4["Comprometimento de renda (%)"]
        )

        plt.title(
            "Comprometimento da renda por faixa salarial"
        )

        plt.xlabel("Faixa de renda")
        plt.ylabel("Comprometimento (%)")
        plt.xticks(rotation=20)
        plt.grid(axis="y", alpha=0.3)

        salvar_grafico(
            "08_comprometimento_renda.png"
        )

    # --------------------------------------------------------
    # 9. Comprometimento geral da renda
    # --------------------------------------------------------

    base = comprometimento.dropna(
        subset=["Valor"]
    )

    if not base.empty:

        plt.figure(figsize=(10, 6))

        plt.bar(
            base["Indicador"],
            base["Valor"]
        )

        plt.title(
            "Comprometimento médio da renda — recorte informado"
        )

        plt.ylabel("Valor (%)")
        plt.xticks(rotation=15, ha="right")
        plt.grid(axis="y", alpha=0.3)

        salvar_grafico(
            "09_comprometimento_geral.png"
        )


# ============================================================
# 15. RELATÓRIO TEXTUAL
# ============================================================

def gerar_relatorio(resultados):

    print("\nGERANDO RELATÓRIO...")

    linhas = []

    serie = resultados["serie"]
    populacao = resultados["populacao"]
    idade = resultados["idade"]
    genero = resultados["genero"]
    renda = resultados["renda"]
    categorias = resultados["categorias"]
    setor = resultados["setor"]
    comprometimento = resultados["comprometimento"]
    renda_4 = resultados["renda_4"]

    primeiro_ano = resultados["primeiro_ano"]
    ultimo_ano = resultados["ultimo_ano"]

    crescimento = resultados["crescimento"]
    aumento = resultados["aumento"]

    correlacoes = resultados["correlacoes"]

    primeiro_adulto = resultados["primeiro_adulto"]
    ultimo_adulto = resultados["ultimo_adulto"]
    variacao_adultos = resultados["variacao_adultos"]

    participacao_baixa_renda = resultados["participacao_baixa_renda"]

    maior_categoria = resultados["maior_categoria"]

    maior_comprometimento = resultados["maior_comprometimento"]

    # Cabeçalho.
    linhas.append("=" * 75)
    linhas.append("RELATÓRIO DE ANÁLISE — SERASA")
    linhas.append("Endividamento e inadimplência no Brasil")
    linhas.append("=" * 75)

    adicionar_secao(
        linhas,
        "1. Informações gerais"
    )

    linhas.append("Fonte: Serasa Experian")
    linhas.append(
        f"Arquivo utilizado: {NOME_ARQUIVO}"
    )

    linhas.append(
        f"Período da série anual: "
        f"{int(serie['Ano'].min())} a {int(serie['Ano'].max())}"
    )

    linhas.append(
        f"Quantidade de anos na série anual: {len(serie)}"
    )

    linhas.append(
        "Os indicadores possuem diferentes recortes e referências temporais."
    )

    # Evolução.
    adicionar_secao(
        linhas,
        "2. Evolução dos consumidores inadimplentes"
    )

    col_inadimplentes = "Consumidores inadimplentes (milhões)"

    linhas.append(
        f"Primeiro ano: {int(primeiro_ano['Ano'])}"
    )

    linhas.append(
        f"Consumidores inadimplentes: "
        f"{formatar_numero(primeiro_ano[col_inadimplentes])} milhões"
    )

    linhas.append(
        f"Último ano: {int(ultimo_ano['Ano'])}"
    )

    linhas.append(
        f"Consumidores inadimplentes: "
        f"{formatar_numero(ultimo_ano[col_inadimplentes])} milhões"
    )

    linhas.append(
        f"Aumento absoluto: {formatar_numero(aumento)} milhões"
    )

    linhas.append(
        f"Crescimento no período: {formatar_percentual(crescimento)}"
    )

    # População adulta.
    adicionar_secao(
        linhas,
        "3. População adulta inadimplente"
    )

    coluna_adultos = "Inadimplentes na população adulta (%)"

    linhas.append(
        f"Primeiro ano: {int(primeiro_adulto['Ano'])} — "
        f"{formatar_percentual(primeiro_adulto[coluna_adultos])}"
    )

    linhas.append(
        f"Último ano: {int(ultimo_adulto['Ano'])} — "
        f"{formatar_percentual(ultimo_adulto[coluna_adultos])}"
    )

    linhas.append(
        f"Variação: {formatar_numero(variacao_adultos)} pontos percentuais"
    )

    # Correlação.
    adicionar_secao(
        linhas,
        "4. Relação entre Selic e inadimplência"
    )

    linhas.append(
        f"Correlação de Pearson: "
        f"{formatar_numero(correlacoes.iloc[0]['Pearson'], 4)}"
    )

    linhas.append(
        f"Correlação de Spearman: "
        f"{formatar_numero(correlacoes.iloc[0]['Spearman'], 4)}"
    )

    linhas.append(
        f"Observações: "
        f"{int(correlacoes.iloc[0]['Quantidade de observações Pearson'])}"
    )

    linhas.append(
        "A correlação é exploratória e não demonstra causalidade."
    )

    linhas.append(
        "A série não informa necessariamente o mês de referência "
        "de cada observação anual."
    )

    # Faixa etária.
    adicionar_secao(
        linhas,
        "5. Perfil por faixa etária"
    )

    for _, linha in idade.iterrows():

        linhas.append(
            f"{linha['Faixa etária']}: "
            f"{formatar_percentual(linha['Participação inicial (%)'])} "
            f"em {int(linha['Ano inicial'])} -> "
            f"{formatar_percentual(linha['Participação final (%)'])} "
            f"em {int(linha['Ano final'])}"
        )

        linhas.append(
            f"  Variação de participação: "
            f"{formatar_numero(linha['Variação de participação recalculada (p.p.)'])} p.p."
        )

        linhas.append(
            f"  Quantidade de inadimplentes: "
            f"{formatar_numero(linha['Inadimplentes inicial (milhões)'])} -> "
            f"{formatar_numero(linha['Inadimplentes final (milhões)'])} milhões"
        )

    # Gênero.
    adicionar_secao(
        linhas,
        "6. Perfil por gênero"
    )

    for _, linha in genero.iterrows():

        quantidade = linha.get(
            "Inadimplentes (milhões)",
            np.nan
        )

        linhas.append(
            f"{int(linha['Ano'])} - {linha['Gênero']}: "
            f"{formatar_percentual(linha['Participação entre inadimplentes (%)'])}"
        )

        if pd.isna(quantidade):

            linhas.append(
                "  Quantidade absoluta: não disponível na planilha."
            )

        else:

            linhas.append(
                f"  Quantidade absoluta: "
                f"{formatar_numero(quantidade)} milhões"
            )

    # Renda.
    adicionar_secao(
        linhas,
        "7. Perfil por faixa de renda"
    )

    for _, linha in renda.iterrows():

        linhas.append(
            f"{linha['Faixa de renda']}: "
            f"{formatar_percentual(linha['Participação na inadimplência (%)'])}"
        )

    linhas.append(
        f"Participação conjunta das faixas selecionadas "
        f"de até 2 salários mínimos: "
        f"{formatar_percentual(participacao_baixa_renda)}"
    )

    linhas.append(
        "A distribuição representa o recorte apresentado pela Serasa, "
        "não uma série histórica."
    )

    # Categorias.
    adicionar_secao(
        linhas,
        "8. Categorias das dívidas"
    )

    for _, linha in categorias.iterrows():

        linhas.append(
            f"{linha['Categoria da dívida']}: "
            f"{formatar_percentual(linha['2016 (%)'])} em 2016 -> "
            f"{formatar_percentual(linha['2026 (%)'])} em 2026"
        )

        linhas.append(
            f"  Variação: "
            f"{formatar_numero(linha['Variação recalculada (p.p.)'])} p.p."
        )

    if maior_categoria is not None:

        linhas.append(
            f"Categoria com maior participação em 2026: "
            f"{maior_categoria['Categoria da dívida']} "
            f"({formatar_percentual(maior_categoria['2026 (%)'])})"
        )

    # Setor financeiro.
    adicionar_secao(
        linhas,
        "9. Setor financeiro"
    )

    for _, linha in setor.iterrows():

        linhas.append(
            f"{linha['Indicador']} - {linha['Período/recorte']}: "
            f"{formatar_percentual(linha['Percentual (%)'])} "
            f"({linha['Qualificador']})"
        )

    linhas.append(
        "Os percentuais desta seção devem ser interpretados "
        "conforme os qualificadores e recortes apresentados na fonte."
    )

    # Comprometimento.
    adicionar_secao(
        linhas,
        "10. Comprometimento da renda"
    )

    for _, linha in comprometimento.iterrows():

        linhas.append(
            f"{linha['Indicador']}: "
            f"{formatar_percentual(linha['Valor'])} "
            f"({linha['Referência']})"
        )

    # Renda por faixa salarial.
    adicionar_secao(
        linhas,
        "11. Comprometimento por faixa salarial"
    )

    for _, linha in renda_4.iterrows():

        linhas.append(
            f"{linha['Faixa de salário mínimo']}: "
            f"{formatar_percentual(linha['Comprometimento de renda (%)'])}"
        )

    if maior_comprometimento is not None:

        linhas.append(
            f"Maior comprometimento: "
            f"{maior_comprometimento['Faixa de salário mínimo']} "
            f"({formatar_percentual(maior_comprometimento['Comprometimento de renda (%)'])})"
        )

    # Conclusão.
    adicionar_secao(
        linhas,
        "12. Considerações gerais"
    )

    linhas.append(
        "Os dados permitem observar a evolução do número de consumidores "
        "inadimplentes e caracterizar diferentes aspectos do perfil "
        "da população registrada nas estatísticas da Serasa."
    )

    linhas.append(
        "A distribuição por faixa de renda, idade e categorias de dívida "
        "ajuda a identificar os grupos e modalidades com maior participação "
        "nos recortes analisados."
    )

    linhas.append(
        "Os indicadores devem ser interpretados considerando suas "
        "definições, datas de referência e universos de pesquisa."
    )

    linhas.append(
        "As associações estatísticas identificadas não permitem afirmar "
        "que um fator isolado seja responsável pela inadimplência."
    )

    # Limitações.
    adicionar_secao(
        linhas,
        "13. Limitações e cuidados metodológicos"
    )

    linhas.append(
        "- A apresentação pode não informar o mês de referência "
        "da série anual de consumidores inadimplentes."
    )

    linhas.append(
        "- Os dados de 2026 devem ser interpretados conforme a data "
        "de fechamento de cada indicador."
    )

    linhas.append(
        "- A distribuição por faixa de renda é um recorte, "
        "não uma série histórica."
    )

    linhas.append(
        "- Os dados de quantidade absoluta por gênero podem estar "
        "incompletos."
    )

    linhas.append(
        "- Os indicadores da Serasa não são diretamente equivalentes "
        "aos indicadores da PEIC ou do Banco Central."
    )

    linhas.append(
        "- Correlação não representa causalidade."
    )

    linhas.append(
        "- A participação de uma categoria entre as dívidas não deve "
        "ser interpretada automaticamente como proporção de pessoas "
        "inadimplentes, sem considerar a definição da fonte."
    )

    linhas.append("")
    linhas.append("=" * 75)
    linhas.append("FIM DO RELATÓRIO")
    linhas.append("=" * 75)

    salvar_relatorio(linhas)


# ============================================================
# 16. EXPORTAÇÃO PARA EXCEL
# ============================================================

def exportar_excel(resultados):

    print("\nEXPORTANDO RESULTADOS PARA EXCEL...")

    tabelas = {
        "Comparacao": resultados["comparacao"],
        "Serie Anual": resultados["serie"],
        "Populacao Adulta": resultados["populacao"],
        "Faixa Etaria": resultados["idade"],
        "Genero": resultados["genero"],
        "Genero Comparacao": resultados["genero_pivot"],
        "Faixa Renda": resultados["renda"],
        "Categorias Divida": resultados["categorias"],
        "Setor Financeiro": resultados["setor"],
        "Comprometimento": resultados["comprometimento"],
        "Renda por Faixa": resultados["renda_4"],
        "Correlacoes": resultados["correlacoes"],
        "Documentacao": resultados["documentacao"]
    }

    with pd.ExcelWriter(
        ARQUIVO_EXCEL,
        engine="openpyxl"
    ) as writer:

        for nome_aba, tabela in tabelas.items():

            tabela.to_excel(
                writer,
                sheet_name=nome_aba,
                index=False
            )

        # Formatação das planilhas.
        for planilha in writer.sheets.values():

            planilha.freeze_panes = "A2"

            if planilha.max_row > 1 and planilha.max_column > 0:
                planilha.auto_filter.ref = planilha.dimensions

            for coluna in planilha.columns:

                maior = max(
                    len(str(celula.value))
                    if celula.value is not None
                    else 0
                    for celula in coluna
                )

                letra = coluna[0].column_letter

                planilha.column_dimensions[letra].width = min(
                    maior + 2,
                    55
                )

    print(f"Planilha salva: {ARQUIVO_EXCEL}")


# ============================================================
# 17. EXECUÇÃO PRINCIPAL
# ============================================================

def main():

    print("=" * 70)
    print("INICIANDO ANÁLISE EXPLORATÓRIA DA SERASA")
    print("=" * 70)

    try:

        # 1. Importação.
        abas = carregar_dados()

        # 2. Tratamento.
        dados = tratar_dados(abas)

        # 3. Análises.
        comparacao = analisar_comparacao(
            dados["comparacao"]
        )

        (
            serie,
            correlacoes,
            primeiro_ano,
            ultimo_ano,
            crescimento,
            aumento
        ) = analisar_serie_anual(
            dados["serie"]
        )

        (
            primeiro_adulto,
            ultimo_adulto,
            variacao_adultos
        ) = analisar_populacao_adulta(
            dados["populacao"]
        )

        idade = analisar_idade(
            dados["idade"]
        )

        genero, genero_pivot = analisar_genero(
            dados["genero"]
        )

        renda, participacao_baixa_renda = analisar_renda(
            dados["renda"]
        )

        categorias, maior_categoria = analisar_categorias(
            dados["categorias"]
        )

        setor = analisar_setor(
            dados["setor"]
        )

        (
            comprometimento,
            renda_4,
            maior_comprometimento,
            menor_comprometimento
        ) = analisar_comprometimento(
            dados["comprometimento"],
            dados["renda_4"]
        )

        # Consolidar os resultados.
        resultados = {
            "comparacao": comparacao,
            "serie": serie,
            "populacao": dados["populacao"],
            "idade": idade,
            "genero": genero,
            "genero_pivot": genero_pivot,
            "renda": renda,
            "categorias": categorias,
            "setor": setor,
            "comprometimento": comprometimento,
            "renda_4": renda_4,
            "documentacao": dados["documentacao"],
            "correlacoes": correlacoes,
            "primeiro_ano": primeiro_ano,
            "ultimo_ano": ultimo_ano,
            "crescimento": crescimento,
            "aumento": aumento,
            "primeiro_adulto": primeiro_adulto,
            "ultimo_adulto": ultimo_adulto,
            "variacao_adultos": variacao_adultos,
            "participacao_baixa_renda": participacao_baixa_renda,
            "maior_categoria": maior_categoria,
            "maior_comprometimento": maior_comprometimento,
            "menor_comprometimento": menor_comprometimento
        }

        # 4. Gráficos.
        gerar_graficos(resultados)

        # 5. Relatório.
        gerar_relatorio(resultados)

        # 6. Excel.
        exportar_excel(resultados)

        # 7. Resumo no terminal.
        print("\n" + "=" * 70)
        print("ANÁLISE SERASA CONCLUÍDA!")
        print("=" * 70)

        col_inadimplentes = "Consumidores inadimplentes (milhões)"

        print(
            "\nConsumidores inadimplentes no início: "
            f"{formatar_numero(primeiro_ano[col_inadimplentes])} milhões"
        )

        print(
            "Consumidores inadimplentes no final: "
            f"{formatar_numero(ultimo_ano[col_inadimplentes])} milhões"
        )

        print(
            "Crescimento no período: "
            f"{formatar_percentual(crescimento)}"
        )

        if maior_categoria is not None:

            print(
                "Categoria de dívida mais representativa em 2026: "
                f"{maior_categoria['Categoria da dívida']}"
            )

            print(
                "Participação: "
                f"{formatar_percentual(maior_categoria['2026 (%)'])}"
            )

        print("\nARQUIVOS GERADOS:")

        print(f"- {ARQUIVO_EXCEL}")
        print(f"- {ARQUIVO_RELATORIO}")
        print(f"- {PASTA_GRAFICOS}")

        print("\nPrograma finalizado.")

    except FileNotFoundError as erro:

        print("\nERRO DE ARQUIVO:")
        print(erro)

    except Exception as erro:

        print("\nERRO DURANTE A ANÁLISE:")
        print(f"{type(erro).__name__}: {erro}")

        raise


if __name__ == "__main__":
    main()