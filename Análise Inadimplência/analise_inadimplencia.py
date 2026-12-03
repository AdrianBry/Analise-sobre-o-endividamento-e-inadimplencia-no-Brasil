# -*- coding: utf-8 -*-
"""
ANÁLISE DA INADIMPLÊNCIA BRASILEIRA

Objetivo:
    Tratar as bases estaduais e do Banco Central, realizar análises
    estatísticas e gerar arquivos Excel e TXT com os resultados.

Como executar:
    python analise_inadimplencia.py

Arquivos de entrada:
    dataset/base_inadimplencia.xlsx
    dataset/indicadores_bcb.xlsx

Pastas e arquivos gerados automaticamente:
    Relatorios_TXT/Relatorio_Analise.txt
    Resultados_Excel/Resultados_Analise.xlsx

Observação metodológica:
    A média das taxas estaduais é uma média simples das UFs e não deve
    ser interpretada como a taxa nacional oficial ponderada pela população.
"""

from pathlib import Path

import pandas as pd


# =============================================================================
# 1. CONFIGURAÇÕES GERAIS
# =============================================================================

# Pasta principal do projeto
PASTA_PROJETO = Path(__file__).resolve().parent

# Pasta onde ficam os arquivos de entrada
PASTA_DATASET = PASTA_PROJETO / "dataset"

# Pastas destinadas aos arquivos gerados
PASTA_RELATORIOS_TXT = PASTA_PROJETO / "Relatorios_TXT"
PASTA_RESULTADOS_EXCEL = PASTA_PROJETO / "Resultados_Excel"

# Arquivos de entrada
ARQUIVO_BASE = PASTA_DATASET / "base_inadimplencia.xlsx"
ARQUIVO_BCB = PASTA_DATASET / "indicadores_bcb.xlsx"

# Arquivos de saída
ARQUIVO_RESULTADO_EXCEL = (
    PASTA_RESULTADOS_EXCEL / "Resultados_Analise.xlsx"
)

ARQUIVO_RELATORIO_TXT = (
    PASTA_RELATORIOS_TXT / "Relatorio_Analise.txt"
)

# Colunas esperadas na base estadual.
COLUNAS_OBRIGATORIAS = [
    "Ano",
    "Unidade da Federação",
    "Taxa de Desocupação",
    "Inadimplência (%)",
    "Brasil (%)",
    "Diferença (p.p.)",
    "Índice de Gini",
    "População residente",
    "Rendimento médio mensal real domiciliar per capita (R$)",
]

# Colunas que devem ser convertidas para valores numéricos.
COLUNAS_NUMERICAS = [
    "Ano",
    "Taxa de Desocupação",
    "Inadimplência (%)",
    "Brasil (%)",
    "Diferença (p.p.)",
    "Índice de Gini",
    "População residente",
    "Rendimento médio mensal real domiciliar per capita (R$)",
]

# Lista das 27 Unidades da Federação.
ESTADOS_VALIDOS = {
    "Acre",
    "Alagoas",
    "Amapá",
    "Amazonas",
    "Bahia",
    "Ceará",
    "Distrito Federal",
    "Espírito Santo",
    "Goiás",
    "Maranhão",
    "Mato Grosso",
    "Mato Grosso do Sul",
    "Minas Gerais",
    "Pará",
    "Paraíba",
    "Paraná",
    "Pernambuco",
    "Piauí",
    "Rio de Janeiro",
    "Rio Grande do Norte",
    "Rio Grande do Sul",
    "Rondônia",
    "Roraima",
    "Santa Catarina",
    "São Paulo",
    "Sergipe",
    "Tocantins",
}

# Associação entre cada Unidade da Federação e sua região.
REGIOES_POR_ESTADO = {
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

    "Distrito Federal": "Centro-Oeste",
    "Goiás": "Centro-Oeste",
    "Mato Grosso": "Centro-Oeste",
    "Mato Grosso do Sul": "Centro-Oeste",

    "Espírito Santo": "Sudeste",
    "Minas Gerais": "Sudeste",
    "Rio de Janeiro": "Sudeste",
    "São Paulo": "Sudeste",

    "Paraná": "Sul",
    "Rio Grande do Sul": "Sul",
    "Santa Catarina": "Sul",
}

# =============================================================================
# 2. FUNÇÕES AUXILIARES
# =============================================================================

def exibir_titulo(titulo: str) -> None:
    """Exibe um título padronizado no terminal."""
    print("\n" + "=" * 70)
    print(titulo)
    print("=" * 70)


def converter_para_numero(serie: pd.Series) -> pd.Series:
    """
    Converte uma coluna para formato numérico.

    Trata valores decimais com vírgula, símbolos de porcentagem e células
    vazias. Valores que não puderem ser convertidos ficam como NaN.
    """
    valores = serie.astype("string").str.strip()
    valores = valores.str.replace("%", "", regex=False)
    valores = valores.str.replace(",", ".", regex=False)
    valores = valores.replace({
        "": pd.NA,
        "nan": pd.NA,
        "None": pd.NA,
        "<NA>": pd.NA,
    })

    return pd.to_numeric(valores, errors="coerce")


def validar_arquivo(caminho: Path) -> None:
    """Interrompe a execução caso um arquivo obrigatório não exista."""
    if not caminho.exists():
        raise FileNotFoundError(
            f"Arquivo não encontrado: {caminho}\n"
            "Verifique se ele está na mesma pasta deste programa."
        )


# =============================================================================
# 3. IMPORTAÇÃO E TRATAMENTO DA BASE ESTADUAL
# =============================================================================

def carregar_base_estadual(caminho: Path) -> tuple[pd.DataFrame, int]:
    """
    Importa, valida e trata a base estadual.

    Retorna:
        - DataFrame com os registros válidos das 27 UFs;
        - quantidade de linhas removidas por não representarem uma UF válida.
    """
    exibir_titulo("IMPORTAÇÃO DA BASE ESTADUAL")
    validar_arquivo(caminho)

    # A planilha original possui o cabeçalho na segunda linha.
    base = pd.read_excel(caminho, sheet_name="Tabela1", header=1)

    # Remove colunas vazias criadas durante a exportação da planilha.
    base = base.loc[
        :, ~base.columns.astype(str).str.startswith("Unnamed")
    ].copy()

    # Padroniza os nomes das colunas para evitar diferenças de espaços.
    base.columns = (
        base.columns.astype(str)
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
    )

    colunas_faltantes = [
        coluna for coluna in COLUNAS_OBRIGATORIAS
        if coluna not in base.columns
    ]

    if colunas_faltantes:
        raise ValueError(
            "A base estadual não contém todas as colunas necessárias.\n"
            f"Colunas ausentes: {colunas_faltantes}\n"
            f"Colunas encontradas: {base.columns.tolist()}"
        )

    # Converte as variáveis quantitativas para números.
    for coluna in COLUNAS_NUMERICAS:
        base[coluna] = converter_para_numero(base[coluna])

    # Padroniza o texto dos nomes das Unidades da Federação.
    base["Unidade da Federação"] = (
        base["Unidade da Federação"].astype("string").str.strip()
    )

    # Registra e remove linhas que não correspondem a uma das 27 UFs.
    linhas_invalidas = ~base["Unidade da Federação"].isin(ESTADOS_VALIDOS)
    quantidade_invalidas = int(linhas_invalidas.sum())
    base = base.loc[~linhas_invalidas].copy()

    # Remove apenas registros sem os campos essenciais para a análise.
    base = base.dropna(
        subset=["Ano", "Unidade da Federação", "Inadimplência (%)"]
    ).copy()

    base["Ano"] = base["Ano"].astype(int)

    # Adiciona a região geográfica de cada estado.
    base["Região"] = base["Unidade da Federação"].map(REGIOES_POR_ESTADO)

    # Ordena os dados para facilitar conferência e leitura.
    base = base.sort_values(
        ["Ano", "Unidade da Federação"]
    ).reset_index(drop=True)

    print(f"Registros válidos: {len(base)}")
    print(f"Linhas removidas por não serem UFs: {quantidade_invalidas}")
    print(f"Estados identificados: {base['Unidade da Federação'].nunique()}")
    print(f"Anos disponíveis: {sorted(base['Ano'].unique().tolist())}")

    return base, quantidade_invalidas


# =============================================================================
# 4. IMPORTAÇÃO E TRATAMENTO DOS INDICADORES DO BANCO CENTRAL
# =============================================================================

def localizar_cabecalho_bcb(planilha: pd.DataFrame) -> int:
    """
    Localiza automaticamente a linha de cabeçalho da planilha do BCB.

    Procura, nas primeiras 30 linhas, uma linha que contenha os termos
    Data, Comprometimento e Endividamento.
    """
    for indice in range(min(30, len(planilha))):
        valores = (
            planilha.iloc[indice]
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
        "Não foi possível localizar o cabeçalho da planilha do BCB. "
        "Verifique se existem colunas de Data, Comprometimento e Endividamento."
    )


def carregar_indicadores_bcb(caminho: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Importa a série mensal do BCB e cria uma segunda base apenas com setembro.

    Caso haja mais de um registro para setembro em determinado ano,
    calcula a média dos registros daquele mês.
    """
    exibir_titulo("IMPORTAÇÃO DOS INDICADORES DO BANCO CENTRAL")
    validar_arquivo(caminho)

    planilha_original = pd.read_excel(caminho, header=None)
    linha_cabecalho = localizar_cabecalho_bcb(planilha_original)

    # Separa os dados da linha identificada como cabeçalho.
    nomes_colunas = (
        planilha_original.iloc[linha_cabecalho]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.replace(r"\s+", " ", regex=True)
    )

    base_bcb = planilha_original.iloc[linha_cabecalho + 1:].copy()
    base_bcb.columns = nomes_colunas

    # Remove colunas sem nome, duplicadas ou completamente vazias.
    base_bcb = base_bcb.loc[:, base_bcb.columns != ""]
    base_bcb = base_bcb.loc[:, ~base_bcb.columns.duplicated()]
    base_bcb = base_bcb.loc[
        :, ~base_bcb.columns.astype(str).str.lower().str.startswith("unnamed")
    ]
    base_bcb = base_bcb.dropna(how="all").reset_index(drop=True)

    # Identifica os nomes originais das colunas necessárias.
    coluna_data = next(
        (coluna for coluna in base_bcb.columns
         if str(coluna).strip().lower() == "data"),
        None,
    )

    coluna_comprometimento = next(
        (coluna for coluna in base_bcb.columns
         if "comprometimento" in str(coluna).lower()),
        None,
    )

    coluna_endividamento = next(
        (coluna for coluna in base_bcb.columns
         if "endividamento" in str(coluna).lower()),
        None,
    )

    if not all([
        coluna_data,
        coluna_comprometimento,
        coluna_endividamento,
    ]):
        raise ValueError(
            "Não foram identificadas todas as colunas necessárias na base BCB. "
            f"Colunas encontradas: {base_bcb.columns.tolist()}"
        )

    # Mantém somente as três variáveis utilizadas no estudo.
    base_bcb = base_bcb[
        [coluna_data, coluna_comprometimento, coluna_endividamento]
    ].copy()

    base_bcb.columns = [
        "Data",
        "Comprometimento (%)",
        "Endividamento (%)",
    ]

    # Converte datas e indicadores.
    base_bcb["Data"] = pd.to_datetime(
        base_bcb["Data"], errors="coerce", dayfirst=True
    )
    base_bcb = base_bcb.dropna(subset=["Data"]).copy()

    for coluna in ["Comprometimento (%)", "Endividamento (%)"]:
        base_bcb[coluna] = converter_para_numero(base_bcb[coluna])

    base_bcb["Ano"] = base_bcb["Data"].dt.year
    base_bcb = base_bcb.sort_values("Data").reset_index(drop=True)

    # Filtra setembro e calcula uma média por ano.
    base_setembro = base_bcb.loc[
        base_bcb["Data"].dt.month == 9
    ].copy()

    base_setembro = (
        base_setembro.groupby("Ano", as_index=False)
        .agg({
            "Comprometimento (%)": "mean",
            "Endividamento (%)": "mean",
        })
        .sort_values("Ano")
        .reset_index(drop=True)
    )

    print(f"Linha do cabeçalho identificada: {linha_cabecalho + 1}")
    print(f"Registros mensais válidos: {len(base_bcb)}")
    print(f"Anos com dados de setembro: {base_setembro['Ano'].nunique()}")

    return base_bcb, base_setembro


# =============================================================================
# 5. ANÁLISES ESTATÍSTICAS
# =============================================================================

def calcular_analises(
    base: pd.DataFrame,
    bcb_mensal: pd.DataFrame,
    bcb_setembro: pd.DataFrame,
    linhas_invalidas: int,
) -> dict:
    """
    Executa as análises e organiza os resultados em um dicionário.

    A organização em um único objeto facilita a exportação dos resultados
    para Excel e TXT, evitando repetir cálculos em diferentes partes do código.
    """
    exibir_titulo("VERIFICAÇÃO E ANÁLISE DOS DADOS")

    # Informações gerais da base.
    total_registros = len(base)
    total_duplicadas = int(base.duplicated().sum())
    total_vazios = int(base.isna().sum().sum())
    duplicados_estado_ano = int(
        base.duplicated(subset=["Ano", "Unidade da Federação"]).sum()
    )

    ausentes_por_coluna = (
        base.isna().sum().rename_axis("Coluna")
        .reset_index(name="Valores Ausentes")
    )

    percentual_ausentes = (
        base.isna().mean().mul(100).rename_axis("Coluna")
        .reset_index(name="Percentual de Ausência (%)")
    )

    ausentes_bcb = (
        bcb_mensal.isna().mean().mul(100).rename_axis("Coluna")
        .reset_index(name="Percentual de Ausência (%)")
    )

    quantidade_estados = base["Unidade da Federação"].nunique()
    quantidade_anos = base["Ano"].nunique()
    anos_analisados = sorted(base["Ano"].unique().tolist())
    ultimo_ano = int(base["Ano"].max())

    # Estatísticas descritivas da inadimplência.
    inadimplencia = base["Inadimplência (%)"]
    estatisticas = inadimplencia.describe()

    media_inadimplencia = inadimplencia.mean()
    mediana_inadimplencia = inadimplencia.median()
    menor_inadimplencia = inadimplencia.min()
    maior_inadimplencia = inadimplencia.max()
    desvio_inadimplencia = inadimplencia.std()

    # Ranking estadual do ano mais recente.
    dados_ultimo_ano = base.loc[base["Ano"] == ultimo_ano].copy()

    ranking_estados = dados_ultimo_ano.sort_values(
        "Inadimplência (%)", ascending=False
    ).reset_index(drop=True)

    ranking_estados["Posição"] = (
        ranking_estados["Inadimplência (%)"]
        .rank(method="min", ascending=False)
        .astype(int)
    )

    ranking_estados = ranking_estados[
        [
            "Posição",
            "Unidade da Federação",
            "Inadimplência (%)",
            "Brasil (%)",
            "Diferença (p.p.)",
        ]
    ]

    menores_estados = dados_ultimo_ano.sort_values(
        "Inadimplência (%)", ascending=True
    ).reset_index(drop=True)

    # Compara cada UF com a taxa nacional informada na própria base.
    acima_brasil = dados_ultimo_ano.loc[
        dados_ultimo_ano["Inadimplência (%)"] > dados_ultimo_ano["Brasil (%)"]
    ].copy()

    abaixo_brasil = dados_ultimo_ano.loc[
        dados_ultimo_ano["Inadimplência (%)"] < dados_ultimo_ano["Brasil (%)"]
    ].copy()

    quantidade_acima_brasil = len(acima_brasil)
    quantidade_abaixo_brasil = len(abaixo_brasil)
    media_brasil = dados_ultimo_ano["Brasil (%)"].mean()

    # Evolução anual: média simples das taxas das UFs em cada ano.
    evolucao_anual = (
        base.groupby("Ano")
        .agg(
            Media_Estados=("Inadimplência (%)", "mean"),
            Mediana=("Inadimplência (%)", "median"),
            Maior_Taxa=("Inadimplência (%)", "max"),
            Menor_Taxa=("Inadimplência (%)", "min"),
            Brasil=("Brasil (%)", "mean"),
        )
        .reset_index()
    )

    evolucao_anual["Variação (p.p.)"] = (
        evolucao_anual["Media_Estados"].diff()
    )
    evolucao_anual["Variação (%)"] = (
        evolucao_anual["Media_Estados"].pct_change() * 100
    )

    # Integra a média estadual com os indicadores nacionais do BCB.
    comparacao_bcb = evolucao_anual[
        ["Ano", "Media_Estados"]
    ].merge(bcb_setembro, on="Ano", how="inner")

    comparacao_bcb = comparacao_bcb.sort_values("Ano").reset_index(drop=True)

    comparacao_bcb["Variação Inadimplência (p.p.)"] = (
        comparacao_bcb["Media_Estados"].diff()
    )
    comparacao_bcb["Variação Comprometimento (p.p.)"] = (
        comparacao_bcb["Comprometimento (%)"].diff()
    )
    comparacao_bcb["Variação Endividamento (p.p.)"] = (
        comparacao_bcb["Endividamento (%)"].diff()
    )

    # Correlações entre a média simples estadual e os indicadores nacionais.
    colunas_correlacao_bcb = [
        "Media_Estados",
        "Comprometimento (%)",
        "Endividamento (%)",
    ]

    correlacao_bcb_pearson = comparacao_bcb[
        colunas_correlacao_bcb
    ].corr(method="pearson", min_periods=3)

    correlacao_bcb_spearman = comparacao_bcb[
        colunas_correlacao_bcb
    ].corr(method="spearman", min_periods=3)

    # Variação entre o primeiro e o último registro disponível de cada UF.
    evolucao_estado = (
        base.pivot_table(
            index="Unidade da Federação",
            columns="Ano",
            values="Inadimplência (%)",
            aggfunc="mean",
        )
        .reset_index()
    )

    variacao_estado = (
        base.sort_values(["Unidade da Federação", "Ano"])
        .groupby("Unidade da Federação")
        .agg(
            Primeiro_Ano=("Ano", "first"),
            Ultimo_Ano=("Ano", "last"),
            Inadimplência_Inicial=("Inadimplência (%)", "first"),
            Inadimplência_Final=("Inadimplência (%)", "last"),
        )
        .reset_index()
    )

    variacao_estado["Variação (p.p.)"] = (
        variacao_estado["Inadimplência_Final"]
        - variacao_estado["Inadimplência_Inicial"]
    )

    variacao_estado = variacao_estado.sort_values(
        "Variação (p.p.)", ascending=False
    )

    # Estatísticas agrupadas por região.
    inadimplencia_regiao = (
        base.groupby("Região")
        .agg(
            Media_Inadimplencia=("Inadimplência (%)", "mean"),
            Mediana=("Inadimplência (%)", "median"),
            Maior_Taxa=("Inadimplência (%)", "max"),
            Menor_Taxa=("Inadimplência (%)", "min"),
            Quantidade_Estados=("Unidade da Federação", "nunique"),
        )
        .reset_index()
        .sort_values("Media_Inadimplencia", ascending=False)
    )

    # Evolução anual dos indicadores socioeconômicos.
    desocupacao = (
        base.groupby("Ano")
        .agg(
            Media_Desocupacao=("Taxa de Desocupação", "mean"),
            Media_Inadimplencia=("Inadimplência (%)", "mean"),
        )
        .reset_index()
    )

    renda = (
        base.groupby("Ano")
        .agg(
            Media_Renda=(
                "Rendimento médio mensal real domiciliar per capita (R$)",
                "mean",
            ),
            Media_Inadimplencia=("Inadimplência (%)", "mean"),
        )
        .reset_index()
    )

    gini = (
        base.groupby("Ano")
        .agg(
            Media_Gini=("Índice de Gini", "mean"),
            Media_Inadimplencia=("Inadimplência (%)", "mean"),
        )
        .reset_index()
    )

    # Correlações entre as variáveis estaduais.
    correlacao_desocupacao = base[
        ["Taxa de Desocupação", "Inadimplência (%)"]
    ].corr(method="pearson")

    correlacao_renda = base[
        [
            "Rendimento médio mensal real domiciliar per capita (R$)",
            "Inadimplência (%)",
        ]
    ].corr(method="pearson")

    correlacao_gini = base[
        ["Índice de Gini", "Inadimplência (%)"]
    ].corr(method="pearson")

    colunas_correlacao = [
        "Taxa de Desocupação",
        "Inadimplência (%)",
        "Índice de Gini",
        "Rendimento médio mensal real domiciliar per capita (R$)",
        "População residente",
    ]

    matriz_correlacao = base[colunas_correlacao].corr(method="pearson")
    matriz_spearman = base[colunas_correlacao].corr(method="spearman")

    print(f"Registros analisados: {total_registros}")
    print(f"Estados: {quantidade_estados}")
    print(f"Período: {min(anos_analisados)} a {ultimo_ano}")
    print(f"Média de inadimplência: {media_inadimplencia:.3f}%")
    print(f"Anos comparados com o BCB: {len(comparacao_bcb)}")

    return {
        "total_registros": total_registros,
        "total_duplicadas": total_duplicadas,
        "total_vazios": total_vazios,
        "duplicados_estado_ano": duplicados_estado_ano,
        "linhas_invalidas": linhas_invalidas,
        "ausentes_por_coluna": ausentes_por_coluna,
        "percentual_ausentes": percentual_ausentes,
        "ausentes_bcb": ausentes_bcb,
        "quantidade_estados": quantidade_estados,
        "quantidade_anos": quantidade_anos,
        "anos_analisados": anos_analisados,
        "ultimo_ano": ultimo_ano,
        "estatisticas": estatisticas,
        "media_inadimplencia": media_inadimplencia,
        "mediana_inadimplencia": mediana_inadimplencia,
        "menor_inadimplencia": menor_inadimplencia,
        "maior_inadimplencia": maior_inadimplencia,
        "desvio_inadimplencia": desvio_inadimplencia,
        "ranking_estados": ranking_estados,
        "menores_estados": menores_estados,
        "acima_brasil": acima_brasil,
        "abaixo_brasil": abaixo_brasil,
        "quantidade_acima_brasil": quantidade_acima_brasil,
        "quantidade_abaixo_brasil": quantidade_abaixo_brasil,
        "media_brasil": media_brasil,
        "evolucao_anual": evolucao_anual,
        "comparacao_bcb": comparacao_bcb,
        "anos_comparacao_bcb": len(comparacao_bcb),
        "correlacao_bcb_pearson": correlacao_bcb_pearson,
        "correlacao_bcb_spearman": correlacao_bcb_spearman,
        "evolucao_estado": evolucao_estado,
        "variacao_estado": variacao_estado,
        "inadimplencia_regiao": inadimplencia_regiao,
        "desocupacao": desocupacao,
        "renda": renda,
        "gini": gini,
        "correlacao_desocupacao": correlacao_desocupacao,
        "correlacao_renda": correlacao_renda,
        "correlacao_gini": correlacao_gini,
        "matriz_correlacao": matriz_correlacao,
        "matriz_spearman": matriz_spearman,
    }


# =============================================================================
# 6. EXPORTAÇÃO DOS RESULTADOS PARA EXCEL
# =============================================================================

def exportar_excel(
    caminho: Path,
    base: pd.DataFrame,
    bcb_mensal: pd.DataFrame,
    bcb_setembro: pd.DataFrame,
    resultados: dict,
) -> None:
    """Salva as bases tratadas e as tabelas de análise em diferentes abas."""
    exibir_titulo("EXPORTAÇÃO DOS RESULTADOS PARA EXCEL")

    # Cada item associa o nome da aba ao respectivo DataFrame.
    tabelas = {
        "Base Tratada": base,
        "Estatísticas": resultados["estatisticas"].to_frame("Resultado"),
        "Ranking Estados": resultados["ranking_estados"],
        "Menores Inadimplências": resultados["menores_estados"],
        "Acima Brasil": resultados["acima_brasil"],
        "Abaixo Brasil": resultados["abaixo_brasil"],
        "Evolução Anual": resultados["evolucao_anual"],
        "BCB Mensal": bcb_mensal,
        "BCB Setembro": bcb_setembro,
        "Comparação BCB": resultados["comparacao_bcb"],
        "BCB Pearson": resultados["correlacao_bcb_pearson"],
        "BCB Spearman": resultados["correlacao_bcb_spearman"],
        "Evolução Estados": resultados["evolucao_estado"],
        "Variação Estados": resultados["variacao_estado"],
        "Análise Regional": resultados["inadimplencia_regiao"],
        "Desocupação": resultados["desocupacao"],
        "Renda": resultados["renda"],
        "Gini": resultados["gini"],
        "Correlação Pearson": resultados["matriz_correlacao"],
        "Correlação Spearman": resultados["matriz_spearman"],
        "Dados Ausentes": resultados["percentual_ausentes"],
        "Dados Ausentes BCB": resultados["ausentes_bcb"],
    }

    with pd.ExcelWriter(caminho, engine="openpyxl") as escritor:
        for nome_aba, tabela in tabelas.items():
            # Tabelas com índice significativo (estatísticas e matrizes)
            # mantêm o índice; as demais são exportadas sem ele.
            manter_indice = nome_aba in {
                "Estatísticas",
                "BCB Pearson",
                "BCB Spearman",
                "Correlação Pearson",
                "Correlação Spearman",
            }

            tabela.to_excel(
                escritor,
                sheet_name=nome_aba,
                index=manter_indice,
            )

    print(f"Planilha gerada: {caminho.name}")


# =============================================================================
# 7. GERAÇÃO DO RELATÓRIO EM TEXTO
# =============================================================================

def exportar_relatorio_txt(
    caminho: Path,
    base: pd.DataFrame,
    resultados: dict,
) -> None:
    """Gera um relatório textual com os principais resultados da análise."""
    exibir_titulo("GERAÇÃO DO RELATÓRIO TXT")

    def adicionar_tabela(arquivo, tabela: pd.DataFrame) -> None:
        """Escreve uma tabela do pandas no arquivo de relatório."""
        arquivo.write(tabela.to_string(index=False))
        arquivo.write("\n\n")

    with open(caminho, "w", encoding="utf-8") as relatorio:
        relatorio.write("RELATÓRIO DE ANÁLISE DA INADIMPLÊNCIA BRASILEIRA\n")
        relatorio.write("=" * 75 + "\n\n")

        # 1. Informações gerais da base.
        relatorio.write("1. INFORMAÇÕES GERAIS\n")
        relatorio.write("-" * 75 + "\n")
        relatorio.write(f"Total de registros: {resultados['total_registros']}\n")
        relatorio.write(f"Quantidade de estados: {resultados['quantidade_estados']}\n")
        relatorio.write(f"Quantidade de anos: {resultados['quantidade_anos']}\n")
        relatorio.write(
            f"Período analisado: {base['Ano'].min()} a {resultados['ultimo_ano']}\n"
        )
        relatorio.write(f"Linhas inválidas removidas: {resultados['linhas_invalidas']}\n")
        relatorio.write(f"Linhas duplicadas: {resultados['total_duplicadas']}\n")
        relatorio.write(f"Duplicidades de estado e ano: {resultados['duplicados_estado_ano']}\n")
        relatorio.write(f"Células vazias: {resultados['total_vazios']}\n\n")

        # 2. Estatísticas gerais.
        relatorio.write("2. ESTATÍSTICAS DA INADIMPLÊNCIA\n")
        relatorio.write("-" * 75 + "\n")
        relatorio.write(f"Média: {resultados['media_inadimplencia']:.2f}%\n")
        relatorio.write(f"Mediana: {resultados['mediana_inadimplencia']:.2f}%\n")
        relatorio.write(f"Menor taxa: {resultados['menor_inadimplencia']:.2f}%\n")
        relatorio.write(f"Maior taxa: {resultados['maior_inadimplencia']:.2f}%\n")
        relatorio.write(f"Desvio padrão: {resultados['desvio_inadimplencia']:.2f}\n\n")

        # 3. Ranking do último ano.
        relatorio.write(f"3. RANKING DOS ESTADOS - {resultados['ultimo_ano']}\n")
        relatorio.write("-" * 75 + "\n")
        adicionar_tabela(relatorio, resultados["ranking_estados"])

        # 4. Comparação com o indicador nacional.
        relatorio.write("4. COMPARAÇÃO COM A TAXA NACIONAL\n")
        relatorio.write("-" * 75 + "\n")
        relatorio.write(f"Taxa nacional informada na base: {resultados['media_brasil']:.2f}%\n")
        relatorio.write(
            f"Estados acima da taxa nacional: {resultados['quantidade_acima_brasil']}\n"
        )
        relatorio.write(
            f"Estados abaixo da taxa nacional: {resultados['quantidade_abaixo_brasil']}\n\n"
        )

        # 5. Evolução anual.
        relatorio.write("5. EVOLUÇÃO ANUAL\n")
        relatorio.write("-" * 75 + "\n")
        adicionar_tabela(relatorio, resultados["evolucao_anual"])

        # 6. Comparação com o Banco Central.
        relatorio.write("6. COMPARAÇÃO COM OS INDICADORES DO BANCO CENTRAL\n")
        relatorio.write("-" * 75 + "\n")
        relatorio.write(
            "Os indicadores do BCB foram filtrados para setembro de cada ano.\n"
        )
        relatorio.write(
            "A inadimplência corresponde à média simples das taxas das UFs.\n"
        )
        relatorio.write(
            f"Quantidade de anos comparados: {resultados['anos_comparacao_bcb']}\n\n"
        )
        adicionar_tabela(relatorio, resultados["comparacao_bcb"])

        relatorio.write("Correlação de Pearson:\n")
        relatorio.write(resultados["correlacao_bcb_pearson"].to_string())
        relatorio.write("\n\nCorrelação de Spearman:\n")
        relatorio.write(resultados["correlacao_bcb_spearman"].to_string())
        relatorio.write("\n\n")

        # 7. Análise regional.
        relatorio.write("7. ANÁLISE POR REGIÃO\n")
        relatorio.write("-" * 75 + "\n")
        adicionar_tabela(relatorio, resultados["inadimplencia_regiao"])

        # 8. Matrizes de correlação estadual.
        relatorio.write("8. CORRELAÇÕES ENTRE OS INDICADORES ESTADUAIS\n")
        relatorio.write("-" * 75 + "\n")
        relatorio.write("Pearson:\n")
        relatorio.write(resultados["matriz_correlacao"].to_string())
        relatorio.write("\n\nSpearman:\n")
        relatorio.write(resultados["matriz_spearman"].to_string())
        relatorio.write("\n\n")

        # 9. Observações metodológicas.
        relatorio.write("9. OBSERVAÇÕES METODOLÓGICAS\n")
        relatorio.write("-" * 75 + "\n")
        observacoes = [
            "As médias estaduais são médias simples e não equivalem necessariamente "
            "à taxa nacional ponderada pela população.",
            "Os indicadores do Banco Central são nacionais e foram filtrados para setembro.",
            "A comparação com o BCB considera somente os anos presentes nas duas bases.",
            "A média simples das 27 UFs atribui o mesmo peso a cada estado, "
            "independentemente de sua população.",
            "As correlações indicam associações estatísticas e não comprovam "
            "relações de causa e efeito.",
            "A comparação com o BCB possui uma observação anual por ano; "
            "suas correlações devem ser interpretadas com cautela.",
            "Valores ausentes foram preservados e não foram preenchidos artificialmente.",
            "As correlações utilizam os pares de observações disponíveis para cada variável.",
        ]

        for observacao in observacoes:
            relatorio.write(f"{observacao}\n\n")

        relatorio.write("FIM DO RELATÓRIO\n")

    print(f"Relatório gerado: {caminho.name}")


# =============================================================================
# 8. FUNÇÃO PRINCIPAL
# =============================================================================

def main() -> None:
    """
    Coordena a execução do programa.

    A função principal mantém uma sequência clara:
    importação, tratamento, análise e exportação dos resultados.
    """
    print("\nINICIANDO ANÁLISE DA INADIMPLÊNCIA BRASILEIRA")


    # Cria automaticamente as pastas de saída, caso não existam.
    PASTA_RELATORIOS_TXT.mkdir(parents=True, exist_ok=True)
    PASTA_RESULTADOS_EXCEL.mkdir(parents=True, exist_ok=True)

    # Etapa 1: importar e tratar as bases.
    base_estadual, linhas_invalidas = carregar_base_estadual(ARQUIVO_BASE)

    bcb_mensal, bcb_setembro = carregar_indicadores_bcb(ARQUIVO_BCB)

    # Etapa 2: executar as análises estatísticas.
    resultados = calcular_analises(
        base=base_estadual,
        bcb_mensal=bcb_mensal,
        bcb_setembro=bcb_setembro,
        linhas_invalidas=linhas_invalidas,
    )

    # Etapa 3: exportar as tabelas e o relatório.
    exportar_excel(
        caminho=ARQUIVO_RESULTADO_EXCEL,
        base=base_estadual,
        bcb_mensal=bcb_mensal,
        bcb_setembro=bcb_setembro,
        resultados=resultados,
    )

    exportar_relatorio_txt(
        caminho=ARQUIVO_RELATORIO_TXT,
        base=base_estadual,
        resultados=resultados,
    )

    # Etapa 4: apresentar um resumo no terminal.
    exibir_titulo("ANÁLISE CONCLUÍDA")

    print(f"Arquivo Excel: {ARQUIVO_RESULTADO_EXCEL.name}")
    print(f"Relatório TXT: {ARQUIVO_RELATORIO_TXT.name}")
    print(f"Registros analisados: {resultados['total_registros']}")
    print(f"Estados analisados: {resultados['quantidade_estados']}")
    print(
        f"Período: {base_estadual['Ano'].min()} a "
        f"{resultados['ultimo_ano']}"
    )
    print(
        "Média de inadimplência: "
        f"{resultados['media_inadimplencia']:.2f}%"
    )
    print(
        "Taxa nacional no último ano: "
        f"{resultados['media_brasil']:.2f}%"
    )
    print(
        "Anos comparados com o BCB: "
        f"{resultados['anos_comparacao_bcb']}"
    )
    print("\nArquivos salvos na pasta do projeto.")


# Este bloco impede que o programa seja executado automaticamente
# quando for importado por outro arquivo Python.
if __name__ == "__main__":
    try:
        main()
    except Exception as erro:
        print("\nERRO DURANTE A EXECUÇÃO")
        print(f"{type(erro).__name__}: {erro}")
        raise
