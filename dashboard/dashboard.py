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

# Localização das bases de dados
PASTA_DATASET = (
    PASTA_RAIZ
    / "Análise Inadimplência"
    / "dataset"
)

# Arquivos de entrada
ARQ_BASE = PASTA_DATASET / "base_inadimplencia.xlsx"
ARQ_BCB = PASTA_DATASET / "indicadores_bcb.xlsx"
# A planilha PEIC fica em uma pasta própria, conforme a estrutura do projeto:
# Programa Py 7/Análise PEIC/Resultados_Excel/Resultados_PEIC.xlsx
# Mantemos caminhos alternativos para instalações que usem outra organização.
ARQ_PEIC_CANDIDATOS = [
    PASTA_RAIZ / "Análise PEIC" / "Resultados_Excel" / "Resultados_PEIC.xlsx",
    PASTA_RAIZ / "Análise PEIC" / "Resultados_Excel" / "Resultados PEIC.xlsx",
    PASTA_RAIZ / "Análise Inadimplência" / "dataset" / "Resultados_PEIC.xlsx",
    PASTA_RAIZ / "Análise Inadimplência" / "dataset" / "Resultados PEIC.xlsx",
]
ARQ_PEIC = next(
    (arquivo for arquivo in ARQ_PEIC_CANDIDATOS if arquivo.exists()),
    ARQ_PEIC_CANDIDATOS[0],
)

AZUL = "#17365D"
AZUL_ESCURO = "#064B52"
VERDE = "#159A9C"
LARANJA = "#F15A24"
CINZA = "#5B6573"
VERMELHO = "#C0392B"

# Cores utilizadas pelo módulo Serasa
PETROLEO = "#064B52"
ROXO = "#7B61A8"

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

UFS = set(REGIOES)

ORDEM_REGIOES = [
    "Norte",
    "Nordeste",
    "Centro-Oeste",
    "Sudeste",
    "Sul",
]

CORES_REGIOES = {
    "Norte": "#17365D",
    "Nordeste": "#159A9C",
    "Centro-Oeste": "#F15A24",
    "Sudeste": "#7B61A8",
    "Sul": "#64748B",
}

COLUNA_RENDA = (
    "Rendimento médio mensal real domiciliar per capita (R$)"
)

COLUNAS_NUMERICAS_BASE = [
    "Ano",
    "Taxa de Desocupação",
    "Inadimplência (%)",
    "Brasil (%)",
    "Diferença (p.p.)",
    "Índice de Gini",
    "População residente",
    COLUNA_RENDA,
]

COLUNAS_BCB = [
    "Comprometimento (%)",
    "Endividamento (%)",
]

ANOS_INICIO = 2016
ANOS_FIM = 2025


# =============================================================================
# 2. CONFIGURAÇÃO VISUAL
# =============================================================================

def configurar_pagina():
    """Configura a página e o estilo visual do Streamlit."""

    st.set_page_config(
        page_title="Inadimplência no Brasil",
        page_icon="📊",
        layout="wide",
    )

    st.markdown(
        """
        <style>
        .stApp {
            background: #F7F9FB;
        }

        .main-title {
            font-size: 32px;
            font-weight: 700;
            color: #17365D;
            margin-bottom: 0;
        }

        .subtitle {
            font-size: 14px;
            color: #5B6573;
            margin: 2px 0 20px;
        }

        .dashboard-card {
            background: #fff;
            border: 1px solid #E2E8EE;
            border-radius: 12px;
            padding: 17px 18px;
            min-height: 108px;
            box-shadow: 0 2px 8px rgba(0,0,0,.04);
        }

        .card-title {
            font-size: 11px;
            font-weight: 700;
            letter-spacing: .4px;
            margin-bottom: 7px;
        }

        .card-value {
            font-size: 27px;
            line-height: 1.1;
            font-weight: 700;
            color: #1D3548;
        }

        .card-meta {
            font-size: 11px;
            color: #6B7280;
            margin-top: 7px;
        }

        .section-title {
            font-size: 19px;
            font-weight: 700;
            color: #222;
            margin: 20px 0 3px;
        }

        .section-subtitle {
            font-size: 11px;
            color: #6B7280;
            margin-bottom: 10px;
        }

        div[data-testid="stMetric"] {
            background: white;
            border: 1px solid #E2E8EE;
            padding: 12px;
            border-radius: 10px;
        }

        section[data-testid="stSidebar"] {
            background: #fff;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def criar_menu_navegacao():
    """Cria o menu principal para alternar entre os módulos."""

    st.sidebar.title("📊 Painel de Análises")
    st.sidebar.caption("Selecione a análise que deseja visualizar.")

    pagina = st.sidebar.radio(
        "Navegação",
        [
            "Inadimplência",
            "PEIC",
            "Serasa",
        ],
        index=0,
        key="seletor_pagina_dashboard",
    )

    st.sidebar.divider()

    return pagina

# =============================================================================
# 3. FUNÇÕES AUXILIARES
# =============================================================================

def normalizar_texto(valor):
    """Remove acentos e padroniza texto para comparação."""

    texto = str(valor).strip().lower()

    texto = unicodedata.normalize(
        "NFKD",
        texto,
    )

    return "".join(
        caractere
        for caractere in texto
        if not unicodedata.combining(caractere)
    )


def converter_numero(valor):
    """
    Converte números em formatos numéricos ou textuais para float.

    Exemplos:
        1.234,56 -> 1234.56
        12,5%    -> 12.5
        R$ 1.500 -> 1500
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

    if texto in ("", "-", "nan", "None"):
        return np.nan

    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")

    return pd.to_numeric(texto, errors="coerce")


def classificar_periodo(ano):
    """Classifica os anos nos períodos definidos para o estudo."""

    if 2016 <= ano <= 2019:
        return "Pré-pandemia"

    if 2020 <= ano <= 2021:
        return "Pandemia"

    if 2022 <= ano <= 2025:
        return "Pós-período crítico"

    return "Fora do período"


def formatar_percentual(valor, casas=2):
    """Formata um percentual com vírgula decimal."""

    if pd.isna(valor):
        return "N/D"

    return f"{valor:.{casas}f}%".replace(".", ",")


def formatar_pontos(valor):
    """Formata uma variação em pontos percentuais."""

    if pd.isna(valor):
        return "N/D"

    return f"{valor:+.2f} p.p.".replace(".", ",")


def formatar_inteiro(valor):
    """Formata números inteiros com separador de milhar brasileiro."""

    if pd.isna(valor):
        return "N/D"

    return f"{valor:,.0f}".replace(",", ".")


def aplicar_estilo_grafico(figura, altura=380):
    """Aplica um padrão visual comum aos gráficos Plotly."""

    figura.update_layout(
        plot_bgcolor="white",
        paper_bgcolor="white",
        height=altura,
        font=dict(
            family="Arial",
            color="#39424E",
        ),
        margin=dict(
            l=45,
            r=35,
            t=65,
            b=45,
        ),
    )

    return figura


def exibir_grafico(figura, altura=380):
    """Exibe um gráfico Plotly com configuração padronizada."""

    aplicar_estilo_grafico(figura, altura)

    st.plotly_chart(
        figura,
        use_container_width=True,
        config={"displayModeBar": False},
    )


def exibir_cartao(coluna, titulo, valor, meta, cor):
    """Exibe um cartão de indicador."""

    coluna.markdown(
        f"""
        <div class="dashboard-card">
            <div class="card-title" style="color:{cor};">
                {titulo}
            </div>
            <div class="card-value">{valor}</div>
            <div class="card-meta">{meta}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def exibir_titulo_secao(titulo, subtitulo=None):
    """Exibe o título de uma seção."""

    st.markdown(
        f'<div class="section-title">{titulo}</div>',
        unsafe_allow_html=True,
    )

    if subtitulo:
        st.markdown(
            f'<div class="section-subtitle">{subtitulo}</div>',
            unsafe_allow_html=True,
        )


def exibir_mini_resumo(texto):
    """Exibe uma interpretação resumida."""

    st.markdown(
        f"""
        <div style="
            background-color:#F3F6F9;
            border-left:4px solid {AZUL};
            padding:10px 14px;
            margin:8px 0 18px 0;
            border-radius:4px;
        ">
            <strong>Resumo:</strong> {texto}
        </div>
        """,
        unsafe_allow_html=True,
    )


def validar_colunas(df, colunas, nome_aba):
    """Verifica se as colunas obrigatórias existem."""

    ausentes = [
        coluna
        for coluna in colunas
        if coluna not in df.columns
    ]

    if ausentes:
        raise ValueError(
            f"Colunas ausentes na planilha {nome_aba}: "
            f"{ausentes}. "
            f"Colunas encontradas: {df.columns.tolist()}"
        )


def localizar_cabecalho(bruto, termos, limite=None):
    """
    Localiza automaticamente uma linha de cabeçalho.

    Os termos são comparados sem considerar acentos ou maiúsculas.
    """

    quantidade = len(bruto) if limite is None else min(limite, len(bruto))

    for indice in range(quantidade):
        valores = [
            normalizar_texto(valor)
            for valor in bruto.iloc[indice].fillna("").tolist()
        ]

        texto_linha = " ".join(valores)

        if all(
            normalizar_texto(termo) in texto_linha
            for termo in termos
        ):
            return indice

    return None


def montar_dataframe_com_cabecalho(bruto, indice_cabecalho):
    """Transforma uma planilha sem cabeçalho em DataFrame estruturado."""

    df = bruto.iloc[indice_cabecalho + 1:].copy()

    df.columns = (
        bruto.iloc[indice_cabecalho]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    df = df.loc[
        :,
        (df.columns != "")
        & (~df.columns.astype(str).str.startswith("Unnamed")),
    ]

    df.columns = df.columns.astype(str).str.strip()
    df = df.loc[:, ~df.columns.duplicated()]
    df = df.dropna(how="all")

    return df.reset_index(drop=True)


# =============================================================================
# 4. IMPORTAÇÃO E TRATAMENTO DA BASE ESTADUAL
# =============================================================================

@st.cache_data(show_spinner="Carregando base estadual...")
def carregar_base(caminho):
    """Importa, identifica o cabeçalho e trata a base estadual."""

    bruto = pd.read_excel(
        caminho,
        sheet_name=0,
        header=None,
    )

    linha_cabecalho = localizar_cabecalho(
        bruto,
        [
            "Ano",
            "Unidade da Federação",
            "Inadimplência",
        ],
    )

    if linha_cabecalho is None:
        raise ValueError(
            "Não foi possível identificar o cabeçalho da base estadual. "
            "Verifique se existem as colunas Ano, Unidade da Federação "
            "e Inadimplência (%)."
        )

    df = montar_dataframe_com_cabecalho(
        bruto,
        linha_cabecalho,
    )

    # Padroniza uma possível variação na grafia.
    renomear = {}

    for coluna in df.columns:
        normalizada = normalizar_texto(coluna)

        if normalizada == "inadimplencia (%)":
            renomear[coluna] = "Inadimplência (%)"

        elif normalizada == "unidade da federacao":
            renomear[coluna] = "Unidade da Federação"

    df = df.rename(columns=renomear)

    validar_colunas(
        df,
        [
            "Ano",
            "Unidade da Federação",
            "Inadimplência (%)",
        ],
        "base estadual",
    )

    # Converte as colunas numéricas disponíveis.
    for coluna in COLUNAS_NUMERICAS_BASE:
        if coluna in df.columns:
            df[coluna] = df[coluna].apply(converter_numero)

    df["Unidade da Federação"] = (
        df["Unidade da Federação"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # Mantém somente as 27 UFs.
    df = df[
        df["Unidade da Federação"].isin(UFS)
    ].copy()

    df = df.dropna(
        subset=["Ano", "Inadimplência (%)"]
    )

    df["Ano"] = df["Ano"].astype(int)

    df = df[
        df["Ano"].between(ANOS_INICIO, ANOS_FIM)
    ].copy()

    df["Região"] = df["Unidade da Federação"].map(REGIOES)
    df["Período"] = df["Ano"].apply(classificar_periodo)

    # Evita duplicidade de registros para a mesma UF e ano.
    df = df.drop_duplicates(
        subset=["Ano", "Unidade da Federação"],
        keep="first",
    )

    if df.empty:
        raise ValueError(
            "A base estadual não possui registros válidos "
            "entre 2016 e 2025."
        )

    return (
        df.sort_values(["Ano", "Unidade da Federação"])
        .reset_index(drop=True)
    )


# =============================================================================
# 5. IMPORTAÇÃO E TRATAMENTO DOS INDICADORES DO BANCO CENTRAL
# =============================================================================

@st.cache_data(show_spinner="Carregando indicadores do Banco Central...")
def carregar_bcb(caminho):
    """Importa e trata os indicadores nacionais do Banco Central."""

    bruto = pd.read_excel(
        caminho,
        sheet_name=0,
        header=None,
    )

    linha_cabecalho = localizar_cabecalho(
        bruto,
        [
            "Data",
            "Comprometimento",
            "Endividamento",
        ],
        limite=30,
    )

    if linha_cabecalho is None:
        raise ValueError(
            "Não foi possível identificar o cabeçalho da planilha BCB."
        )

    bcb = montar_dataframe_com_cabecalho(
        bruto,
        linha_cabecalho,
    )

    # Identifica as colunas por partes do nome.
    coluna_data = next(
        (
            coluna for coluna in bcb.columns
            if normalizar_texto(coluna) == "data"
        ),
        None,
    )

    coluna_comprometimento = next(
        (
            coluna for coluna in bcb.columns
            if "comprometimento" in normalizar_texto(coluna)
        ),
        None,
    )

    coluna_endividamento = next(
        (
            coluna for coluna in bcb.columns
            if "endividamento" in normalizar_texto(coluna)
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
            "As colunas Data, Comprometimento e Endividamento "
            "não foram encontradas na planilha do BCB."
        )

    bcb = bcb.rename(
        columns={
            coluna_data: "Data",
            coluna_comprometimento: "Comprometimento (%)",
            coluna_endividamento: "Endividamento (%)",
        }
    )

    # Trata as datas.
    bcb["Data"] = pd.to_datetime(
        bcb["Data"],
        errors="coerce",
        dayfirst=True,
    )

    # Trata os indicadores numéricos.
    for coluna in COLUNAS_BCB:
        bcb[coluna] = bcb[coluna].apply(converter_numero)

    bcb = bcb.dropna(
        subset=["Data"]
    ).copy()

    bcb["Ano"] = bcb["Data"].dt.year
    bcb["Mês"] = bcb["Data"].dt.month

    bcb = bcb[
        bcb["Ano"].between(ANOS_INICIO, ANOS_FIM)
    ].copy()

    if bcb.empty:
        raise ValueError(
            "A planilha BCB não possui registros válidos "
            "entre 2016 e 2025."
        )

    return (
        bcb.sort_values("Data")
        .reset_index(drop=True)
    )


def preparar_bcb_setembro(bcb):
    """
    Seleciona os registros de setembro de cada ano.

    Se houver mais de um registro no mesmo setembro, calcula a média.
    """

    setembro = bcb[
        bcb["Mês"] == 9
    ].copy()

    setembro = (
        setembro.groupby("Ano")[COLUNAS_BCB]
        .mean()
        .reset_index()
    )

    setembro["Período"] = setembro["Ano"].apply(classificar_periodo)

    return (
        setembro.sort_values("Ano")
        .reset_index(drop=True)
    )


# =============================================================================
# 6. CARREGAMENTO DAS BASES
# =============================================================================

def carregar_dados():
    """Verifica os arquivos e retorna as bases tratadas."""

    arquivos = [
        ARQ_BASE,
        ARQ_BCB,
    ]

    for arquivo in arquivos:
        if not arquivo.exists():
            raise FileNotFoundError(
                f"Arquivo não encontrado: {arquivo}\n\n"
                "Verifique se os arquivos estão na pasta dataset."
            )

    base = carregar_base(str(ARQ_BASE))
    bcb = carregar_bcb(str(ARQ_BCB))
    bcb_setembro = preparar_bcb_setembro(bcb)

    if bcb_setembro.empty:
        st.warning(
            "Não foram encontrados registros do BCB referentes "
            "ao mês de setembro entre 2016 e 2025."
        )

    return base, bcb, bcb_setembro


# =============================================================================
# 7. FILTROS DA BARRA LATERAL
# =============================================================================

def criar_filtros(base):
    """Cria filtros de ano, região e Unidade da Federação."""

    st.sidebar.title("Configurações")
    st.sidebar.caption(
        "Explore os indicadores estaduais e nacionais."
    )

    anos = sorted(base["Ano"].dropna().unique())

    if not anos:
        st.error("Não existem anos disponíveis para filtragem.")
        st.stop()

    if len(anos) == 1:
        ano_inicial = anos[0]
        ano_final = anos[0]

        st.sidebar.info(f"Ano disponível: {ano_inicial}")

    else:
        ano_inicial, ano_final = st.sidebar.select_slider(
            "Período de análise",
            options=anos,
            value=(anos[0], anos[-1]),
        )

    regioes = sorted(
        base["Região"].dropna().unique()
    )

    regioes_selecionadas = st.sidebar.multiselect(
        "Região",
        regioes,
        default=regioes,
    )

    ufs_disponiveis = sorted(
        base["Unidade da Federação"].dropna().unique()
    )

    ufs_selecionadas = st.sidebar.multiselect(
        "Unidade da Federação",
        ufs_disponiveis,
        default=ufs_disponiveis,
    )

    dados = base[
        base["Ano"].between(ano_inicial, ano_final)
        & base["Região"].isin(regioes_selecionadas)
        & base["Unidade da Federação"].isin(ufs_selecionadas)
    ].copy()

    if dados.empty:
        st.warning(
            "Nenhum registro corresponde aos filtros selecionados. "
            "Altere os filtros na barra lateral."
        )
        st.stop()

    return dados, ano_inicial, ano_final


# =============================================================================
# 8. CABEÇALHO
# =============================================================================

def exibir_cabecalho(dados, ano_inicial, ano_final):
    """Exibe o título e as informações da base filtrada."""

    st.markdown(
        '<div class="main-title">'
        'Panorama da Inadimplência no Brasil'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="subtitle">'
        'Análise estadual, regional e socioeconômica — '
        'dados estaduais com referência em setembro'
        '</div>',
        unsafe_allow_html=True,
    )

    st.caption(
        f"Base filtrada: {len(dados):,} observações | "
        f"{dados['Unidade da Federação'].nunique()} UFs | "
        f"{ano_inicial}–{ano_final}".replace(",", ".")
    )


# =============================================================================
# 9. INDICADORES PRINCIPAIS
# =============================================================================

def exibir_indicadores_principais(dados):
    """Exibe os principais indicadores do último ano filtrado."""

    ultimo_ano = int(dados["Ano"].max())

    dados_ultimo = dados[
        dados["Ano"] == ultimo_ano
    ].copy()

    if dados_ultimo.empty:
        st.info("Não há registros para o último ano selecionado.")
        return

    media = dados_ultimo["Inadimplência (%)"].mean()
    mediana = dados_ultimo["Inadimplência (%)"].median()

    maior = dados_ultimo.loc[
        dados_ultimo["Inadimplência (%)"].idxmax()
    ]

    menor = dados_ultimo.loc[
        dados_ultimo["Inadimplência (%)"].idxmin()
    ]

    anos = sorted(dados["Ano"].unique())

    if len(anos) >= 2:
        ano_anterior = anos[-2]

        media_anterior = dados.loc[
            dados["Ano"] == ano_anterior,
            "Inadimplência (%)",
        ].mean()

        variacao = media - media_anterior

        texto_variacao = formatar_pontos(variacao)
        meta_variacao = (
            f"{ano_anterior} → {ultimo_ano} | média das UFs filtradas"
        )

        cor_variacao = (
            LARANJA if variacao > 0
            else VERDE if variacao < 0
            else AZUL
        )

    else:
        texto_variacao = "N/D"
        meta_variacao = "Sem ano anterior disponível"
        cor_variacao = CINZA

    colunas = st.columns(5, gap="small")

    exibir_cartao(
        colunas[0],
        "MÉDIA DA INADIMPLÊNCIA",
        formatar_percentual(media),
        f"Média das UFs em {ultimo_ano}",
        AZUL_ESCURO,
    )

    exibir_cartao(
        colunas[1],
        "VARIAÇÃO ANUAL",
        texto_variacao,
        meta_variacao,
        cor_variacao,
    )

    exibir_cartao(
        colunas[2],
        "MEDIANA",
        formatar_percentual(mediana),
        "Valor central entre as UFs",
        VERDE,
    )

    exibir_cartao(
        colunas[3],
        "MAIOR TAXA",
        formatar_percentual(maior["Inadimplência (%)"]),
        str(maior["Unidade da Federação"]),
        LARANJA,
    )

    exibir_cartao(
        colunas[4],
        "MENOR TAXA",
        formatar_percentual(menor["Inadimplência (%)"]),
        str(menor["Unidade da Federação"]),
        AZUL,
    )


# =============================================================================
# 10. EVOLUÇÃO E COMPARAÇÃO REGIONAL
# =============================================================================

def exibir_evolucao_regional(dados):
    """Exibe evolução regional e ranking estadual."""

    exibir_titulo_secao("Evolução e comparação regional")

    ultimo_ano = int(dados["Ano"].max())

    dados_ultimo = dados[
        dados["Ano"] == ultimo_ano
    ].copy()

    media_regional = (
        dados.groupby(["Ano", "Região"], as_index=False)
        ["Inadimplência (%)"]
        .mean()
    )

    esquerda, direita = st.columns(2, gap="medium")

    with esquerda:
        figura = px.line(
            media_regional,
            x="Ano",
            y="Inadimplência (%)",
            color="Região",
            color_discrete_map=CORES_REGIOES,
            markers=True,
            title="Inadimplência média por região",
        )

        figura.update_layout(
            legend_title="Região",
            xaxis_title="Ano",
            yaxis_title="Inadimplência (%)",
        )

        exibir_grafico(figura)

    with direita:
        ranking = dados_ultimo.sort_values(
            "Inadimplência (%)",
            ascending=False,
        )

        figura = px.bar(
            ranking,
            x="Inadimplência (%)",
            y="Unidade da Federação",
            orientation="h",
            color="Região",
            color_discrete_map=CORES_REGIOES,
            title=f"Ranking estadual — {ultimo_ano}",
            text="Inadimplência (%)",
            hover_data={
                "Região": True,
                "Inadimplência (%)": ":.2f",
            },
        )

        figura.update_traces(
            texttemplate="%{text:.2f}%",
            textposition="outside",
            cliponaxis=False,
        )

        altura = max(600, len(ranking) * 27)

        figura.update_layout(
            height=altura,
            margin=dict(l=145, r=65, t=65, b=45),
            yaxis=dict(
                title="",
                automargin=True,
                autorange="reversed",
            ),
            xaxis=dict(
                title="Inadimplência (%)",
                ticksuffix="%",
                range=[
                    0,
                    float(ranking["Inadimplência (%)"].max()) * 1.18,
                ],
            ),
        )

        exibir_grafico(figura, altura)

    medias = (
        dados_ultimo.groupby("Região")["Inadimplência (%)"]
        .mean()
        .sort_values(ascending=False)
    )

    maior_estado = dados_ultimo.loc[
        dados_ultimo["Inadimplência (%)"].idxmax()
    ]

    menor_estado = dados_ultimo.loc[
        dados_ultimo["Inadimplência (%)"].idxmin()
    ]

    if not medias.empty:
        exibir_mini_resumo(
            f"Em {ultimo_ano}, {medias.index[0]} apresentou a maior média regional "
            f"({formatar_percentual(medias.iloc[0])}), enquanto "
            f"{medias.index[-1]} registrou a menor "
            f"({formatar_percentual(medias.iloc[-1])}). "
            f"Entre as UFs, {maior_estado['Unidade da Federação']} teve a maior taxa "
            f"({formatar_percentual(maior_estado['Inadimplência (%)'])}) e "
            f"{menor_estado['Unidade da Federação']} a menor "
            f"({formatar_percentual(menor_estado['Inadimplência (%)'])})."
        )


# =============================================================================
# 11. INDICADORES SOCIOECONÔMICOS
# =============================================================================

def exibir_analise_socioeconomica(dados):
    """Exibe dispersões entre inadimplência e variáveis socioeconômicas."""

    exibir_titulo_secao("Indicadores socioeconômicos")

    esquerda, direita = st.columns(2, gap="medium")

    with esquerda:
        if "Taxa de Desocupação" in dados.columns:
            dispersao = dados.dropna(
                subset=["Taxa de Desocupação"]
            )

            if not dispersao.empty:
                figura = px.scatter(
                    dispersao,
                    x="Taxa de Desocupação",
                    y="Inadimplência (%)",
                    color="Região",
                    color_discrete_map=CORES_REGIOES,
                    hover_name="Unidade da Federação",
                    custom_data=["Ano"],
                    title="Desocupação × inadimplência",
                )

                figura.update_traces(
                    hovertemplate=(
                        "<b>%{hovertext}</b>"
                        "<br>Ano: %{customdata[0]}"
                        "<br>Desocupação: %{x:.2f}%"
                        "<br>Inadimplência: %{y:.2f}%"
                        "<extra></extra>"
                    )
                )

                figura.update_layout(
                    xaxis_title="Taxa de desocupação (%)",
                    yaxis_title="Inadimplência (%)",
                )

                exibir_grafico(figura, 410)

            else:
                st.info(
                    "Não há dados de desocupação para os filtros selecionados."
                )

    with direita:
        if COLUNA_RENDA in dados.columns:
            dispersao = dados.dropna(
                subset=[COLUNA_RENDA]
            )

            if not dispersao.empty:
                figura = px.scatter(
                    dispersao,
                    x=COLUNA_RENDA,
                    y="Inadimplência (%)",
                    color="Região",
                    color_discrete_map=CORES_REGIOES,
                    hover_name="Unidade da Federação",
                    custom_data=["Ano"],
                    title="Renda per capita × inadimplência",
                )

                figura.update_traces(
                    hovertemplate=(
                        "<b>%{hovertext}</b>"
                        "<br>Ano: %{customdata[0]}"
                        "<br>Renda per capita: R$ %{x:,.2f}"
                        "<br>Inadimplência: %{y:.2f}%"
                        "<extra></extra>"
                    )
                )

                figura.update_layout(
                    xaxis_title="Rendimento médio real per capita (R$)",
                    yaxis_title="Inadimplência (%)",
                )

                exibir_grafico(figura, 410)

            else:
                st.info(
                    "Não há dados de renda para os filtros selecionados."
                )

    variaveis = [
        coluna
        for coluna in [
            "Taxa de Desocupação",
            "Índice de Gini",
            COLUNA_RENDA,
        ]
        if coluna in dados.columns
    ]

    correlacoes = []

    for coluna in variaveis:
        pares = dados[
            [coluna, "Inadimplência (%)"]
        ].dropna()

        if len(pares) >= 3:
            valor = pares.corr(method="spearman").iloc[0, 1]

            if pd.notna(valor):
                correlacoes.append(
                    (coluna, valor, len(pares))
                )

    if correlacoes:
        nomes = {
            "Taxa de Desocupação": "desocupação",
            "Índice de Gini": "desigualdade de renda (Gini)",
            COLUNA_RENDA: "renda per capita",
        }

        correlacoes.sort(
            key=lambda item: abs(item[1]),
            reverse=True,
        )

        variavel, valor, quantidade = correlacoes[0]

        direcao = (
            "positiva" if valor > 0
            else "negativa" if valor < 0
            else "nula"
        )

        exibir_mini_resumo(
            f"A associação monotônica mais intensa entre as variáveis "
            f"apresentadas foi observada com {nomes.get(variavel, variavel)} "
            f"(Spearman = {valor:.2f}; {quantidade} observações completas). "
            "O resultado indica associação, não relação de causa e efeito."
        )

    else:
        exibir_mini_resumo(
            "Não houve observações completas suficientes para calcular "
            "associações entre as variáveis socioeconômicas e a inadimplência."
        )


# =============================================================================
# 12. DISTRIBUIÇÃO REGIONAL
# =============================================================================

def exibir_distribuicao_regional(dados):
    """Exibe boxplot da distribuição das taxas por região."""

    exibir_titulo_secao("Distribuição regional")

    figura = px.box(
        dados,
        x="Inadimplência (%)",
        y="Região",
        color="Região",
        color_discrete_map=CORES_REGIOES,
        points="all",
        hover_name="Unidade da Federação",
        hover_data={
            "Ano": True,
            "Inadimplência (%)": ":.2f",
        },
        category_orders={
            "Região": ORDEM_REGIOES,
        },
        title="Distribuição da inadimplência por região",
    )

    figura.update_traces(
        jitter=0.42,
        pointpos=0,
        marker=dict(size=5, opacity=0.55),
    )

    figura.update_layout(
        showlegend=False,
        xaxis_title="Inadimplência (%)",
        yaxis_title="",
    )

    exibir_grafico(figura, 470)

    medias = (
        dados.groupby("Região")["Inadimplência (%)"]
        .mean()
        .sort_values(ascending=False)
    )

    if not medias.empty:
        exibir_mini_resumo(
            f"Considerando as observações exibidas, {medias.index[0]} apresentou "
            f"a maior média de inadimplência "
            f"({formatar_percentual(medias.iloc[0])}), enquanto "
            f"{medias.index[-1]} apresentou a menor "
            f"({formatar_percentual(medias.iloc[-1])}). "
            "O boxplot permite observar a dispersão e a presença de valores extremos."
        )


# =============================================================================
# 13. MATRIZ DE CORRELAÇÃO ESTADUAL
# =============================================================================

def exibir_correlacao_estadual(dados):
    """Exibe a matriz de correlação de Spearman."""

    exibir_titulo_secao("Matriz de correlação estadual")

    colunas = [
        coluna
        for coluna in [
            "Inadimplência (%)",
            "Taxa de Desocupação",
            "Índice de Gini",
            COLUNA_RENDA,
        ]
        if coluna in dados.columns
    ]

    if len(colunas) < 2:
        st.info(
            "São necessárias pelo menos duas variáveis numéricas."
        )
        return

    nomes = {
        "Inadimplência (%)": "Inadimplência",
        "Taxa de Desocupação": "Desocupação",
        "Índice de Gini": "Índice de Gini",
        COLUNA_RENDA: "Renda per capita",
    }

    correlacao = (
        dados[colunas]
        .corr(method="spearman")
        .rename(index=nomes, columns=nomes)
    )

    figura = px.imshow(
        correlacao,
        text_auto=".2f",
        aspect="auto",
        color_continuous_scale="RdYlBu_r",
        zmin=-1,
        zmax=1,
        title="Correlação de Spearman",
        labels={"color": "Correlação"},
    )

    figura.update_traces(
        hovertemplate=(
            "%{y} × %{x}"
            "<br>Correlação: %{z:.2f}"
            "<extra></extra>"
        )
    )

    figura.update_layout(
        margin=dict(l=120, r=50, t=75, b=110),
        xaxis=dict(
            side="bottom",
            tickangle=-25,
            automargin=True,
        ),
        yaxis=dict(automargin=True),
        coloraxis_colorbar=dict(
            title="Spearman",
            len=0.8,
        ),
    )

    exibir_grafico(figura, 520)

    st.caption(
        "As correlações representam associações estatísticas e não demonstram causalidade."
    )

    if "Inadimplência" in correlacao.columns:
        relacoes = correlacao["Inadimplência"].drop(
            labels=["Inadimplência"],
            errors="ignore",
        ).dropna()

        if not relacoes.empty:
            variavel = relacoes.abs().idxmax()
            valor = relacoes.loc[variavel]

            direcao = (
                "positiva" if valor > 0
                else "negativa" if valor < 0
                else "nula"
            )

            exibir_mini_resumo(
                f"A associação mais intensa com a inadimplência foi observada "
                f"com {variavel.lower()} (Spearman = {valor:.2f}), "
                f"com direção {direcao}. "
                "A correlação não permite concluir causalidade."
            )


# =============================================================================
# 14. ANÁLISE HISTÓRICA
# =============================================================================

def calcular_resumo_historico(base):
    """Calcula médias anuais e resumos dos períodos históricos."""

    anual = (
        base.groupby("Ano")["Inadimplência (%)"]
        .agg(
            Media="mean",
            Mediana="median",
            Maior="max",
            Menor="min",
            Quantidade_UFs="count",
        )
        .reset_index()
    )

    anual["Período"] = anual["Ano"].apply(classificar_periodo)

    ordem = [
        "Pré-pandemia",
        "Pandemia",
        "Pós-período crítico",
    ]

    resumo = (
        anual.groupby("Período")["Media"]
        .agg(
            Média="mean",
            Mediana="median",
            Mínimo="min",
            Máximo="max",
            Anos="count",
        )
        .reindex(ordem)
        .dropna()
        .reset_index()
    )

    return anual, resumo


def exibir_analise_historica(base):
    """Exibe a evolução histórica utilizando a base completa."""

    exibir_titulo_secao(
        "Análise histórica — pandemia de COVID-19",
        "Comparação entre o período anterior à pandemia, os anos de 2020–2021 "
        "e o período posterior.",
    )

    anual, resumo = calcular_resumo_historico(base)

    esquerda, direita = st.columns(2, gap="medium")

    with esquerda:
        figura = px.line(
            anual,
            x="Ano",
            y="Media",
            markers=True,
            title="Evolução da inadimplência média das UFs",
        )

        figura.update_traces(
            line_color=AZUL_ESCURO,
            marker=dict(size=8),
        )

        figura.add_vrect(
            x0=2019.5,
            x1=2021.5,
            fillcolor=LARANJA,
            opacity=0.15,
            line_width=0,
            annotation_text="Pandemia",
            annotation_position="top left",
        )

        figura.update_layout(
            xaxis_title="Ano",
            yaxis_title="Inadimplência média (%)",
        )

        exibir_grafico(figura, 410)

    with direita:
        figura = px.bar(
            resumo,
            x="Período",
            y="Média",
            color="Período",
            color_discrete_map={
                "Pré-pandemia": AZUL,
                "Pandemia": LARANJA,
                "Pós-período crítico": VERDE,
            },
            text="Média",
            title="Média da inadimplência por período",
        )

        figura.update_traces(
            texttemplate="%{text:.2f}%",
            textposition="outside",
            cliponaxis=False,
        )

        figura.update_layout(
            showlegend=False,
            xaxis_title="Período",
            yaxis_title="Inadimplência média (%)",
        )

        exibir_grafico(figura, 410)

    st.markdown("**Resumo dos períodos históricos**")

    st.dataframe(
        resumo.style.format({
            "Média": "{:.2f}%",
            "Mediana": "{:.2f}%",
            "Mínimo": "{:.2f}%",
            "Máximo": "{:.2f}%",
        }),
        use_container_width=True,
        hide_index=True,
    )

    if not resumo.empty:
        maior = resumo.loc[resumo["Média"].idxmax()]
        menor = resumo.loc[resumo["Média"].idxmin()]

        exibir_mini_resumo(
            f"A maior média de inadimplência foi registrada no período "
            f"{maior['Período']} ({formatar_percentual(maior['Média'])}), "
            f"enquanto a menor ocorreu durante {menor['Período']} "
            f"({formatar_percentual(menor['Média'])}). "
            "A comparação descreve diferenças entre períodos, sem atribuir "
            "as variações a uma causa específica."
        )

    st.info(
        "A redução da inadimplência em 2020 e 2021 coincide com o período "
        "da pandemia de COVID-19. Transferências de renda, renegociações, "
        "mudanças no consumo e condições de crédito são hipóteses a investigar, "
        "não causas comprovadas por esta análise."
    )


# =============================================================================
# 15. CONTEXTO NACIONAL — BANCO CENTRAL
# =============================================================================

def exibir_contexto_bcb(bcb):
    """Exibe as séries mensais nacionais do Banco Central."""

    exibir_titulo_secao(
        "Contexto nacional — Banco Central",
        "Indicadores nacionais mensais. As séries não representam "
        "diferenças entre estados.",
    )

    if bcb.empty:
        st.warning("Não existem registros disponíveis do Banco Central.")
        return

    esquerda, direita = st.columns(2, gap="medium")

    with esquerda:
        dados = bcb.dropna(
            subset=["Endividamento (%)"]
        )

        if not dados.empty:
            figura = px.line(
                dados,
                x="Data",
                y="Endividamento (%)",
                title="Endividamento das famílias",
            )

            figura.update_traces(line_color=AZUL_ESCURO)

            figura.update_layout(
                xaxis_title="Data",
                yaxis_title="Endividamento (%)",
            )

            exibir_grafico(figura, 350)
        else:
            st.info("Não há valores disponíveis de endividamento.")

    with direita:
        dados = bcb.dropna(
            subset=["Comprometimento (%)"]
        )

        if not dados.empty:
            figura = px.line(
                dados,
                x="Data",
                y="Comprometimento (%)",
                title="Comprometimento de renda com serviço da dívida",
            )

            figura.update_traces(line_color=VERDE)

            figura.update_layout(
                xaxis_title="Data",
                yaxis_title="Comprometimento (%)",
            )

            exibir_grafico(figura, 350)
        else:
            st.info("Não há valores disponíveis de comprometimento.")

    ordenado = bcb.sort_values("Data")

    primeiro = ordenado.iloc[0]
    ultimo = ordenado.iloc[-1]

    exibir_mini_resumo(
        f"No intervalo apresentado, o endividamento das famílias passou de "
        f"{formatar_percentual(primeiro['Endividamento (%)'])} para "
        f"{formatar_percentual(ultimo['Endividamento (%)'])}, enquanto o "
        f"comprometimento da renda variou de "
        f"{formatar_percentual(primeiro['Comprometimento (%)'])} para "
        f"{formatar_percentual(ultimo['Comprometimento (%)'])}. "
        "Endividamento não é sinônimo de inadimplência."
    )


# =============================================================================
# 16. COMPARAÇÃO BCB × MÉDIA SIMPLES DAS 27 UFS
# =============================================================================

def preparar_comparacao_nacional(base, bcb_setembro):
    """Combina a média anual das UFs com os indicadores do BCB em setembro."""

    media_ufs = (
        base.groupby("Ano")["Inadimplência (%)"]
        .mean()
        .reset_index(name="Média das 27 UFs")
    )

    comparacao = media_ufs.merge(
        bcb_setembro,
        on="Ano",
        how="inner",
    )

    comparacao = comparacao.sort_values("Ano").reset_index(drop=True)

    if comparacao.empty:
        return comparacao

    comparacao["Período"] = comparacao["Ano"].apply(classificar_periodo)

    for coluna in [
        "Média das 27 UFs",
        "Comprometimento (%)",
        "Endividamento (%)",
    ]:
        comparacao[f"Variação {coluna} (p.p.)"] = (
            comparacao[coluna].diff()
        )

    return comparacao


def exibir_cartoes_comparacao(comparacao):
    """Exibe os indicadores mais recentes da comparação."""

    ultimo = comparacao.iloc[-1]
    ano = int(ultimo["Ano"])

    colunas = st.columns(3)

    exibir_cartao(
        colunas[0],
        "INADIMPLÊNCIA MÉDIA",
        formatar_percentual(ultimo["Média das 27 UFs"]),
        f"Média simples das UFs — {ano}",
        AZUL_ESCURO,
    )

    exibir_cartao(
        colunas[1],
        "COMPROMETIMENTO",
        formatar_percentual(ultimo["Comprometimento (%)"]),
        f"BCB — setembro de {ano}",
        VERDE,
    )

    exibir_cartao(
        colunas[2],
        "ENDIVIDAMENTO",
        formatar_percentual(ultimo["Endividamento (%)"]),
        f"BCB — setembro de {ano}",
        LARANJA,
    )


def exibir_grafico_comparacao(
    comparacao,
    coluna_bcb,
    titulo,
    cor_bcb,
    nome_bcb,
):
    """Compara a média das UFs com um indicador nacional do BCB."""

    figura = go.Figure()

    figura.add_trace(
        go.Scatter(
            x=comparacao["Ano"],
            y=comparacao["Média das 27 UFs"],
            mode="lines+markers",
            name="Inadimplência média das UFs",
            line=dict(color=AZUL_ESCURO, width=3),
        )
    )

    figura.add_trace(
        go.Scatter(
            x=comparacao["Ano"],
            y=comparacao[coluna_bcb],
            mode="lines+markers",
            name=nome_bcb,
            line=dict(color=cor_bcb, width=3),
        )
    )

    figura.update_layout(
        title=titulo,
        xaxis_title="Ano",
        yaxis_title="Indicadores (%)",
        legend_title="",
    )

    exibir_grafico(figura, 400)


def exibir_indice_base_2016(comparacao):
    """Exibe os indicadores em índice relativo, com 2016 = 100."""

    figura = go.Figure()

    series = [
        (
            "Média das 27 UFs",
            "Inadimplência média das UFs",
            AZUL_ESCURO,
        ),
        (
            "Comprometimento (%)",
            "Comprometimento",
            VERDE,
        ),
        (
            "Endividamento (%)",
            "Endividamento",
            LARANJA,
        ),
    ]

    for coluna, legenda, cor in series:
        valor_base = comparacao.loc[
            comparacao["Ano"] == 2016,
            coluna,
        ]

        if (
            not valor_base.empty
            and pd.notna(valor_base.iloc[0])
            and valor_base.iloc[0] != 0
        ):
            indice = (
                comparacao[coluna] / valor_base.iloc[0]
            ) * 100

            figura.add_trace(
                go.Scatter(
                    x=comparacao["Ano"],
                    y=indice,
                    mode="lines+markers",
                    name=legenda,
                    line=dict(color=cor, width=3),
                )
            )

    figura.add_hline(
        y=100,
        line_dash="dash",
        line_color=CINZA,
    )

    figura.update_layout(
        title="Evolução relativa dos indicadores — 2016 = 100",
        xaxis_title="Ano",
        yaxis_title="Índice",
        legend_title="",
    )

    exibir_grafico(figura, 400)


def exibir_correlacoes_nacionais(comparacao):
    """Exibe as matrizes Pearson e Spearman dos indicadores nacionais."""

    colunas = [
        "Média das 27 UFs",
        "Comprometimento (%)",
        "Endividamento (%)",
    ]

    dados = comparacao[colunas].dropna(how="all")

    if len(dados) < 2:
        st.info(
            "Não existem observações suficientes para calcular as correlações nacionais."
        )
        return

    pearson = dados.corr(method="pearson")
    spearman = dados.corr(method="spearman")

    st.markdown(
        "**Correlação entre indicadores nacionais e média estadual**"
    )

    esquerda, direita = st.columns(2)

    with esquerda:
        figura = px.imshow(
            pearson,
            text_auto=".2f",
            zmin=-1,
            zmax=1,
            color_continuous_scale="RdYlBu_r",
            title="Pearson",
        )

        exibir_grafico(figura, 350)

    with direita:
        figura = px.imshow(
            spearman,
            text_auto=".2f",
            zmin=-1,
            zmax=1,
            color_continuous_scale="RdYlBu_r",
            title="Spearman",
        )

        exibir_grafico(figura, 350)

    st.caption(
        f"Quantidade de observações anuais disponíveis: {len(dados)}. "
        "Com uma amostra pequena, as correlações são exploratórias."
    )


def exibir_comparacao_nacional(base, bcb_setembro):
    """Organiza e exibe a comparação entre BCB e média estadual."""

    exibir_titulo_secao(
        "Comparação nacional — BCB × média estadual",
        "Comparação anual utilizando setembro de cada ano. "
        "A inadimplência representa a média simples das 27 UFs.",
    )

    comparacao = preparar_comparacao_nacional(
        base,
        bcb_setembro,
    )

    if comparacao.empty:
        st.warning(
            "Não existem anos coincidentes entre a base estadual "
            "e os dados do BCB."
        )
        return

    exibir_cartoes_comparacao(comparacao)

    exibir_grafico_comparacao(
        comparacao,
        "Comprometimento (%)",
        "Inadimplência e comprometimento de renda",
        VERDE,
        "Comprometimento de renda",
    )

    exibir_grafico_comparacao(
        comparacao,
        "Endividamento (%)",
        "Inadimplência e endividamento",
        LARANJA,
        "Endividamento nacional",
    )

    exibir_indice_base_2016(comparacao)
    exibir_correlacoes_nacionais(comparacao)

    ultimo = comparacao.iloc[-1]

    exibir_mini_resumo(
        f"Em setembro de {int(ultimo['Ano'])}, a média simples da inadimplência "
        f"das 27 UFs foi de {formatar_percentual(ultimo['Média das 27 UFs'])}; "
        f"no mesmo mês, o comprometimento de renda foi de "
        f"{formatar_percentual(ultimo['Comprometimento (%)'])} e o "
        f"endividamento de {formatar_percentual(ultimo['Endividamento (%)'])}. "
        "Os indicadores possuem conceitos e abrangências diferentes."
    )

    st.markdown("**Tabela de comparação — setembro**")

    st.dataframe(
        comparacao.style.format({
            "Média das 27 UFs": "{:.2f}%",
            "Comprometimento (%)": "{:.2f}%",
            "Endividamento (%)": "{:.2f}%",
            "Variação Média das 27 UFs (p.p.)": "{:+.2f}",
            "Variação Comprometimento (%) (p.p.)": "{:+.2f}",
            "Variação Endividamento (%) (p.p.)": "{:+.2f}",
        }),
        use_container_width=True,
        hide_index=True,
    )


# =============================================================================
# 17. TABELA E EXPORTAÇÃO DOS DADOS ESTADUAIS
# =============================================================================

def exibir_dados_filtrados(dados):
    """Permite visualizar e baixar os dados estaduais filtrados."""

    exibir_titulo_secao("Dados estaduais filtrados")

    csv = dados.to_csv(
        index=False,
        encoding="utf-8-sig",
    )

    st.download_button(
        label="⬇️ Baixar dados filtrados (CSV)",
        data=csv,
        file_name="inadimplencia_filtrada.csv",
        mime="text/csv",
        key="download_estadual",
    )

    st.dataframe(
        dados,
        use_container_width=True,
        hide_index=True,
    )


# =============================================================================
# 18. TABELA E EXPORTAÇÃO DOS DADOS DO BCB
# =============================================================================

def exibir_dados_bcb(bcb_setembro):
    """Permite visualizar e baixar os indicadores do BCB de setembro."""

    exibir_titulo_secao("Dados nacionais do Banco Central")

    if bcb_setembro.empty:
        st.info("Não existem dados de setembro para exibir.")
        return

    csv = bcb_setembro.to_csv(
        index=False,
        encoding="utf-8-sig",
    )

    st.download_button(
        label="⬇️ Baixar indicadores BCB de setembro (CSV)",
        data=csv,
        file_name="indicadores_bcb_setembro.csv",
        mime="text/csv",
        key="download_bcb",
    )

    st.dataframe(
        bcb_setembro,
        use_container_width=True,
        hide_index=True,
    )


# =============================================================================
# 19. RODAPÉ
# =============================================================================

def exibir_rodape():
    """Exibe as fontes e observações gerais."""

    st.markdown(
        """
        <hr>
        <div style="
            text-align:center;
            color:#7A8491;
            font-size:10px;
            padding:10px;
        ">
            Dashboard de Análise da Inadimplência Brasileira
            <br>
            Fontes: base estadual e Banco Central do Brasil
            <br>
            A média das 27 UFs é aritmética simples e não substitui
            a taxa nacional oficial.
        </div>
        """,
        unsafe_allow_html=True,
    )



# =============================================================================
# MÓDULO SERASA — incorporado ao dashboard principal
# =============================================================================
def exibir_analise_serasa():
    """Executa o dashboard Serasa como uma seção do aplicativo unificado."""
    st.markdown("""
    <style>
    .stApp { background: #F7F9FB; }
    .main-title { font-size: 32px; font-weight: 750; color: #17365D; margin-bottom: 0; }
    .subtitle { font-size: 14px; color: #5B6573; margin: 2px 0 20px; }
    .dashboard-card {
        background: white; border: 1px solid #E2E8EE; border-radius: 12px;
        padding: 16px 18px; min-height: 108px; box-shadow: 0 2px 8px rgba(0,0,0,.035);
    }
    .card-title { font-size: 11px; font-weight: 700; letter-spacing: .4px; margin-bottom: 7px; }
    .card-value { font-size: 27px; line-height: 1.1; font-weight: 750; color: #1D3548; }
    .card-meta { font-size: 11px; color: #6B7280; margin-top: 7px; }
    .section-title { font-size: 20px; font-weight: 700; color: #222; margin: 20px 0 3px; }
    .section-subtitle { font-size: 11px; color: #6B7280; margin-bottom: 10px; }
    div[data-testid="stMetric"] { background: white; border: 1px solid #E2E8EE; padding: 12px; border-radius: 10px; }
    section[data-testid="stSidebar"] { background: white; }
    </style>
    """, unsafe_allow_html=True)

    # ---------------------------------------------------------------------
    # BASES INCORPORADAS
    # ---------------------------------------------------------------------

    serie = pd.DataFrame({
        "Ano": list(range(2016, 2027)),
        "Inadimplentes (milhões)": [59, 59.1, 59.7, 62.2, 63.9, 61.6, 65.2, 70.5, 72, 75, 81.7],
        "Selic (%)": [14.25, 13, 7, 6.5, 4.5, 2, 9.25, 13.75, 11.25, 13.25, 15],
        "População adulta inadimplente (%)": [40, 39.5, 39.4, 40.5, 41.2, 39.2, 41.2, 44.2, 44.7, 46.2, 49.9],
    })
    serie["Variação anual (milhões)"] = serie["Inadimplentes (milhões)"].diff()
    serie["Variação anual (%)"] = serie["Inadimplentes (milhões)"].pct_change() * 100

    resumo = pd.DataFrame({
        "Indicador": [
            "Pessoas inadimplentes (milhões)", "Quantidade de dívidas (milhões)",
            "Valor total das dívidas (R$ bilhões)", "Valor médio por pessoa (R$)",
            "Valor médio por dívida (R$)"
        ],
        "2016": [59, 231, 348, 5880.02, 1505],
        "2026": [81.7, 332, 539, 6598.13, 1623],
        "Crescimento informado (%)": [38.1, 43.6, 54.9, 12.2, 7.9],
        "Variação absoluta": [22.7, 101, 191, 718.11, 118],
    })
    resumo["Crescimento recalculado (%)"] = (resumo["2026"] / resumo["2016"] - 1) * 100

    idade = pd.DataFrame({
        "Faixa etária": ["18 a 25 anos", "26 a 40 anos", "41 a 60 anos", "Acima de 60 anos"],
        "Participação 2016 (%)": [15.93, 40.13, 31.71, 12.23],
        "Inadimplentes 2016 (milhões)": [8.9, 22.4, 17.7, 6.8],
        "Participação 2026 (%)": [11.45, 34.15, 34.99, 19.41],
        "Inadimplentes 2026 (milhões)": [9.3, 27.8, 28.5, 15.8],
    })
    idade["Variação participação (p.p.)"] = idade["Participação 2026 (%)"] - idade["Participação 2016 (%)"]
    idade["Variação pessoas (milhões)"] = idade["Inadimplentes 2026 (milhões)"] - idade["Inadimplentes 2016 (milhões)"]

    genero = pd.DataFrame({
        "Ano": [2016, 2016, 2026, 2026],
        "Gênero": ["Mulheres", "Homens", "Mulheres", "Homens"],
        "Participação (%)": [49.76, 50.24, 50.51, 49.49],
        "Inadimplentes (milhões)": [27.7, None, 40.4, None],
    })

    renda = pd.DataFrame({
        "Faixa de renda": ["Até 1 salário mínimo", "2 salários mínimos", "3 a 5 salários mínimos",
                           "6 a 10 salários mínimos", "Acima de 10 salários mínimos"],
        "Participação (%)": [48, 30, 16, 4, 2],
    })

    dividas = pd.DataFrame({
        "Categoria": ["Bancos e Financeiras", "Contas básicas", "Serviços", "Varejo", "Outros", "Telefonia"],
        "2016 (%)": [32.7, 13.9, 11.2, 12.2, 12.3, 17.7],
        "2026 (%)": [47.1, 21.4, 11.6, 8.2, 6.8, 4.9],
    })
    dividas["Variação (p.p.)"] = dividas["2026 (%)"] - dividas["2016 (%)"]
    dividas["Crescimento relativo (%)"] = (dividas["2026 (%)"] / dividas["2016 (%)"] - 1) * 100

    setores = pd.DataFrame({
        "Indicador": ["Setor financeiro — pré-pandemia", "Setor financeiro — período recente",
                      "Dívidas fora do setor financeiro — período recente",
                      "Contas básicas dentro das dívidas não financeiras"],
        "Percentual (%)": [38, 45, 55, 22],
        "Qualificador": ["Aproximadamente"] * 4,
    })

    comprometimento = pd.DataFrame({
        "Faixa de salário mínimo": ["1 SM", "2 SM", "3 SM", "4 SM", "5 SM", "6 a 10 SM", "> 10 SM"],
        "Comprometimento (%)": [90.1, 79.4, 71.1, 68.9, 63.8, 57.9, 58.2],
    })

    correlacao = pd.DataFrame({
        "Relação": ["Inadimplentes × Selic"],
        "Pearson": [0.490119286],
        "Spearman": [0.3],
        "Observações": [11],
    })

    # ---------------------------------------------------------------------
    # FUNÇÕES VISUAIS E UTILITÁRIAS
    # ---------------------------------------------------------------------

    def fmt_pct(v, casas=2):
        return "N/D" if pd.isna(v) else f"{v:.{casas}f}%".replace(".", ",")

    def fmt_num(v, casas=1):
        return "N/D" if pd.isna(v) else f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def titulo(texto, subtitulo=None):
        st.markdown(f'<div class="section-title">{texto}</div>', unsafe_allow_html=True)
        if subtitulo:
            st.markdown(f'<div class="section-subtitle">{subtitulo}</div>', unsafe_allow_html=True)

    def cartao(col, nome, valor, meta, cor=AZUL):
        col.markdown(f"""
        <div class="dashboard-card">
          <div class="card-title" style="color:{cor}">{nome}</div>
          <div class="card-value">{valor}</div>
          <div class="card-meta">{meta}</div>
        </div>""", unsafe_allow_html=True)

    def grafico(fig, altura=390):
        fig.update_layout(
            template="plotly_white", height=altura,
            font=dict(family="Arial", color="#39424E"),
            margin=dict(l=45, r=35, t=65, b=45),
            paper_bgcolor="white", plot_bgcolor="white",
        )
        st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

    def resumo_texto(texto):
        st.markdown(f"""
        <div style="background:#F1F5F8;border-left:4px solid {AZUL};
        padding:11px 14px;margin:8px 0 18px;border-radius:4px;">
        <b>Leitura dos dados:</b> {texto}</div>""", unsafe_allow_html=True)

    def download_csv(df, nome, chave):
        st.download_button(
            f"⬇️ Baixar {nome} (CSV)",
            df.to_csv(index=False, encoding="utf-8-sig"),
            file_name=nome.lower().replace(" ", "_") + ".csv",
            mime="text/csv",
            key=chave,
        )

    def exportar_excel():
        buffer = BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            serie.to_excel(writer, sheet_name="Serie anual", index=False)
            resumo.to_excel(writer, sheet_name="Resumo 2016-2026", index=False)
            idade.to_excel(writer, sheet_name="Faixa etaria", index=False)
            genero.to_excel(writer, sheet_name="Genero", index=False)
            renda.to_excel(writer, sheet_name="Renda", index=False)
            dividas.to_excel(writer, sheet_name="Categorias divida", index=False)
            setores.to_excel(writer, sheet_name="Composicao setorial", index=False)
            comprometimento.to_excel(writer, sheet_name="Comprometimento", index=False)
            correlacao.to_excel(writer, sheet_name="Correlacao", index=False)
        return buffer.getvalue()

    # ---------------------------------------------------------------------
    # MENU E FILTROS
    # ---------------------------------------------------------------------

    st.sidebar.title("📊 Painel de Análises")
    st.sidebar.caption("Explore os indicadores de inadimplência Serasa.")
    pagina = st.sidebar.radio(
        "Navegação",
        ["Visão geral", "Evolução histórica", "Perfil dos inadimplentes",
         "Dívidas e renda", "Comparações e correlações", "Base de dados"],
        key="menu_serasa",
    )
    st.sidebar.divider()
    ano_inicial, ano_final = st.sidebar.select_slider(
        "Período da série histórica",
        options=list(range(2016, 2027)),
        value=(2016, 2026),
    )
    dados_periodo = serie[serie["Ano"].between(ano_inicial, ano_final)].copy()
    ultimo = dados_periodo.iloc[-1]
    primeiro = dados_periodo.iloc[0]

    st.markdown('<div class="main-title">Panorama da Inadimplência no Brasil — Serasa</div>', unsafe_allow_html=True)
    st.markdown('<div class="subtitle">Evolução, perfil dos consumidores, composição das dívidas e comprometimento da renda | 2016–2026</div>', unsafe_allow_html=True)
    st.caption("Base reproduzida das tabelas fornecidas. Os anos não possuem mês de referência identificado na apresentação.")

    # ---------------------------------------------------------------------
    # PÁGINAS
    # ---------------------------------------------------------------------

    if pagina == "Visão geral":
        cols = st.columns(5, gap="small")
        variacao = ultimo["Inadimplentes (milhões)"] - primeiro["Inadimplentes (milhões)"]
        cartao(cols[0], "INADIMPLENTES", f"{fmt_num(ultimo['Inadimplentes (milhões)'])} mi", f"Ano de {int(ultimo['Ano'])}", PETROLEO)
        cartao(cols[1], "VARIAÇÃO NO PERÍODO", f"+{fmt_num(variacao)} mi", f"{ano_inicial}–{ano_final}", LARANJA)
        cartao(cols[2], "POPULAÇÃO ADULTA", fmt_pct(ultimo["População adulta inadimplente (%)"]), "Participação inadimplente", VERDE)
        cartao(cols[3], "DÍVIDAS (2026)", "332 mi", "Quantidade de dívidas", ROXO)
        cartao(cols[4], "VALOR TOTAL (2026)", "R$ 539 bi", "Valores reais — fev/2026", AZUL)

        titulo("Evolução dos consumidores inadimplentes")
        c1, c2 = st.columns(2)
        with c1:
            fig = px.area(dados_periodo, x="Ano", y="Inadimplentes (milhões)",
                          title="Consumidores inadimplentes (milhões)")
            fig.update_traces(line_color=PETROLEO, fillcolor="rgba(21,154,156,.18)")
            grafico(fig)
        with c2:
            fig = px.line(dados_periodo, x="Ano", y="População adulta inadimplente (%)",
                          markers=True, title="Participação na população adulta")
            fig.update_traces(line_color=LARANJA, line_width=3)
            fig.update_yaxes(ticksuffix="%")
            grafico(fig)

        titulo("Comparação dos principais indicadores — 2016 × 2026")
        fig = go.Figure()
        fig.add_trace(go.Bar(name="2016", x=resumo["Indicador"], y=resumo["2016"], marker_color=AZUL))
        fig.add_trace(go.Bar(name="2026", x=resumo["Indicador"], y=resumo["2026"], marker_color=VERDE))
        fig.update_layout(barmode="group", title="Valores informados para os dois anos", xaxis_title="", yaxis_title="Valor (unidade indicada no indicador)")
        grafico(fig, 440)
        st.dataframe(resumo, use_container_width=True, hide_index=True)

    elif pagina == "Evolução histórica":
        titulo("Evolução histórica", f"Série selecionada: {ano_inicial} a {ano_final}")
        c1, c2 = st.columns(2)
        with c1:
            fig = px.line(dados_periodo, x="Ano", y="Inadimplentes (milhões)", markers=True,
                          title="Consumidores inadimplentes")
            fig.update_traces(line_color=PETROLEO, line_width=3)
            grafico(fig)
        with c2:
            fig = px.bar(dados_periodo, x="Ano", y="Variação anual (%)",
                         title="Variação anual de consumidores (%)",
                         color="Variação anual (%)", color_continuous_scale="RdYlGn_r")
            fig.add_hline(y=0, line_dash="dash", line_color=CINZA)
            grafico(fig)
        fig = px.line(dados_periodo, x="Ano", y="Selic (%)", markers=True, title="Taxa Selic informada na série")
        fig.update_traces(line_color=ROXO)
        fig.update_yaxes(ticksuffix="%")
        grafico(fig)
        fig = go.Figure()
        fig.add_trace(go.Scatter(x=dados_periodo["Ano"], y=dados_periodo["Inadimplentes (milhões)"],
                                 name="Inadimplentes (mi)", mode="lines+markers"))
        fig.add_trace(go.Scatter(x=dados_periodo["Ano"], y=dados_periodo["Selic (%)"],
                                 name="Selic (%)", mode="lines+markers", yaxis="y2"))
        fig.update_layout(title="Inadimplência e Selic — escalas independentes",
                          yaxis=dict(title="Inadimplentes (milhões)"),
                          yaxis2=dict(title="Selic (%)", overlaying="y", side="right"))
        grafico(fig)
        st.dataframe(dados_periodo, use_container_width=True, hide_index=True)
        variacao_periodo = ultimo["Inadimplentes (milhões)"] - primeiro["Inadimplentes (milhões)"]
        resumo_texto(f"Entre {ano_inicial} e {ano_final}, o número de consumidores inadimplentes variou em {fmt_num(variacao_periodo, 1)} milhões. A associação com a Selic é exploratória e não demonstra causalidade.")

    elif pagina == "Perfil dos inadimplentes":
        titulo("Perfil dos inadimplentes")
        c1, c2 = st.columns(2)
        with c1:
            longa = idade.melt(id_vars="Faixa etária", value_vars=["Participação 2016 (%)", "Participação 2026 (%)"],
                               var_name="Ano", value_name="Participação (%)")
            longa["Ano"] = longa["Ano"].str.extract(r"(2016|2026)")
            fig = px.bar(longa, x="Faixa etária", y="Participação (%)", color="Ano", barmode="group",
                         title="Participação por faixa etária")
            grafico(fig)
        with c2:
            fig = px.bar(idade, x="Faixa etária", y="Variação participação (p.p.)",
                         color="Variação participação (p.p.)", color_continuous_scale="RdYlGn",
                         title="Mudança na participação — 2016 a 2026")
            fig.add_hline(y=0, line_dash="dash", line_color=CINZA)
            grafico(fig)
        titulo("Quantidade de inadimplentes por faixa etária")
        longa = idade.melt(id_vars="Faixa etária",
                           value_vars=["Inadimplentes 2016 (milhões)", "Inadimplentes 2026 (milhões)"],
                           var_name="Ano", value_name="Pessoas (milhões)")
        longa["Ano"] = longa["Ano"].str.extract(r"(2016|2026)")
        fig = px.bar(longa, x="Faixa etária", y="Pessoas (milhões)", color="Ano", barmode="group")
        grafico(fig)
        titulo("Distribuição por gênero")
        fig = px.bar(genero, x="Ano", y="Participação (%)", color="Gênero", barmode="stack",
                     text="Participação (%)", title="Participação entre consumidores inadimplentes")
        fig.update_traces(texttemplate="%{text:.2f}%", textposition="inside")
        fig.update_yaxes(range=[0, 100], ticksuffix="%")
        grafico(fig)
        st.dataframe(idade, use_container_width=True, hide_index=True)
        resumo_texto("A faixa acima de 60 anos ampliou sua participação em 7,18 pontos percentuais. A faixa de 41 a 60 anos também ganhou participação, enquanto os grupos até 40 anos perderam espaço relativo.")

    elif pagina == "Dívidas e renda":
        titulo("Composição das dívidas")
        fig = px.bar(dividas.sort_values("2026 (%)"), x="2026 (%)", y="Categoria",
                     orientation="h", color="2026 (%)", color_continuous_scale="Blues",
                     text="2026 (%)", title="Participação das categorias em 2026")
        fig.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
        grafico(fig, 430)
        fig = go.Figure()
        fig.add_trace(go.Bar(name="2016", x=dividas["Categoria"], y=dividas["2016 (%)"], marker_color=AZUL))
        fig.add_trace(go.Bar(name="2026", x=dividas["Categoria"], y=dividas["2026 (%)"], marker_color=VERDE))
        fig.update_layout(barmode="group", title="Mudança na composição das dívidas", yaxis_title="Participação (%)")
        grafico(fig, 430)

        c1, c2 = st.columns(2)
        with c1:
            titulo("Distribuição por renda")
            fig = px.pie(renda, names="Faixa de renda", values="Participação (%)", hole=.48,
                         title="Participação na inadimplência")
            grafico(fig, 400)
        with c2:
            titulo("Comprometimento da renda")
            ordem = comprometimento.sort_values("Comprometimento (%)", ascending=True)
            fig = px.bar(ordem, x="Comprometimento (%)", y="Faixa de salário mínimo",
                         orientation="h", text="Comprometimento (%)", color="Comprometimento (%)",
                         color_continuous_scale="Oranges", title="Comprometimento por faixa de renda")
            fig.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
            grafico(fig, 400)

        titulo("Composição setorial — contexto informado")
        st.dataframe(setores, use_container_width=True, hide_index=True)
        st.dataframe(comprometimento, use_container_width=True, hide_index=True)
        resumo_texto("Bancos e financeiras passaram de 32,7% para 47,1% da composição das dívidas. O comprometimento informado é mais elevado na faixa de 1 salário mínimo (90,1%).")

    elif pagina == "Comparações e correlações":
        titulo("Comparação 2016–2026")
        fig = px.bar(resumo, x="Indicador", y="Crescimento recalculado (%)",
                     color="Crescimento recalculado (%)", color_continuous_scale="Tealgrn",
                     text="Crescimento recalculado (%)", title="Crescimento percentual recalculado")
        fig.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
        grafico(fig, 430)
        st.dataframe(resumo[["Indicador", "Crescimento informado (%)", "Crescimento recalculado (%)", "Variação absoluta"]],
                     use_container_width=True, hide_index=True)

        titulo("Correlação entre inadimplência e Selic")
        c1, c2, c3 = st.columns(3)
        c1.metric("Pearson", "0,490")
        c2.metric("Spearman", "0,300")
        c3.metric("Observações", "11")
        fig = px.scatter(serie, x="Selic (%)", y="Inadimplentes (milhões)", text="Ano",
                         title="Selic × consumidores inadimplentes")
        fig.update_traces(textposition="top center")
        grafico(fig, 430)
        st.dataframe(correlacao, use_container_width=True, hide_index=True)
        resumo_texto("A correlação de Pearson (0,49) indica associação linear positiva moderada na série apresentada; Spearman (0,30) aponta associação monotônica positiva mais fraca. Com apenas 11 observações anuais, os resultados devem ser interpretados com cautela e não indicam causalidade.")

    elif pagina == "Base de dados":
        titulo("Bases utilizadas e exportação")
        st.write("Os dados abaixo foram incorporados ao dashboard a partir das tabelas fornecidas para o projeto.")
        abas = st.tabs(["Série anual", "Resumo", "Faixa etária", "Gênero", "Renda", "Categorias", "Setores", "Comprometimento"])
        tabelas = [serie, resumo, idade, genero, renda, dividas, setores, comprometimento]
        for aba, tabela in zip(abas, tabelas):
            with aba:
                st.dataframe(tabela, use_container_width=True, hide_index=True)
        download_csv(serie, "serie_anual_serasa", "csv_serie")
        st.download_button("⬇️ Baixar todas as tabelas (Excel)", exportar_excel(),
                           file_name="bases_dashboard_serasa.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="excel_completo")

    # ---------------------------------------------------------------------
    # RODAPÉ
    # ---------------------------------------------------------------------

    st.markdown("""
    <hr>
    <div style="text-align:center;color:#7A8491;font-size:10px;padding:10px;">
    Dashboard de Análise da Inadimplência Brasileira — Serasa<br>
    Fonte: tabelas e indicadores fornecidos no projeto.<br>
    Valores monetários comparativos informados em termos reais, corrigidos pelo IPCA
    a preços de fevereiro de 2026. Correlações são exploratórias e não demonstram causalidade.
    </div>
    """, unsafe_allow_html=True)



# =============================================================================
# MÓDULO PEIC — PESQUISA DE ENDIVIDAMENTO E INADIMPLÊNCIA DO CONSUMIDOR (CNC)
# =============================================================================

PEIC_COLUNAS_PERCENTUAIS = {
    "Familias Endividadas (% do total de famílias)": "Famílias endividadas",
    "Familias com dívidas em atraso (% do total de famílias)": "Famílias com dívidas em atraso",
    "Não terão condição de pagar dívidas em atraso (% do total de famílias)": "Sem condições de pagar dívidas em atraso",
    "Parcela média da renda comprometida com dívida (% da renda)": "Renda comprometida",
}

PEIC_TIPOS_DIVIDA = [
    "Cartão de crédito",
    "Cheque especial",
    "Cheque pré-datado",
    "Crédito consignado",
    "Crédito pessoal",
    "Carnês",
    "Financiamento de carro",
    "Financiamento de casa",
    "Outras dívidas",
    "Não sabe",
    "Não respondeu",
]


@st.cache_data(show_spinner="Carregando dados da PEIC/CNC...")
def carregar_peic(caminho):
    """Carrega as abas tratadas da planilha PEIC e padroniza datas e números."""
    caminho = Path(caminho)
    if not caminho.exists():
        raise FileNotFoundError(
            f"Arquivo PEIC não encontrado: {caminho}. "
            "Verifique se Resultados_PEIC.xlsx está em "
            "'Análise PEIC/Resultados_Excel/' ou ajuste ARQ_PEIC no início do código. "
            f"Caminhos verificados: {[str(p) for p in ARQ_PEIC_CANDIDATOS]}"
        )

    abas_necessarias = [
        "Dados_Tratados", "Indicadores", "Tipos_Divida",
        "Comprometimento", "Correlacao_Pearson", "Correlacao_Spearman",
    ]
    xls = pd.ExcelFile(caminho)
    ausentes = [aba for aba in abas_necessarias if aba not in xls.sheet_names]
    if ausentes:
        raise ValueError(
            "A planilha PEIC não contém as abas esperadas: "
            + ", ".join(ausentes)
        )

    dados = pd.read_excel(caminho, sheet_name="Dados_Tratados")
    dados.columns = [str(c).strip() for c in dados.columns]

    if "Data" not in dados.columns:
        raise ValueError("A aba Dados_Tratados precisa conter a coluna Data.")

    dados["Data"] = pd.to_datetime(dados["Data"], errors="coerce")
    for coluna in dados.columns:
        if coluna != "Data":
            dados[coluna] = dados[coluna].apply(converter_numero)

    dados = (
        dados.dropna(subset=["Data"])
        .sort_values("Data")
        .drop_duplicates(subset=["Data"], keep="last")
        .reset_index(drop=True)
    )
    if dados.empty:
        raise ValueError("A aba Dados_Tratados não possui datas válidas.")

    tabelas = {
        aba: pd.read_excel(caminho, sheet_name=aba)
        for aba in abas_necessarias if aba != "Dados_Tratados"
    }
    return dados, tabelas


def _peic_formatar(valor, casas=2, sufixo="%"):
    if pd.isna(valor):
        return "N/D"
    return f"{valor:.{casas}f}{sufixo}".replace(".", ",")


def _peic_cartao(coluna, titulo, valor, detalhe, cor):
    exibir_cartao(coluna, titulo, valor, detalhe, cor)


def exibir_analise_peic():
    """Apresenta a análise PEIC/CNC em módulo independente do painel estadual."""
    try:
        peic, tabelas = carregar_peic(ARQ_PEIC)
    except Exception as erro:
        st.error("Não foi possível carregar a base PEIC/CNC.")
        st.exception(erro)
        st.info(
            "Confira se o arquivo **Resultados_PEIC.xlsx** está em "
            "`Análise Inadimplência/dataset/` junto às demais bases."
        )
        return

    exibir_titulo_secao(
        "Pesquisa de Endividamento e Inadimplência do Consumidor — PEIC/CNC",
        "Indicadores nacionais mensais das famílias brasileiras. "
        "Esta base não possui desagregação por Unidade da Federação."
    )

    # Filtro temporal próprio: os filtros estaduais não devem alterar a PEIC.
    datas = peic["Data"].sort_values().drop_duplicates()
    min_data, max_data = datas.iloc[0], datas.iloc[-1]
    intervalo = st.slider(
        "Período de análise — PEIC",
        min_value=min_data.to_pydatetime(),
        max_value=max_data.to_pydatetime(),
        value=(min_data.to_pydatetime(), max_data.to_pydatetime()),
        format="MM/YYYY",
        key="peic_periodo",
    )
    inicio, fim = pd.Timestamp(intervalo[0]), pd.Timestamp(intervalo[1])
    filtrado = peic[peic["Data"].between(inicio, fim)].copy()

    if filtrado.empty:
        st.warning("Não há observações PEIC no período selecionado.")
        return

    primeiro = filtrado.iloc[0]
    ultimo = filtrado.iloc[-1]
    data_inicio = primeiro["Data"].strftime("%m/%Y")
    data_fim = ultimo["Data"].strftime("%m/%Y")
    st.caption(
        f"Base PEIC filtrada: {len(filtrado)} observações mensais | "
        f"{data_inicio} a {data_fim}"
    )

    # Indicadores principais do último mês do recorte.
    indicadores = [
        (
            "FAMÍLIAS ENDIVIDADAS",
            "Familias Endividadas (% do total de famílias)",
            AZUL_ESCURO,
            "Percentual do total de famílias",
        ),
        (
            "DÍVIDAS EM ATRASO",
            "Familias com dívidas em atraso (% do total de famílias)",
            LARANJA,
            "Percentual do total de famílias",
        ),
        (
            "SEM CONDIÇÕES DE PAGAR",
            "Não terão condição de pagar dívidas em atraso (% do total de famílias)",
            VERMELHO,
            "Percentual do total de famílias",
        ),
        (
            "RENDA COMPROMETIDA",
            "Parcela média da renda comprometida com dívida (% da renda)",
            VERDE,
            "Parcela média da renda",
        ),
    ]
    cards = st.columns(4, gap="small")
    for col, (rotulo, campo, cor, detalhe) in zip(cards, indicadores):
        valor = ultimo.get(campo, np.nan)
        _peic_cartao(
            col, rotulo, _peic_formatar(valor),
            f"{data_fim} | {detalhe}", cor
        )

    # Variação do período selecionado (pontos percentuais).
    st.markdown('<div class="section-title">Evolução dos indicadores</div>', unsafe_allow_html=True)
    evolucao_cols = [
        c for c in PEIC_COLUNAS_PERCENTUAIS if c in filtrado.columns
    ]
    if evolucao_cols:
        longo = filtrado.melt(
            id_vars="Data",
            value_vars=evolucao_cols,
            var_name="Indicador",
            value_name="Percentual",
        )
        longo["Indicador"] = longo["Indicador"].map(PEIC_COLUNAS_PERCENTUAIS)
        fig = px.line(
            longo, x="Data", y="Percentual", color="Indicador",
            markers=True, title="Evolução mensal do endividamento e da inadimplência",
            color_discrete_sequence=[AZUL_ESCURO, LARANJA, VERMELHO, VERDE],
        )
        fig.update_layout(
            yaxis_title="Percentual (%)", xaxis_title="Mês",
            legend_title="", hovermode="x unified",
        )
        exibir_grafico(fig, 440)

        variacoes = []
        for campo, nome in PEIC_COLUNAS_PERCENTUAIS.items():
            if campo in filtrado.columns:
                v0, v1 = primeiro[campo], ultimo[campo]
                variacoes.append({
                    "Indicador": nome,
                    "Início do período": v0,
                    "Fim do período": v1,
                    "Variação (p.p.)": v1 - v0 if pd.notna(v0) and pd.notna(v1) else np.nan,
                })
        resumo_var = pd.DataFrame(variacoes)
        st.dataframe(
            resumo_var.style.format({
                "Início do período": "{:.2f}%",
                "Fim do período": "{:.2f}%",
                "Variação (p.p.)": "{:+.2f}",
            }),
            use_container_width=True, hide_index=True,
        )

    # Composição das modalidades de dívida: percentuais entre endividados.
    st.markdown('<div class="section-title">Composição das dívidas</div>', unsafe_allow_html=True)
    tipos_disponiveis = [c for c in PEIC_TIPOS_DIVIDA if c in filtrado.columns]
    if tipos_disponiveis:
        tipos_ultimo = (
            ultimo[tipos_disponiveis].rename_axis("Tipo de dívida")
            .reset_index(name="Participação (%)")
            .dropna(subset=["Participação (%)"])
            .sort_values("Participação (%)", ascending=True)
        )
        fig = px.bar(
            tipos_ultimo, x="Participação (%)", y="Tipo de dívida",
            orientation="h", text="Participação (%)",
            title=f"Tipos de dívida entre as famílias endividadas — {data_fim}",
            color="Participação (%)", color_continuous_scale="Teal",
        )
        fig.update_traces(
            texttemplate="%{text:.1f}%", textposition="outside",
            cliponaxis=False,
        )
        fig.update_layout(
            xaxis_title="Participação entre endividados (%)",
            yaxis_title="", coloraxis_showscale=False,
            margin=dict(l=30, r=65, t=65, b=45),
        )
        exibir_grafico(fig, max(430, len(tipos_ultimo) * 34))

        st.caption(
            "As categorias representam modalidades de dívida declaradas "
            "pelos consumidores; os percentuais não devem ser somados como "
            "se fossem parcelas exclusivas de um total."
        )
        st.dataframe(
            tipos_ultimo.style.format({"Participação (%)": "{:.2f}%"}),
            use_container_width=True, hide_index=True,
        )

    # Duração do atraso, tempo de comprometimento e renda comprometida.
    st.markdown('<div class="section-title">Tempo e intensidade do comprometimento</div>', unsafe_allow_html=True)
    campos_comp = {
        "Tempo médio de pagamento em atraso, entre as famílias com conta/dívidas em atraso (em dias)": ("Atraso médio", "dias"),
        "Tempo médio de comprometimento com dívida (em meses)": ("Tempo comprometido", "meses"),
        "Parcela média da renda comprometida com dívida (% da renda)": ("Renda comprometida", "%"),
    }
    comp_cols = [c for c in campos_comp if c in filtrado.columns]
    if comp_cols:
        comp_longo = filtrado.melt(
            id_vars="Data", value_vars=comp_cols,
            var_name="Indicador", value_name="Valor",
        )
        comp_longo["Indicador"] = comp_longo["Indicador"].map(
            {k: v[0] for k, v in campos_comp.items()}
        )
        fig = px.line(
            comp_longo, x="Data", y="Valor", color="Indicador",
            markers=True, title="Evolução dos indicadores de comprometimento",
        )
        fig.update_layout(xaxis_title="Mês", yaxis_title="Valor", legend_title="")
        exibir_grafico(fig, 390)

        resumo_comp = []
        for campo in comp_cols:
            resumo_comp.append({
                "Indicador": campos_comp[campo][0],
                "Unidade": campos_comp[campo][1],
                "Média no período": filtrado[campo].mean(),
                "Mínimo": filtrado[campo].min(),
                "Máximo": filtrado[campo].max(),
                "Último mês": ultimo[campo],
            })
        st.dataframe(
            pd.DataFrame(resumo_comp).style.format({
                "Média no período": "{:.2f}",
                "Mínimo": "{:.2f}",
                "Máximo": "{:.2f}",
                "Último mês": "{:.2f}",
            }),
            use_container_width=True, hide_index=True,
        )

    # Correlações já calculadas na planilha original.
    st.markdown('<div class="section-title">Relação entre os indicadores</div>', unsafe_allow_html=True)
    c_esq, c_dir = st.columns(2, gap="medium")
    for coluna, aba, titulo_corr in [
        (c_esq, "Correlacao_Pearson", "Pearson"),
        (c_dir, "Correlacao_Spearman", "Spearman"),
    ]:
        with coluna:
            tabela_corr = tabelas.get(aba, pd.DataFrame()).copy()
            if not tabela_corr.empty and "Indicador" in tabela_corr.columns:
                matriz = tabela_corr.set_index("Indicador")
                matriz = matriz.apply(pd.to_numeric, errors="coerce")
                # Rótulos curtos para manter a matriz legível.
                nomes_curto = {
                    "Familias Endividadas (% do total de famílias)": "Famílias endividadas",
                    "Familias com dívidas em atraso (% do total de famílias)": "Dívidas em atraso",
                    "Não terão condição de pagar dívidas em atraso (% do total de famílias)": "Sem condição de pagar",
                    "Parcela média da renda comprometida com dívida (% da renda)": "Renda comprometida",
                    "Tempo médio de comprometimento com dívida (em meses)": "Tempo comprometido",
                    "Tempo médio de pagamento em atraso, entre as famílias com conta/dívidas em atraso (em dias)": "Dias em atraso",
                }
                matriz.index = [nomes_curto.get(str(x), str(x)) for x in matriz.index]
                matriz.columns = [nomes_curto.get(str(x), str(x)) for x in matriz.columns]
                fig = px.imshow(
                    matriz, text_auto=".2f", aspect="auto",
                    zmin=-1, zmax=1, color_continuous_scale="RdYlBu_r",
                    title=f"Correlação de {titulo_corr}",
                    labels=dict(color="Coeficiente"),
                )
                fig.update_layout(
                    height=510, margin=dict(l=110, r=25, t=65, b=115),
                    xaxis_tickangle=-35,
                )
                exibir_grafico(fig, 510)
            else:
                st.info(f"Matriz {titulo_corr} não disponível.")

    st.caption(
        "As correlações são associações estatísticas na série mensal fornecida. "
        "Elas não demonstram causalidade e devem ser interpretadas considerando "
        "o tamanho e o período da amostra."
    )

    # Tabelas e exportação das bases originais.
    st.markdown('<div class="section-title">Dados e tabelas PEIC</div>', unsafe_allow_html=True)
    abas_nomes = ["Série mensal", "Indicadores", "Tipos de dívida", "Comprometimento"]
    abas_obj = st.tabs(abas_nomes)
    tabelas_exibir = [
        filtrado,
        tabelas.get("Indicadores", pd.DataFrame()),
        tabelas.get("Tipos_Divida", pd.DataFrame()),
        tabelas.get("Comprometimento", pd.DataFrame()),
    ]
    for aba_obj, tabela in zip(abas_obj, tabelas_exibir):
        with aba_obj:
            st.dataframe(tabela, use_container_width=True, hide_index=True)

    saida = BytesIO()
    with pd.ExcelWriter(saida, engine="openpyxl") as writer:
        filtrado.to_excel(writer, sheet_name="Dados_Tratados", index=False)
        for nome, tabela in tabelas.items():
            tabela.to_excel(writer, sheet_name=nome[:31], index=False)
    st.download_button(
        "⬇️ Baixar dados PEIC filtrados (Excel)",
        data=saida.getvalue(),
        file_name="dados_PEIC_CNC_filtrados.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_peic_excel",
    )


# =============================================================================
# 20. FUNÇÃO PRINCIPAL
# =============================================================================

# =============================================================================
# FUNÇÃO PRINCIPAL — NAVEGAÇÃO ENTRE OS MÓDULOS
# =============================================================================

def main():

    configurar_pagina()

    pagina = criar_menu_navegacao()

    # =====================================================
    # 1. ANÁLISE DE INADIMPLÊNCIA
    # =====================================================

    if pagina == "Inadimplência":

        try:
            base, bcb, bcb_setembro = carregar_dados()

        except Exception as erro:
            st.error(
                "Não foi possível carregar as bases de inadimplência e BCB."
            )
            st.exception(erro)
            st.stop()

        dados, ano_inicial, ano_final = criar_filtros(base)

        exibir_cabecalho(dados, ano_inicial, ano_final)

        exibir_indicadores_principais(dados)
        exibir_evolucao_regional(dados)
        exibir_analise_socioeconomica(dados)
        exibir_distribuicao_regional(dados)
        exibir_correlacao_estadual(dados)
        exibir_analise_historica(base)
        exibir_contexto_bcb(bcb)
        exibir_comparacao_nacional(base, bcb_setembro)
        exibir_dados_filtrados(dados)
        exibir_dados_bcb(bcb_setembro)

        exibir_rodape()

    # =====================================================
    # 2. ANÁLISE PEIC
    # =====================================================

    elif pagina == "PEIC":

        exibir_titulo_secao(
            "Endividamento e Inadimplência do Consumidor — PEIC",
            "Análise das condições de endividamento das famílias brasileiras."
        )

        exibir_analise_peic()

        exibir_rodape()

    # =====================================================
    # 3. ANÁLISE SERASA
    # =====================================================

    elif pagina == "Serasa":

        exibir_analise_serasa()

        exibir_rodape()

# =============================================================================
# 21. EXECUÇÃO
# =============================================================================

if __name__ == "__main__":
    main()