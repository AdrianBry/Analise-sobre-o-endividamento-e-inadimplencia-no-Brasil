# -*- coding: utf-8 -*-
"""
ANÁLISE EXPLORATÓRIA — PEIC (CNC)

Objetivos:
1. Analisar o percentual de famílias endividadas.
2. Analisar famílias com dívidas em atraso.
3. Identificar as modalidades de dívida mais frequentes.
4. Analisar o comprometimento da renda.
5. Analisar o tempo médio de atraso e comprometimento.
6. Analisar correlações entre os indicadores.
7. Gerar gráficos, planilha Excel e relatório TXT.

Execute:
python analise_peic.py

Estrutura esperada:
dataset/Serie_Historica_Peic.xlsx

Pastas de saída criadas automaticamente:
Graficos_PEIC/
Relatorios_TXT/
Resultados_Excel/
"""

from pathlib import Path
import unicodedata
import warnings

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt


# ============================================================
# 1. CONFIGURAÇÕES E ORGANIZAÇÃO DAS PASTAS
# ============================================================

PASTA = Path(__file__).resolve().parent

PASTA_DATASET = PASTA / "dataset"
PASTA_GRAFICOS = PASTA / "Graficos_PEIC"
PASTA_RELATORIOS = PASTA / "Relatorios_TXT"
PASTA_RESULTADOS = PASTA / "Resultados_Excel"

NOME_ARQUIVO = "Serie_Historica_Peic.xlsx"

ARQUIVO_RESULTADOS = (
    PASTA_RESULTADOS / "Resultados_PEIC.xlsx"
)

ARQUIVO_RELATORIO = (
    PASTA_RELATORIOS / "Relatorio_PEIC.txt"
)

# Criar pastas de saída caso não existam.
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

warnings.filterwarnings(
    "ignore",
    category=FutureWarning
)


# ============================================================
# 2. FUNÇÕES AUXILIARES
# ============================================================

def normalizar_texto(texto):
    """Remove acentos e padroniza textos para comparação."""

    texto = str(texto).strip().lower()

    texto = unicodedata.normalize(
        "NFKD",
        texto
    )

    texto = "".join(
        caractere
        for caractere in texto
        if not unicodedata.combining(caractere)
    )

    return texto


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


def formatar_percentual(valor):
    if pd.isna(valor):
        return "N/D"

    return f"{valor:.2f}%"


def formatar_numero(valor, casas=2):
    if pd.isna(valor):
        return "N/D"

    return f"{valor:.{casas}f}"


def formatar_data(data):
    if pd.isna(data):
        return "N/D"

    return data.strftime("%m/%Y")


def variacao_pontos_percentuais(inicial, final):
    if pd.isna(inicial) or pd.isna(final):
        return np.nan

    return final - inicial


def variacao_relativa(inicial, final):
    if pd.isna(inicial) or pd.isna(final) or inicial == 0:
        return np.nan

    return ((final / inicial) - 1) * 100


def identificar_coluna(dados, trecho):
    """Localiza uma coluna ignorando acentos e diferenças de caixa."""

    trecho_normalizado = normalizar_texto(trecho)

    encontrados = [
        coluna
        for coluna in dados.columns
        if trecho_normalizado in normalizar_texto(coluna)
    ]

    if encontrados:
        return encontrados[0]

    return None


def localizar_arquivo():
    """Localiza a planilha de entrada na pasta dataset."""

    arquivo = PASTA_DATASET / NOME_ARQUIVO

    if not arquivo.exists():
        raise FileNotFoundError(
            "\nArquivo da PEIC não encontrado!\n"
            f"Arquivo esperado: {NOME_ARQUIVO}\n"
            f"Pasta procurada: {PASTA_DATASET}\n\n"
            "Verifique se a planilha está dentro da pasta dataset."
        )

    return arquivo


def obter_indicadores_percentuais():
    """Retorna os nomes conhecidos dos indicadores percentuais."""

    return [
        "Familias Endividadas (% do total de famílias)",
        "Familias com dívidas em atraso (% do total de famílias)",
        "Não terão condição de pagar dívidas em atraso (% do total de famílias)",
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
        "Parcela média da renda comprometida com dívida (% da renda)"
    ]


def obter_colunas_modalidades(dados):
    """Identifica as modalidades de dívida existentes na base."""

    modalidades = [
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
        "Não respondeu"
    ]

    colunas = []

    for modalidade in modalidades:
        coluna = identificar_coluna(dados, modalidade)

        if coluna is not None and coluna not in colunas:
            colunas.append(coluna)

    return colunas


def obter_colunas_duracao(dados):
    """Identifica as variáveis de duração, que não são percentuais."""

    termos = [
        "Tempo médio de pagamento em atraso",
        "Tempo médio de comprometimento"
    ]

    colunas = []

    for termo in termos:
        coluna = identificar_coluna(dados, termo)

        if coluna is not None and coluna not in colunas:
            colunas.append(coluna)

    return colunas


# ============================================================
# 3. IMPORTAÇÃO E TRATAMENTO DOS DADOS
# ============================================================

def carregar_dados():

    print("\nIMPORTANDO DADOS DA PEIC...")

    arquivo = localizar_arquivo()

    try:
        bruto = pd.read_excel(
            arquivo,
            sheet_name="PEIC",
            header=None
        )

    except ValueError as erro:
        raise ValueError(
            "Não foi possível localizar a aba 'PEIC' "
            "na planilha de entrada."
        ) from erro

    if bruto.empty or bruto.shape[0] < 2 or bruto.shape[1] < 2:
        raise ValueError(
            "A planilha está vazia ou não possui a estrutura esperada."
        )

    # Primeira linha contém as datas.
    datas = pd.to_datetime(
        bruto.iloc[0, 1:],
        errors="coerce"
    )

    # Primeira coluna contém os nomes dos indicadores.
    indicadores = bruto.iloc[1:, 0].astype(str).str.strip()

    # Demais células contêm os valores.
    valores = bruto.iloc[1:, 1:].copy()

    dados = valores.copy()

    dados.index = indicadores
    dados.columns = datas

    dados.index.name = "Indicador"

    # Remover colunas sem datas válidas.
    dados = dados.loc[:, dados.columns.notna()]

    # Remover colunas sem valores.
    dados = dados.dropna(axis=1, how="all")

    # Transpor: cada linha passa a representar um mês.
    dados = dados.T

    dados.index.name = "Data"

    dados = dados.reset_index()

    # Remover datas inválidas.
    dados = dados.dropna(subset=["Data"])

    # Remover indicadores sem nome.
    dados = dados.loc[
        :,
        [
            coluna
            for coluna in dados.columns
            if coluna == "Data"
            or str(coluna).strip().lower() not in ["", "nan", "none"]
        ]
    ]

    # Converter as colunas numéricas.
    for coluna in dados.columns:

        if coluna == "Data":
            continue

        dados[coluna] = pd.to_numeric(
            dados[coluna],
            errors="coerce"
        )

    # Ordenar cronologicamente.
    dados = dados.sort_values("Data")

    dados = dados.reset_index(drop=True)

    # Identificar variáveis que não são percentuais.
    colunas_duracao = obter_colunas_duracao(dados)

    # Converter percentuais de fração para porcentagem.
    # Exemplo: 0.775 passa a representar 77.5%.
    # A conversão ocorre uma única vez.
    for coluna in dados.columns:

        if coluna == "Data":
            continue

        if coluna not in colunas_duracao:

            dados[coluna] = dados[coluna] * 100

    # Verificar se há dados disponíveis.
    if dados.empty:
        raise ValueError(
            "Nenhum registro válido foi encontrado na planilha."
        )

    if dados["Data"].isna().all():
        raise ValueError(
            "Não foram identificadas datas válidas na planilha."
        )

    print("\nDados importados com sucesso!")

    print(
        "Arquivo utilizado:",
        arquivo.name
    )

    print(
        "Período:",
        formatar_data(dados["Data"].min()),
        "até",
        formatar_data(dados["Data"].max())
    )

    print(
        "Quantidade de meses:",
        len(dados)
    )

    print(
        "Quantidade de indicadores:",
        len(dados.columns) - 1
    )

    return dados


# ============================================================
# 4. ANÁLISE DOS INDICADORES PRINCIPAIS
# ============================================================

def analisar_indicadores(dados):

    print("\nANÁLISE DOS INDICADORES PRINCIPAIS")

    indicadores = {
        "Famílias endividadas":
            identificar_coluna(dados, "Familias Endividadas"),

        "Famílias com dívidas em atraso":
            identificar_coluna(dados, "Familias com dívidas em atraso"),

        "Famílias sem condições de pagar":
            identificar_coluna(dados, "Não terão condição de pagar")
    }

    resultados = []

    for nome, coluna in indicadores.items():

        if coluna is None:
            print(f"Indicador não encontrado: {nome}")
            continue

        serie = dados[coluna].dropna()

        if serie.empty:
            print(f"Indicador sem valores: {nome}")
            continue

        inicial = serie.iloc[0]
        final = serie.iloc[-1]

        resultados.append({
            "Indicador": nome,
            "Primeiro valor (%)": inicial,
            "Último valor (%)": final,
            "Variação (p.p.)":
                variacao_pontos_percentuais(inicial, final),
            "Variação relativa (%)":
                variacao_relativa(inicial, final),
            "Média (%)": serie.mean(),
            "Mínimo (%)": serie.min(),
            "Máximo (%)": serie.max()
        })

        print(f"\n{nome}")

        print(
            "Primeiro valor:",
            formatar_percentual(inicial)
        )

        print(
            "Último valor:",
            formatar_percentual(final)
        )

        print(
            "Variação:",
            f"{variacao_pontos_percentuais(inicial, final):+.2f} p.p."
        )

    return pd.DataFrame(resultados)


# ============================================================
# 5. ANÁLISE DOS TIPOS DE DÍVIDA
# ============================================================

def analisar_tipos_divida(dados):

    print("\nANÁLISE DOS TIPOS DE DÍVIDA")

    colunas = obter_colunas_modalidades(dados)

    if not colunas:
        print("Nenhuma modalidade de dívida identificada.")
        return pd.DataFrame()

    resultados = []

    for coluna in colunas:

        serie = dados[coluna].dropna()

        if serie.empty:
            continue

        resultados.append({
            "Tipo de dívida": coluna,
            "Primeiro valor (%)": serie.iloc[0],
            "Último valor (%)": serie.iloc[-1],
            "Variação (p.p.)":
                serie.iloc[-1] - serie.iloc[0],
            "Média (%)": serie.mean(),
            "Máximo (%)": serie.max(),
            "Mínimo (%)": serie.min()
        })

    if not resultados:
        return pd.DataFrame()

    resultado = pd.DataFrame(resultados)

    resultado = resultado.sort_values(
        "Último valor (%)",
        ascending=False
    ).reset_index(drop=True)

    print("\nRanking das modalidades no último mês:")

    print(
        resultado[
            [
                "Tipo de dívida",
                "Último valor (%)",
                "Variação (p.p.)"
            ]
        ].to_string(index=False)
    )

    return resultado


# ============================================================
# 6. ANÁLISE DO COMPROMETIMENTO E DOS ATRASOS
# ============================================================

def analisar_comprometimento(dados):

    print("\nANÁLISE DO COMPROMETIMENTO FINANCEIRO")

    termos = [
        "Tempo médio de pagamento em atraso",
        "Tempo médio de comprometimento",
        "Parcela média da renda comprometida"
    ]

    resultados = []

    for termo in termos:

        coluna = identificar_coluna(dados, termo)

        if coluna is None:
            print(f"Indicador não encontrado: {termo}")
            continue

        serie = dados[coluna].dropna()

        if serie.empty:
            continue

        resultados.append({
            "Indicador": coluna,
            "Primeiro valor": serie.iloc[0],
            "Último valor": serie.iloc[-1],
            "Variação absoluta":
                serie.iloc[-1] - serie.iloc[0],
            "Média": serie.mean(),
            "Mínimo": serie.min(),
            "Máximo": serie.max()
        })

        print(f"\n{coluna}")

        print(
            "Primeiro valor:",
            formatar_numero(serie.iloc[0])
        )

        print(
            "Último valor:",
            formatar_numero(serie.iloc[-1])
        )

    return pd.DataFrame(resultados)


# ============================================================
# 7. ANÁLISE DE CORRELAÇÃO
# ============================================================

def analisar_correlacoes(dados):

    print("\nANÁLISE DE CORRELAÇÃO")

    termos = [
        "Familias Endividadas",
        "Familias com dívidas em atraso",
        "Não terão condição de pagar",
        "Parcela média da renda comprometida",
        "Tempo médio de comprometimento",
        "Tempo médio de pagamento em atraso"
    ]

    colunas = []

    for termo in termos:

        coluna = identificar_coluna(dados, termo)

        if coluna is not None and coluna not in colunas:
            colunas.append(coluna)

    if len(colunas) < 2:
        print("Dados insuficientes para calcular correlações.")
        return None

    base_correlacao = dados[colunas].copy()

    # Remover variáveis sem variação.
    base_correlacao = base_correlacao.loc[
        :,
        base_correlacao.nunique(dropna=True) > 1
    ]

    if base_correlacao.shape[1] < 2:
        print("Dados insuficientes para calcular correlações.")
        return None

    matriz = base_correlacao.corr(
        method="pearson",
        min_periods=3
    )

    matriz_spearman = base_correlacao.corr(
        method="spearman",
        min_periods=3
    )

    print("\nCorrelação de Pearson:")
    print(matriz.round(3))

    print("\nCorrelação de Spearman:")
    print(matriz_spearman.round(3))

    return matriz, matriz_spearman


# ============================================================
# 8. GRÁFICOS — EVOLUÇÃO DOS INDICADORES
# ============================================================

def grafico_evolucao(dados):

    print("\nGERANDO GRÁFICOS DE EVOLUÇÃO...")

    indicadores = [
        ("Familias Endividadas", "Familias_Endividadas.png"),
        ("Familias com dívidas em atraso", "Dividas_em_Atraso.png"),
        ("Não terão condição de pagar", "Sem_Condicoes_Pagar.png")
    ]

    for termo, arquivo in indicadores:

        coluna = identificar_coluna(dados, termo)

        if coluna is None:
            continue

        base = dados[["Data", coluna]].dropna()

        if base.empty:
            continue

        plt.figure()

        plt.plot(
            base["Data"],
            base[coluna],
            marker="o",
            linewidth=2
        )

        plt.title(coluna)
        plt.xlabel("Data")
        plt.ylabel("Percentual de famílias (%)")
        plt.xticks(rotation=45)

        salvar_grafico(arquivo)


# ============================================================
# 9. GRÁFICO — MODALIDADES DE DÍVIDA
# ============================================================

def grafico_tipos_divida(dados):

    colunas = obter_colunas_modalidades(dados)

    # Excluir respostas que não representam modalidades de dívida.
    colunas = [
        coluna
        for coluna in colunas
        if normalizar_texto(coluna) not in [
            "nao sabe",
            "nao respondeu"
        ]
    ]

    if not colunas:
        print("Não há modalidades disponíveis para o gráfico.")
        return

    plt.figure(figsize=(13, 7))

    for coluna in colunas:

        base = dados[["Data", coluna]].dropna()

        if base.empty:
            continue

        plt.plot(
            base["Data"],
            base[coluna],
            marker="o",
            label=coluna
        )

    plt.title("Evolução das modalidades de dívida")
    plt.xlabel("Data")
    plt.ylabel("Participação entre famílias endividadas (%)")

    plt.legend(
        loc="center left",
        bbox_to_anchor=(1, 0.5)
    )

    plt.xticks(rotation=45)

    salvar_grafico("Evolucao_Tipos_Divida.png")


# ============================================================
# 10. GRÁFICO — COMPROMETIMENTO FINANCEIRO
# ============================================================

def grafico_comprometimento(dados):

    coluna = identificar_coluna(
        dados,
        "Parcela média da renda comprometida"
    )

    if coluna is None:
        print("Indicador de comprometimento não encontrado.")
        return

    base = dados[["Data", coluna]].dropna()

    if base.empty:
        return

    plt.figure()

    plt.plot(
        base["Data"],
        base[coluna],
        marker="o",
        linewidth=2
    )

    plt.title("Parcela média da renda comprometida com dívidas")
    plt.xlabel("Data")
    plt.ylabel("Percentual da renda (%)")

    plt.xticks(rotation=45)

    salvar_grafico("Comprometimento_Renda.png")


# ============================================================
# 11. GRÁFICO — TEMPO DE ATRASO E COMPROMETIMENTO
# ============================================================

def grafico_tempos(dados):

    termos = [
        "Tempo médio de pagamento em atraso",
        "Tempo médio de comprometimento"
    ]

    encontrou = False

    plt.figure()

    for termo in termos:

        coluna = identificar_coluna(dados, termo)

        if coluna is None:
            continue

        base = dados[["Data", coluna]].dropna()

        if base.empty:
            continue

        encontrou = True

        plt.plot(
            base["Data"],
            base[coluna],
            marker="o",
            label=coluna
        )

    if not encontrou:
        plt.close()
        print("Indicadores de duração não encontrados.")
        return

    plt.title("Tempo médio de atraso e comprometimento")
    plt.xlabel("Data")
    plt.ylabel("Tempo (dias ou meses)")
    plt.legend()
    plt.xticks(rotation=45)

    salvar_grafico("Tempo_Atraso_Comprometimento.png")


# ============================================================
# 12. RELATÓRIO AUTOMÁTICO
# ============================================================

def gerar_relatorio(
    dados,
    indicadores,
    tipos_divida,
    comprometimento,
    correlacoes
):

    print("\nGERANDO RELATÓRIO...")

    linhas = []

    linhas.append("=" * 70)
    linhas.append("RELATÓRIO DE ANÁLISE — PEIC")
    linhas.append(
        "Pesquisa de Endividamento e Inadimplência do Consumidor"
    )
    linhas.append("=" * 70)

    linhas.append("")

    linhas.append("1. INFORMAÇÕES GERAIS")

    linhas.append(
        f"Arquivo utilizado: {NOME_ARQUIVO}"
    )

    linhas.append(
        f"Período: {formatar_data(dados['Data'].min())} "
        f"a {formatar_data(dados['Data'].max())}"
    )

    linhas.append(
        f"Quantidade de meses: {len(dados)}"
    )

    linhas.append("")

    linhas.append("2. INDICADORES PRINCIPAIS")

    if indicadores.empty:
        linhas.append("Nenhum indicador principal foi identificado.")

    else:
        for _, linha in indicadores.iterrows():

            linhas.append("")
            linhas.append(linha["Indicador"])

            linhas.append(
                f"Primeiro valor: "
                f"{formatar_percentual(linha['Primeiro valor (%)'])}"
            )

            linhas.append(
                f"Último valor: "
                f"{formatar_percentual(linha['Último valor (%)'])}"
            )

            linhas.append(
                f"Variação: "
                f"{linha['Variação (p.p.)']:+.2f} p.p."
            )

            linhas.append(
                f"Variação relativa: "
                f"{formatar_percentual(linha['Variação relativa (%)'])}"
            )

            linhas.append(
                f"Média: "
                f"{formatar_percentual(linha['Média (%)'])}"
            )

            linhas.append(
                f"Mínimo: "
                f"{formatar_percentual(linha['Mínimo (%)'])}"
            )

            linhas.append(
                f"Máximo: "
                f"{formatar_percentual(linha['Máximo (%)'])}"
            )

    linhas.append("")
    linhas.append("3. MODALIDADES DE DÍVIDA")

    if tipos_divida.empty:

        linhas.append(
            "Nenhuma modalidade de dívida foi identificada."
        )

    else:

        for _, linha in tipos_divida.iterrows():

            linhas.append(
                f"{linha['Tipo de dívida']}: "
                f"{formatar_percentual(linha['Último valor (%)'])}"
            )

        maior = tipos_divida.iloc[0]

        linhas.append("")
        linhas.append(
            "Modalidade com maior participação no último mês: "
            f"{maior['Tipo de dívida']} "
            f"({formatar_percentual(maior['Último valor (%)'])})."
        )

    linhas.append("")
    linhas.append("4. COMPROMETIMENTO E ATRASOS")

    if comprometimento.empty:

        linhas.append(
            "Nenhum indicador de comprometimento ou duração foi identificado."
        )

    else:

        for _, linha in comprometimento.iterrows():

            linhas.append("")
            linhas.append(linha["Indicador"])

            linhas.append(
                f"Primeiro valor: "
                f"{formatar_numero(linha['Primeiro valor'])}"
            )

            linhas.append(
                f"Último valor: "
                f"{formatar_numero(linha['Último valor'])}"
            )

            linhas.append(
                f"Média: "
                f"{formatar_numero(linha['Média'])}"
            )

            linhas.append(
                f"Mínimo: "
                f"{formatar_numero(linha['Mínimo'])}"
            )

            linhas.append(
                f"Máximo: "
                f"{formatar_numero(linha['Máximo'])}"
            )

    linhas.append("")
    linhas.append("5. ANÁLISE DE CORRELAÇÃO")

    if correlacoes is None:

        linhas.append(
            "Não foi possível calcular as correlações "
            "devido à insuficiência de dados."
        )

    else:

        matriz, matriz_spearman = correlacoes

        linhas.append("")
        linhas.append("Correlação de Pearson:")

        linhas.extend(
            matriz.round(3).to_string().splitlines()
        )

        linhas.append("")
        linhas.append("Correlação de Spearman:")

        linhas.extend(
            matriz_spearman.round(3).to_string().splitlines()
        )

    linhas.append("")
    linhas.append("6. CONSIDERAÇÕES METODOLÓGICAS")

    linhas.append(
        "- A PEIC apresenta indicadores de endividamento e "
        "inadimplência das famílias."
    )

    linhas.append(
        "- A participação dos tipos de dívida utiliza como "
        "referência as famílias endividadas."
    )

    linhas.append(
        "- As modalidades de dívida podem coexistir na mesma família; "
        "suas participações não são categorias mutuamente exclusivas."
    )

    linhas.append(
        "- As variações dos indicadores percentuais são expressas "
        "em pontos percentuais."
    )

    linhas.append(
        "- Correlação não demonstra causalidade."
    )

    linhas.append(
        "- Os resultados se limitam ao período e à cobertura "
        "da série disponibilizada."
    )

    linhas.append("")
    linhas.append("=" * 70)
    linhas.append("FIM DO RELATÓRIO")
    linhas.append("=" * 70)

    with open(
        ARQUIVO_RELATORIO,
        "w",
        encoding="utf-8"
    ) as arquivo:

        arquivo.write("\n".join(linhas))

    print(
        "Relatório salvo:",
        ARQUIVO_RELATORIO
    )


# ============================================================
# 13. EXPORTAÇÃO PARA EXCEL
# ============================================================

def exportar_excel(
    dados,
    indicadores,
    tipos_divida,
    comprometimento,
    correlacoes
):

    print("\nEXPORTANDO RESULTADOS PARA EXCEL...")

    with pd.ExcelWriter(
        ARQUIVO_RESULTADOS,
        engine="openpyxl"
    ) as writer:

        dados.to_excel(
            writer,
            sheet_name="Dados_Tratados",
            index=False
        )

        indicadores.to_excel(
            writer,
            sheet_name="Indicadores",
            index=False
        )

        tipos_divida.to_excel(
            writer,
            sheet_name="Tipos_Divida",
            index=False
        )

        comprometimento.to_excel(
            writer,
            sheet_name="Comprometimento",
            index=False
        )

        if correlacoes is not None:

            correlacoes[0].to_excel(
                writer,
                sheet_name="Correlacao_Pearson"
            )

            correlacoes[1].to_excel(
                writer,
                sheet_name="Correlacao_Spearman"
            )

        # Ajustar largura das colunas.
        for planilha in writer.sheets.values():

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

            # Congelar cabeçalho.
            planilha.freeze_panes = "A2"

            # Aplicar filtro automático.
            planilha.auto_filter.ref = planilha.dimensions

    print(
        "Planilha salva:",
        ARQUIVO_RESULTADOS
    )


# ============================================================
# 14. EXECUÇÃO PRINCIPAL
# ============================================================

def main():

    print("=" * 65)
    print("INICIANDO ANÁLISE EXPLORATÓRIA DA PEIC")
    print("=" * 65)

    try:

        # 1. Importação e tratamento.
        dados = carregar_dados()

        # 2. Análises.
        indicadores = analisar_indicadores(dados)

        tipos_divida = analisar_tipos_divida(dados)

        comprometimento = analisar_comprometimento(dados)

        correlacoes = analisar_correlacoes(dados)

        # 3. Gráficos.
        grafico_evolucao(dados)

        grafico_tipos_divida(dados)

        grafico_comprometimento(dados)

        grafico_tempos(dados)

        # 4. Relatório.
        gerar_relatorio(
            dados,
            indicadores,
            tipos_divida,
            comprometimento,
            correlacoes
        )

        # 5. Exportação.
        exportar_excel(
            dados,
            indicadores,
            tipos_divida,
            comprometimento,
            correlacoes
        )

        print("\n" + "=" * 65)
        print("ANÁLISE DA PEIC CONCLUÍDA!")
        print("=" * 65)

        print("\nARQUIVOS GERADOS:")

        print(f"- {ARQUIVO_RESULTADOS}")
        print(f"- {ARQUIVO_RELATORIO}")
        print(f"- {PASTA_GRAFICOS}")

    except FileNotFoundError as erro:

        print("\nERRO DE ARQUIVO:")
        print(erro)

    except Exception as erro:

        print("\nERRO DURANTE A ANÁLISE:")
        print(f"{type(erro).__name__}: {erro}")

        raise


if __name__ == "__main__":
    main()
