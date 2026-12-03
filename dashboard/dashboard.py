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
