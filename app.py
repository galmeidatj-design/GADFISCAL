NOMES_ABAS_EXCEL = {
    "resumo": "Resumo_Executivo",
    "divergencias": "Divergencias_Reais",
    "itens_ibscbs": "Itens_IBSCBS",
    "por_uf": "Totais_por_UF",
    "por_regra": "Totais_por_Regra",
}


def invalidar_cache_gadfiscal() -> None:
    """Limpa o cache de leitura após importações de XML ou alterações de regras."""
    carregar_dados.clear()
    st.cache_data.clear()


def gerar_excel_gadfiscal(dados: dict[str, pd.DataFrame]) -> bytes:
    """Gera arquivo .xlsx multi-aba com openpyxl tratando fusos horários e DataFrames vazios."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        escreveu_alguma = False
        for chave, df in dados.items():
            if df is not None and not df.empty:
                df_export = df.copy()
                for col in df_export.select_dtypes(include=["datetimetz"]).columns:
                    df_export[col] = df_export[col].dt.tz_localize(None)
                nome_aba = NOMES_ABAS_EXCEL.get(chave, chave)[:31]
                df_export.to_excel(writer, sheet_name=nome_aba, index=False)
                escreveu_alguma = True
        if not escreveu_alguma:
            pd.DataFrame([{"aviso": "Sem registros para exportar"}]).to_excel(
                writer, sheet_name="Resumo", index=False
            )
    buffer.seek(0)
    return buffer.getvalue()


def botao_exportar_excel_gadfiscal(
    dados: dict[str, pd.DataFrame],
    key: str = "btn_exportar_xlsx_gadfiscal",
) -> None:
    """Renderiza o botão de download da planilha de auditoria em formato .xlsx."""
    xlsx_bytes = gerar_excel_gadfiscal(dados)
    nome_arquivo = f"gadfiscal_auditoria_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    st.download_button(
        label="📥 Exportar Auditoria (.xlsx)",
        data=xlsx_bytes,
        file_name=nome_arquivo,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=key,
        use_container_width=True,
    )


def renderizar_comparativo_achado(df_div: pd.DataFrame, key_prefix: str = "achado_comp") -> None:
    """Exibe rastreabilidade visual lado a lado: valor informado vs. recalculado/esperado."""
    if df_div is None or df_div.empty:
        st.info("Nenhuma divergência encontrada para os filtros selecionados.")
        return

    st.markdown("### Inspeção do Achado")
    rotulos = [
        f"#{r.get('achado_id', idx + 1)} | Doc {r.get('documento_id', '-')} | Item {r.get('n_item', '-')} | {r.get('regra', '-')}"
        for idx, (_, r) in enumerate(df_div.iterrows())
    ]
    escolha = st.selectbox(
        "Selecione uma divergência para detalhar",
        options=rotulos,
        key=f"{key_prefix}_select",
    )
    row = df_div.iloc[rotulos.index(escolha)]

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Documento", str(row.get("documento_id", "-")))
    m2.metric(
        "Item / NCM / CFOP",
        f"{row.get('n_item', '-')} • {row.get('ncm', '-')} • {row.get('cfop', '-')}",
    )
    m3.metric(
        "UF Origem → Destino",
        f"{row.get('uf_origem', '-')} → {row.get('uf_destino', '-')}",
    )
    m4.metric("Regra", str(row.get("regra", "-")))

    if "emitente" in row and pd.notna(row["emitente"]) and str(row["emitente"]).strip():
        st.caption(f"**Emitente:** {row['emitente']}")
    if "detalhe" in row and pd.notna(row["detalhe"]) and str(row["detalhe"]).strip():
        st.info(str(row["detalhe"]))

    pares_tributos = [
        ("CBS", "v_cbs", "v_cbs_calculado"),
        ("IBS UF", "v_ibs_uf_informado", "v_ibs_uf_calculado"),
        ("IBS Mun", "v_ibs_mun_informado", "v_ibs_mun_calculado"),
        ("Imposto Seletivo (IS)", "v_is", "v_is_calculado"),
    ]

    linhas_comp = []
    for nome_trib, col_inf, col_calc in pares_tributos:
        tem_inf = col_inf in row and pd.notna(row[col_inf])
        tem_calc = col_calc in row and pd.notna(row[col_calc])
        if tem_inf or tem_calc:
            v_inf = float(row[col_inf] or 0.0) if tem_inf else 0.0
            v_calc = float(row[col_calc] or 0.0) if tem_calc else 0.0
            linhas_comp.append({
                "Tributo": nome_trib,
                "Informado no XML": formatar_moeda_br(v_inf),
                "Recalculado / Esperado": formatar_moeda_br(v_calc),
                "Diferença": formatar_moeda_br(v_inf - v_calc),
            })

    if linhas_comp:
        st.dataframe(pd.DataFrame(linhas_comp), use_container_width=True, hide_index=True)
    elif "valor_ref" in row and pd.notna(row["valor_ref"]):
        st.metric("Valor de Referência", formatar_moeda_br(float(row["valor_ref"] or 0.0)))


def aplicar_filtros_e_paginar(
    df: pd.DataFrame,
    chave_prefixo: str,
    uf_origem: str = "TODAS",
    uf_destino: str = "TODAS",
    regra: str = "TODAS",
    busca_doc: str = "",
) -> pd.DataFrame:
    """Filtra o DataFrame e aplica paginação usando OPCOES_LINHAS."""
    if df is None or df.empty:
        return pd.DataFrame()

    filtrado = df.copy()
    if uf_origem != "TODAS" and "uf_origem" in filtrado.columns:
        filtrado = filtrado[filtrado["uf_origem"].fillna("") == uf_origem]
    if uf_destino != "TODAS" and "uf_destino" in filtrado.columns:
        filtrado = filtrado[filtrado["uf_destino"].fillna("") == uf_destino]
    if regra != "TODAS" and "regra" in filtrado.columns:
        filtrado = filtrado[filtrado["regra"].fillna("") == regra]
    if busca_doc.strip():
        termo = busca_doc.strip().lower()
        cols_busca = [
            c
            for c in ["documento_id", "chave_nfe", "emitente", "x_prod", "ncm"]
            if c in filtrado.columns
        ]
        if cols_busca:
            mascara = pd.Series(False, index=filtrado.index)
            for c in cols_busca:
                mascara = mascara | filtrado[c].astype(str).str.lower().str.contains(termo, na=False)
            filtrado = filtrado[mascara]

    total_linhas = len(filtrado)
    if total_linhas == 0:
        return filtrado

    c_tam, c_pag, c_info = st.columns([0.25, 0.25, 0.5])
    with c_tam:
        tam_pagina = st.selectbox(
            "Linhas por página",
            options=OPCOES_LINHAS,
            index=4,
            key=f"{chave_prefixo}_tam_pag",
        )
    total_paginas = max(1, (total_linhas + tam_pagina - 1) // tam_pagina)
    with c_pag:
        pagina = st.number_input(
            "Página",
            min_value=1,
            max_value=total_paginas,
            value=1,
            step=1,
            key=f"{chave_prefixo}_num_pag",
        )
    inicio = (int(pagina) - 1) * int(tam_pagina)
    fim = inicio + int(tam_pagina)
    with c_info:
        st.markdown(
            f"<div style='padding-top: 1.85rem; font-size: 0.9rem;'>Exibindo <b>{inicio + 1}–{min(fim, total_linhas)}</b> de <b>{formatar_inteiro_br(total_linhas)}</b> registros (pág. {int(pagina)}/{total_paginas})</div>",
            unsafe_allow_html=True,
        )

    return filtrado.iloc[inicio:fim]
