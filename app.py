from datetime import datetime
import io
import os
import pandas as pd
import psycopg
import streamlit as st

st.set_page_config(
    page_title="Auditoria Fiscal NF-e (IBS/CBS)",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.6rem;
            padding-bottom: 2rem;
        }
        [data-testid="stMetric"] {
            background-color: rgba(128, 128, 128, 0.06);
            border: 1px solid rgba(128, 128, 128, 0.16);
            border-radius: 10px;
            padding: 12px 16px;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.45rem;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
        }
        .stTabs [data-baseweb="tab"] {
            padding: 8px 16px;
            border-radius: 8px 8px 0 0;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

OPCOES_LINHAS = [10, 20, 30, 40, 50, 60, 70, 80, 90, 100]


def formatar_moeda_br(valor: float) -> str:
    return f"R$ {float(valor or 0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def formatar_inteiro_br(valor: int | float) -> str:
    return f"{int(valor or 0):,}".replace(",", ".")


def get_database_url() -> str:
    if "DATABASE_URL" in st.secrets:
        return str(st.secrets["DATABASE_URL"]).strip()
    return os.environ.get("DATABASE_URL", "").strip()


@st.cache_data(ttl=60)
def carregar_dados(db_url: str) -> dict[str, pd.DataFrame]:
    consultas = {
        "resumo": "SELECT * FROM vw_auditoria_resumo_executivo;",
        "divergencias": "SELECT * FROM vw_auditoria_divergencias_reais ORDER BY documento_id, n_item, achado_id;",
        "itens_ibscbs": "SELECT * FROM vw_auditoria_itens_ibscbs ORDER BY documento_id, n_item;",
        "por_uf": "SELECT * FROM vw_totais_por_uf_nfe ORDER BY total_documentos DESC;",
        "por_regra": "SELECT * FROM vw_totais_por_regra_nfe ORDER BY qtd_ocorrencias DESC;",
    }
    dados = {}
    with psycopg.connect(db_url) as conn:
        for chave, sql in consultas.items():
            df = pd.read_sql_query(sql, conn)
            for col in df.select_dtypes(include=["datetimetz"]).columns:
                df[col] = df[col].dt.tz_localize(None)
            dados[chave] = df
    return dados


def gerar_excel_bytes(dados: dict[str, pd.DataFrame]) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for nome_aba, df in dados.items():
            df.to_excel(writer, sheet_name=nome_aba[:31], index=False)
    buffer.seek(0)
    return buffer.getvalue()


def selecionar_colunas_tabela(df: pd.DataFrame, key: str) -> pd.DataFrame:
    if df.empty:
        return df

    todas_colunas = list(df.columns)
    key_selecao = f"cols_{key}"
    key_reset = f"reset_cols_{key}"

    if st.session_state.get(key_reset, False):
        st.session_state[key_selecao] = todas_colunas
        st.session_state[key_reset] = False

    if key_selecao not in st.session_state:
        st.session_state[key_selecao] = todas_colunas
    else:
        st.session_state[key_selecao] = [
            c for c in st.session_state[key_selecao] if c in todas_colunas
        ]

    c1, c2 = st.columns([0.82, 0.18], vertical_alignment="bottom")
    with c1:
        colunas_escolhidas = st.multiselect(
            "Colunas na grade (remova com × ou adicione/ordene clicando)",
            options=todas_colunas,
            placeholder="Selecione as colunas da grade...",
            key=key_selecao,
        )
    with c2:
        if st.button("Restaurar todas", key=f"btn_reset_{key}", use_container_width=True):
            st.session_state[key_reset] = True
            st.rerun()

    if not colunas_escolhidas:
        st.warning("Selecione ao menos uma coluna para exibir a grade.")
        return pd.DataFrame()

    return df[colunas_escolhidas]


def limitar_linhas_tabela(df: pd.DataFrame, key: str) -> pd.DataFrame:
    if df.empty:
        return df

    qtd_linhas = st.selectbox(
        "Quantidade de linhas exibidas",
        options=OPCOES_LINHAS,
        index=0,  # Começa exibindo 10 linhas; escolha de 10 em 10 até 100
        key=f"linhas_{key}",
    )
    return df.head(int(qtd_linhas))


def exibir_tabela_com_respiro(df: pd.DataFrame, key: str) -> None:
    if df.empty:
        st.info("Nenhum registro encontrado para os critérios selecionados.")
        return

    df_view = df.copy()
    col_respiro = " "
    df_view[col_respiro] = ""  # Coluna final de respiro com tamanho fixo

    col_config = {
        col_respiro: st.column_config.TextColumn(col_respiro, width=40),
    }

    for nome_col in df_view.columns:
        col_limpa = nome_col.strip().lower()
        if col_limpa == "v_cbs":
            col_config[nome_col] = st.column_config.NumberColumn(
                nome_col,
                format="%.2f",
                width="medium",
            )
        elif col_limpa in {
            "data_emissao",
            "uf_origem",
            "uf_destino",
            "n_item",
            "ncm",
            "cfop",
            "cst_ibscbs",
            "c_class_trib",
            "p_ibs_uf",
            "p_ibs_mun",
            "p_cbs",
        }:
            col_config[nome_col] = st.column_config.Column(
                nome_col,
                width="small",
            )

    st.dataframe(
        df_view,
        use_container_width=True,
        hide_index=True,
        column_config=col_config,
        key=key,
    )


def aplicar_filtro_uf_e_busca(
    df: pd.DataFrame,
    ufs_selecionadas: list[str],
    termo_busca: str,
) -> pd.DataFrame:
    if df.empty:
        return df

    filtrado = df.copy()

    if ufs_selecionadas:
        cols_uf = [c for c in ["uf_origem", "uf_destino", "uf"] if c in filtrado.columns]
        if cols_uf:
            mascara_uf = pd.Series(False, index=filtrado.index)
            for c in cols_uf:
                mascara_uf = mascara_uf | filtrado[c].astype(str).isin(ufs_selecionadas)
            filtrado = filtrado[mascara_uf]

    termo = termo_busca.strip().lower()
    if termo:
        cols_texto = [
            c for c in ["documento_id", "n_item", "ncm", "cfop", "x_prod", "regra", "descricao"]
            if c in filtrado.columns
        ]
        alvo = filtrado[cols_texto] if cols_texto else filtrado
        mascara_busca = alvo.astype(str).apply(
            lambda col: col.str.lower().str.contains(termo, na=False, regex=False)
        ).any(axis=1)
        filtrado = filtrado[mascara_busca]

    return filtrado


def exibir_resumo_filtrado(df_filtrado: pd.DataFrame, df_exibido: pd.DataFrame) -> None:
    if df_filtrado.empty:
        return

    cols_kpi = st.columns(3)
    cols_kpi[0].caption(
        f"**Exibindo:** {formatar_inteiro_br(len(df_exibido))} de {formatar_inteiro_br(len(df_filtrado))} registros"
    )

    col_cbs = next((c for c in df_exibido.columns if c.strip().lower() == "v_cbs"), None)
    if col_cbs:
        soma_cbs = pd.to_numeric(df_exibido[col_cbs], errors="coerce").fillna(0).sum()
        cols_kpi[1].caption(f"**Soma V_CBS exibida:** {formatar_moeda_br(soma_cbs)}")
    else:
        cols_kpi[1].caption("")

    col_nf = next((c for c in df_exibido.columns if c.strip().lower() in {"v_nf", "v_prod"}), None)
    if col_nf:
        soma_val = pd.to_numeric(df_exibido[col_nf], errors="coerce").fillna(0).sum()
        cols_kpi[2].caption(f"**Soma {col_nf.upper()} exibida:** {formatar_moeda_br(soma_val)}")
    else:
        cols_kpi[2].caption("")


db_url = get_database_url()
if not db_url:
    st.error("Configure `DATABASE_URL` em **Secrets** no painel do Streamlit Cloud (ou variável de ambiente).")
    st.stop()

if "ultima_atualizacao" not in st.session_state:
    st.session_state["ultima_atualizacao"] = datetime.now().strftime("%H:%M:%S")

dados = carregar_dados(db_url)
excel_bytes = gerar_excel_bytes(dados)

col_titulo, col_acoes = st.columns([0.68, 0.32], vertical_alignment="center")
with col_titulo:
    st.title("Auditoria Fiscal NF-e — IBS / CBS")
    st.caption(
        f"Painel conectado ao PostgreSQL (Supabase) • Última atualização: {st.session_state['ultima_atualizacao']}"
    )

with col_acoes:
    b1, b2 = st.columns(2)
    with b1:
        if st.button("Atualizar dados", use_container_width=True):
            st.cache_data.clear()
            st.session_state["ultima_atualizacao"] = datetime.now().strftime("%H:%M:%S")
            st.rerun()
    with b2:
        st.download_button(
            label="Exportar .xlsx",
            data=excel_bytes,
            file_name="auditoria_fiscal_nfe_ibscbs.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

resumo = dados["resumo"]
if not resumo.empty:
    row = resumo.iloc[0]
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Documentos", formatar_inteiro_br(row.get("total_documentos", 0)))
    m2.metric("Itens", formatar_inteiro_br(row.get("total_itens", 0)))
    m3.metric("Valor NF", formatar_moeda_br(row.get("soma_v_nf", 0)))
    m4.metric("Itens IBS/CBS", formatar_inteiro_br(row.get("itens_com_ibscbs", 0)))
    m5.metric("Divergências Reais", formatar_inteiro_br(row.get("divergencias_reais", 0)))

st.divider()

aba1, aba2, aba3, aba4 = st.tabs([
    "Divergências Reais",
    "Itens com IBS/CBS",
    "Totais por UF",
    "Regras e Exportação",
])

with aba1:
    st.subheader("Divergências Reais")
    df_div = dados["divergencias"]
    ufs_div = sorted(
        {
            str(u)
            for c in ["uf_origem", "uf_destino", "uf"]
            if c in df_div.columns
            for u in df_div[c].dropna().unique()
        }
    )
    f1, f2 = st.columns([0.45, 0.55])
    sel_uf_div = f1.multiselect(
        "Filtrar por UF",
        options=ufs_div,
        placeholder="Escolha uma ou mais UFs...",
        key="uf_div",
    )
    busca_div = f2.text_input(
        "Buscar por documento, item, NCM, CFOP ou produto",
        placeholder="Ex.: 5101, 23099010 ou descrição...",
        key="busca_div",
    )
    df_div_filtrado = aplicar_filtro_uf_e_busca(df_div, sel_uf_div, busca_div)
    df_div_colunas = selecionar_colunas_tabela(df_div_filtrado, key="tbl_divergencias")
    df_div_exibido = limitar_linhas_tabela(df_div_colunas, key="tbl_divergencias")
    exibir_resumo_filtrado(df_div_filtrado, df_div_exibido)
    exibir_tabela_com_respiro(df_div_exibido, key="tbl_divergencias")

with aba2:
    st.subheader("Itens com Bloco IBS/CBS Preenchido")
    df_itens = dados["itens_ibscbs"]
    ufs_itens = sorted(
        {
            str(u)
            for c in ["uf_origem", "uf_destino", "uf"]
            if c in df_itens.columns
            for u in df_itens[c].dropna().unique()
        }
    )
    f1, f2 = st.columns([0.45, 0.55])
    sel_uf_itens = f1.multiselect(
        "Filtrar por UF (origem ou destino)",
        options=ufs_itens,
        placeholder="Escolha uma ou mais UFs...",
        key="uf_itens",
    )
    busca_itens = f2.text_input(
        "Buscar por documento, NCM, CFOP ou produto",
        placeholder="Ex.: MG, SP, 5101 ou produto...",
        key="busca_itens",
    )
    df_itens_filtrado = aplicar_filtro_uf_e_busca(df_itens, sel_uf_itens, busca_itens)
    df_itens_colunas = selecionar_colunas_tabela(df_itens_filtrado, key="tbl_itens_ibscbs")
    df_itens_exibido = limitar_linhas_tabela(df_itens_colunas, key="tbl_itens_ibscbs")
    exibir_resumo_filtrado(df_itens_filtrado, df_itens_exibido)
    exibir_tabela_com_respiro(df_itens_exibido, key="tbl_itens_ibscbs")

with aba3:
    st.subheader("Totais por UF")
    df_uf = dados["por_uf"]
    ufs_tab = sorted(
        {
            str(u)
            for c in ["uf_origem", "uf_destino", "uf"]
            if c in df_uf.columns
            for u in df_uf[c].dropna().unique()
        }
    )
    sel_uf_tab = st.multiselect(
        "Filtrar UF",
        options=ufs_tab,
        placeholder="Escolha uma ou mais UFs...",
        key="uf_tab",
    )
    df_uf_filtrado = aplicar_filtro_uf_e_busca(df_uf, sel_uf_tab, "")
    df_uf_colunas = selecionar_colunas_tabela(df_uf_filtrado, key="tbl_por_uf")
    df_uf_exibido = limitar_linhas_tabela(df_uf_colunas, key="tbl_por_uf")
    exibir_resumo_filtrado(df_uf_filtrado, df_uf_exibido)
    exibir_tabela_com_respiro(df_uf_exibido, key="tbl_por_uf")

with aba4:
    st.subheader("Totais por Regra")
    df_regra = dados["por_regra"]
    busca_regra = st.text_input(
        "Filtrar regra ou descrição",
        placeholder="Digite parte do nome da regra...",
        key="busca_regra",
    )
    df_regra_filtrado = aplicar_filtro_uf_e_busca(df_regra, [], busca_regra)
    df_regra_colunas = selecionar_colunas_tabela(df_regra_filtrado, key="tbl_por_regra")
    df_regra_exibido = limitar_linhas_tabela(df_regra_colunas, key="tbl_por_regra")
    exibir_resumo_filtrado(df_regra_filtrado, df_regra_exibido)
    exibir_tabela_com_respiro(df_regra_exibido, key="tbl_por_regra")

    st.divider()
    st.subheader("Exportação Completa")
    st.caption("Baixe todas as visões consolidadas da auditoria em uma única planilha Excel.")
    st.download_button(
        label="Baixar Planilha Consolidada (.xlsx)",
        data=excel_bytes,
        file_name="auditoria_fiscal_nfe_ibscbs.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
