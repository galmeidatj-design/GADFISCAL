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

    # Alinha a grade com a largura total da seção (terminando sob o botão "Restaurar todas")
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


def exibir_resumo_filtrado(df: pd.DataFrame) -> None:
    if df.empty:
        return

    cols_kpi = st.columns(3)
    cols_kpi[0].caption(f"**Registros exibidos:** {formatar_inteiro_br(len(df))}")

    col_cbs = next((c for c in df.columns if c.strip().lower() == "v_cbs"), None)
    if col_cbs:
        soma_cbs = pd.to_numeric(df[col_cbs], errors="coerce").fillna(0).sum()
        cols_kpi[1].caption(f"**Soma V_CBS no filtro:** {formatar_moeda_br(soma_cbs)}")
    else:
        cols_kpi[1].caption("")

    col_nf = next((c for c in df.columns if c.strip().lower() in {"v_nf", "v_prod"}), None)
    if col_nf:
        soma_val = pd.to_numeric(df[col_nf], errors="coerce").fillna(0).sum()
        cols_kpi[2].caption(f"**Soma {col_nf.upper()} no filtro:** {formatar_moeda_br(soma_val)}")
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
    with b
