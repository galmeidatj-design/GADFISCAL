import io
import os
import pandas as pd
import psycopg
import streamlit as st

st.set_page_config(
    page_title="Auditoria Fiscal NF-e (IBS/CBS)",
    page_icon="📊",
    layout="wide",
)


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


st.title("Auditoria Fiscal NF-e — IBS / CBS")
st.caption("Visualização online conectada ao PostgreSQL (Supabase)")

db_url = get_database_url()
if not db_url:
    st.error("Configure `DATABASE_URL` em **Secrets** no painel do Streamlit Cloud (ou variável de ambiente).")
    st.stop()

if st.button("Atualizar dados"):
    st.cache_data.clear()

dados = carregar_dados(db_url)
resumo = dados["resumo"]

if not resumo.empty:
    row = resumo.iloc[0]
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Documentos", f"{int(row.get('total_documentos', 0)):,}".replace(",", "."))
    m2.metric("Itens", f"{int(row.get('total_itens', 0)):,}".replace(",", "."))
    m3.metric("Valor NF (R$)", f"{float(row.get('soma_v_nf', 0)):,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
    m4.metric("Itens IBS/CBS", f"{int(row.get('itens_com_ibscbs', 0)):,}".replace(",", "."))
    m5.metric("Divergências Reais", f"{int(row.get('divergencias_reais', 0)):,}".replace(",", "."))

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
    if df_div.empty:
        st.success("Nenhuma divergência real encontrada no momento.")
    else:
        st.dataframe(df_div, use_container_width=True, hide_index=True)

with aba2:
    st.subheader("Itens com Bloco IBS/CBS Preenchido")
    df_ibs = dados["itens_ibscbs"]
    ufs_disp = sorted(set(df_ibs["uf_origem"].dropna()).union(set(df_ibs["uf_destino"].dropna()))) if not df_ibs.empty else []
    uf_sel = st.multiselect("Filtrar por UF (origem ou destino)", ufs_disp)
    if uf_sel and not df_ibs.empty:
        df_ibs = df_ibs[df_ibs["uf_origem"].isin(uf_sel) | df_ibs["uf_destino"].isin(uf_sel)]
    st.dataframe(df_ibs, use_container_width=True, hide_index=True)

with aba3:
    st.subheader("Distribuição por UF")
    st.dataframe(dados["por_uf"], use_container_width=True, hide_index=True)

with aba4:
    st.subheader("Resumo por Regra")
    st.dataframe(dados["por_regra"], use_container_width=True, hide_index=True)
    xlsx_bytes = gerar_excel_bytes(dados)
    st.download_button(
        label="Baixar Excel Atualizado (.xlsx)",
        data=xlsx_bytes,
        file_name="auditoria_nfe_online.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
