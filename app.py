import io
import os
import re
from datetime import datetime, date
from decimal import Decimal, ROUND_HALF_UP

import pandas as pd
import streamlit as st
from sqlalchemy import (
    create_engine,
    text,
    MetaData,
    Table,
    Column,
    Integer,
    String,
    Numeric,
    DateTime,
    UniqueConstraint,
)

st.set_page_config(
    page_title="GADFISCAL — Inteligência Fiscal, IBS/CBS e Créditos PIS/COFINS",
    page_icon="📊",
    layout="wide",
)

# ---------------------------------------------------------------------------
# Utilitários de Formatação e Cálculo Fiscal
# ---------------------------------------------------------------------------
def to_decimal(val) -> Decimal:
    if val is None or val == "":
        return Decimal("0.00")
    if isinstance(val, Decimal):
        return val
    s = str(val).strip()
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return Decimal(s)
    except Exception:
        return Decimal("0.00")

def fmt_brl(val) -> str:
    d = to_decimal(val).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    inteiro, frac = f"{d:.2f}".split(".")
    inteiro_fmt = re.sub(r"(\d)(?=(\d{3})+(?!\d))", r"\1.", inteiro)
    return f"R$ {inteiro_fmt},{frac}"

def fmt_sped_valor(val) -> str:
    d = to_decimal(val).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"{d:.2f}".replace(".", ",")

def limpar_cnpj(cnpj: str) -> str:
    return re.sub(r"\D", "", cnpj or "")[:14]

# ---------------------------------------------------------------------------
# Conexão e Schema PostgreSQL (com fallback em memória caso DATABASE_URL não exista)
# ---------------------------------------------------------------------------
DATABASE_URL = os.getenv("DATABASE_URL", "").strip()

@st.cache_resource
def get_engine():
    if DATABASE_URL:
        engine = create_engine(DATABASE_URL, pool_pre_ping=True)
        return engine
    return None

def garantir_tabela_creditos(engine):
    if engine is None:
        if "creditos_store" not in st.session_state:
            st.session_state["creditos_store"] = []
        return

    ddl = """
    CREATE TABLE IF NOT EXISTS controle_creditos_sped (
        id SERIAL PRIMARY KEY,
        usuario_id INTEGER NOT NULL DEFAULT 1,
        cnpj VARCHAR(14) NOT NULL,
        tributo VARCHAR(10) NOT NULL CHECK (tributo IN ('PIS', 'COFINS')),
        competencia VARCHAR(6) NOT NULL,
        per_apu_cred VARCHAR(6) NOT NULL,
        orig_cred VARCHAR(2) DEFAULT '01',
        cod_cred VARCHAR(3) NOT NULL,
        vl_cred_apu NUMERIC(15,2) DEFAULT 0,
        vl_cred_ant NUMERIC(15,2) DEFAULT 0,
        vl_cred_disp NUMERIC(15,2) DEFAULT 0,
        vl_cred_desc_efet NUMERIC(15,2) DEFAULT 0,
        vl_cred_per_efet NUMERIC(15,2) DEFAULT 0,
        vl_cred_dcomp_efet NUMERIC(15,2) DEFAULT 0,
        sld_cred_fim NUMERIC(15,2) DEFAULT 0,
        criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        UNIQUE (usuario_id, cnpj, tributo, competencia, per_apu_cred, cod_cred)
    );
    """
    with engine.begin() as conn:
        conn.execute(text(ddl))

def carregar_saldos_anteriores(engine, usuario_id: int, cnpj: str, tributo: str, competencia_atual: str) -> pd.DataFrame:
    cnpj_limpo = limpar_cnpj(cnpj)
    if engine is None:
        rows = [
            r for r in st.session_state.get("creditos_store", [])
            if r["usuario_id"] == usuario_id
            and r["cnpj"] == cnpj_limpo
            and r["tributo"] == tributo
            and r["competencia"] < competencia_atual
        ]
        if not rows:
            return pd.DataFrame(columns=["competencia", "per_apu_cred", "orig_cred", "cod_cred", "sld_cred_fim"])
        df = pd.DataFrame(rows)
        # Pega a última competência anterior registrada para cada per_apu_cred + cod_cred
        df = df.sort_values(["competencia", "per_apu_cred"]).groupby(["per_apu_cred", "orig_cred", "cod_cred"], as_index=False).last()
        return df

    query = text("""
        SELECT DISTINCT ON (per_apu_cred, orig_cred, cod_cred)
            competencia, per_apu_cred, orig_cred, cod_cred, sld_cred_fim
        FROM controle_creditos_sped
        WHERE usuario_id = :usuario_id
          AND cnpj = :cnpj
          AND tributo = :tributo
          AND competencia < :competencia_atual
        ORDER BY per_apu_cred, orig_cred, cod_cred, competencia DESC
    """)
    with engine.connect() as conn:
        df = pd.read_sql(query, conn, params={
            "usuario_id": usuario_id,
            "cnpj": cnpj_limpo,
            "tributo": tributo,
            "competencia_atual": competencia_atual,
        })
    return df

def salvar_competencia_creditos(
    engine,
    usuario_id: int,
    cnpj: str,
    tributo: str,
    competencia: str,
    df_encadeado: pd.DataFrame,
):
    cnpj_limpo = limpar_cnpj(cnpj)
    if df_encadeado.empty:
        return

    if engine is None:
        # Remove registros anteriores da mesma competência/tributo/cnpj para substituir
        st.session_state["creditos_store"] = [
            r for r in st.session_state.get("creditos_store", [])
            if not (
                r["usuario_id"] == usuario_id
                and r["cnpj"] == cnpj_limpo
                and r["tributo"] == tributo
                and r["competencia"] == competencia
            )
        ]
        for _, r in df_encadeado.iterrows():
            st.session_state["creditos_store"].append({
                "usuario_id": usuario_id,
                "cnpj": cnpj_limpo,
                "tributo": tributo,
                "competencia": competencia,
                "per_apu_cred": str(r["per_apu_cred"]),
                "orig_cred": str(r["orig_cred"]),
                "cod_cred": str(r["cod_cred"]),
                "vl_cred_apu": float(to_decimal(r["vl_cred_apu"])),
                "vl_cred_ant": float(to_decimal(r["vl_cred_ant"])),
                "vl_cred_disp": float(to_decimal(r["vl_cred_disp"])),
                "vl_cred_desc_efet": float(to_decimal(r["vl_cred_desc_efet"])),
                "vl_cred_per_efet": float(to_decimal(r["vl_cred_per_efet"])),
                "vl_cred_dcomp_efet": float(to_decimal(r["vl_cred_dcomp_efet"])),
                "sld_cred_fim": float(to_decimal(r["sld_cred_fim"])),
            })
        return

    upsert_sql = text("""
        INSERT INTO controle_creditos_sped (
            usuario_id, cnpj, tributo, competencia, per_apu_cred, orig_cred, cod_cred,
            vl_cred_apu, vl_cred_ant, vl_cred_disp,
            vl_cred_desc_efet, vl_cred_per_efet, vl_cred_dcomp_efet, sld_cred_fim
        ) VALUES (
            :usuario_id, :cnpj, :tributo, :competencia, :per_apu_cred, :orig_cred, :cod_cred,
            :vl_cred_apu, :vl_cred_ant, :vl_cred_disp,
            :vl_cred_desc_efet, :vl_cred_per_efet, :vl_cred_dcomp_efet, :sld_cred_fim
        )
        ON CONFLICT (usuario_id, cnpj, tributo, competencia, per_apu_cred, cod_cred)
        DO UPDATE SET
            orig_cred = EXCLUDED.orig_cred,
            vl_cred_apu = EXCLUDED.vl_cred_apu,
            vl_cred_ant = EXCLUDED.vl_cred_ant,
            vl_cred_disp = EXCLUDED.vl_cred_disp,
            vl_cred_desc_efet = EXCLUDED.vl_cred_desc_efet,
            vl_cred_per_efet = EXCLUDED.vl_cred_per_efet,
            vl_cred_dcomp_efet = EXCLUDED.vl_cred_dcomp_efet,
            sld_cred_fim = EXCLUDED.sld_cred_fim
    """)

    with engine.begin() as conn:
        for _, r in df_encadeado.iterrows():
            conn.execute(upsert_sql, {
                "usuario_id": usuario_id,
                "cnpj": cnpj_limpo,
                "tributo": tributo,
                "competencia": competencia,
                "per_apu_cred": str(r["per_apu_cred"]),
                "orig_cred": str(r["orig_cred"]),
                "cod_cred": str(r["cod_cred"]),
                "vl_cred_apu": to_decimal(r["vl_cred_apu"]),
                "vl_cred_ant": to_decimal(r["vl_cred_ant"]),
                "vl_cred_disp": to_decimal(r["vl_cred_disp"]),
                "vl_cred_desc_efet": to_decimal(r["vl_cred_desc_efet"]),
                "vl_cred_per_efet": to_decimal(r["vl_cred_per_efet"]),
                "vl_cred_dcomp_efet": to_decimal(r["vl_cred_dcomp_efet"]),
                "sld_cred_fim": to_decimal(r["sld_cred_fim"]),
            })

# ---------------------------------------------------------------------------
# Parser SPED EFD-Contribuições (Extração de Débitos M200 / M600 e CNPJ)
# ---------------------------------------------------------------------------
def extrair_info_sped(conteudo_txt: str) -> dict:
    info = {
        "cnpj": "",
        "debito_pis": Decimal("0.00"),
        "debito_cofins": Decimal("0.00"),
        "credito_informado_1100": Decimal("0.00"),
        "credito_informado_1500": Decimal("0.00"),
    }
    for linha in conteudo_txt.splitlines():
        partes = linha.split("|")
        if len(partes) < 3:
            continue
        reg = partes[1].strip()
        if reg == "0000" and len(partes) > 8:
            # Em EFD-Contribuições, campo 08 costuma ser CNPJ
            for cand in partes[6:10]:
                dig = re.sub(r"\D", "", cand)
                if len(dig) == 14:
                    info["cnpj"] = dig
                    break
        elif reg == "M200":
            # VL_TOT_CONT_NC_PER (campo 2) + VL_TOT_CONT_CUM_PER (campo 6) quando aplicável
            vl_nc = to_decimal(partes[2]) if len(partes) > 2 else Decimal("0.00")
            vl_cum = to_decimal(partes[6]) if len(partes) > 6 else Decimal("0.00")
            info["debito_pis"] += (vl_nc + vl_cum)
        elif reg == "M600":
            vl_nc = to_decimal(partes[2]) if len(partes) > 2 else Decimal("0.00")
            vl_cum = to_decimal(partes[6]) if len(partes) > 6 else Decimal("0.00")
            info["debito_cofins"] += (vl_nc + vl_cum)
        elif reg == "1100" and len(partes) > 18:
            info["credito_informado_1100"] += to_decimal(partes[18])
        elif reg == "1500" and len(partes) > 18:
            info["credito_informado_1500"] += to_decimal(partes[18])
    return info

# ---------------------------------------------------------------------------
# Encadeamento FIFO de Créditos e Geração dos Registros 1100 / 1500
# ---------------------------------------------------------------------------
def calcular_encadeamento_creditos(
    df_saldos_anteriores: pd.DataFrame,
    creditos_mes_atual: list[dict],
    debitos_a_abater: Decimal,
    competencia_atual: str,
) -> tuple[pd.DataFrame, Decimal]:
    registros = []

    if df_saldos_anteriores is not None and not df_saldos_anteriores.empty:
        df_ant = df_saldos_anteriores.copy()
        df_ant["sld_num"] = df_ant["sld_cred_fim"].apply(to_decimal)
        df_ant = df_ant[df_ant["sld_num"] > Decimal("0.00")].sort_values("per_apu_cred")
        for _, row in df_ant.iterrows():
            sld = to_decimal(row["sld_cred_fim"])
            registros.append({
                "per_apu_cred": str(row["per_apu_cred"]),
                "orig_cred": str(row.get("orig_cred") or "01"),
                "cod_cred": str(row.get("cod_cred") or "101"),
                "vl_cred_apu": Decimal("0.00"),
                "vl_cred_ant": sld,
                "vl_cred_disp": sld,
            })

    for item in creditos_mes_atual:
        val_apu = to_decimal(item.get("valor", 0))
        if val_apu > Decimal("0.00"):
            registros.append({
                "per_apu_cred": competencia_atual,
                "orig_cred": str(item.get("orig_cred") or "01"),
                "cod_cred": str(item.get("cod_cred") or "101"),
                "vl_cred_apu": val_apu,
                "vl_cred_ant": Decimal("0.00"),
                "vl_cred_disp": val_apu,
            })

    debito_restante = to_decimal(debitos_a_abater)
    resultado = []

    for reg in registros:
        disponivel = to_decimal(reg["vl_cred_disp"])
        utilizado = min(disponivel, debito_restante)
        debito_restante -= utilizado
        saldo_final = disponivel - utilizado

        eh_mes_atual = (reg["per_apu_cred"] == competencia_atual)
        resultado.append({
            "per_apu_cred": reg["per_apu_cred"],
            "orig_cred": reg["orig_cred"],
            "cod_cred": reg["cod_cred"],
            "vl_cred_apu": reg["vl_cred_apu"],
            "vl_cred_ant": reg["vl_cred_ant"],
            "vl_cred_disp": disponivel,
            "vl_cred_desc_efet": utilizado,
            "vl_cred_desc_pa_ant": Decimal("0.00") if eh_mes_atual else utilizado,
            "vl_cred_desc_efd": utilizado if eh_mes_atual else Decimal("0.00"),
            "vl_cred_per_efet": Decimal("0.00"),
            "vl_cred_dcomp_efet": Decimal("0.00"),
            "sld_cred_fim": saldo_final,
        })

    colunas = [
        "per_apu_cred", "orig_cred", "cod_cred",
        "vl_cred_apu", "vl_cred_ant", "vl_cred_disp",
        "vl_cred_desc_efet", "vl_cred_desc_pa_ant", "vl_cred_desc_efd",
        "vl_cred_per_efet", "vl_cred_dcomp_efet", "sld_cred_fim",
    ]
    return pd.DataFrame(resultado, columns=colunas), debito_restante

def gerar_linhas_bloco_1_sped(df_encadeado: pd.DataFrame, tributo: str) -> str:
    if df_encadeado is None or df_encadeado.empty:
        return ""
    reg_codigo = "1100" if tributo.upper() == "PIS" else "1500"
    linhas = []

    for _, r in df_encadeado.iterrows():
        disp = to_decimal(r["vl_cred_disp"])
        sld_fim = to_decimal(r["sld_cred_fim"])
        if disp <= Decimal("0.00") and sld_fim <= Decimal("0.00"):
            continue

        campos = [
            "",
            reg_codigo,
            str(r["per_apu_cred"]),
            str(r["orig_cred"]),
            "",
            str(r["cod_cred"]),
            fmt_sped_valor(r["vl_cred_apu"]),
            "0,00",
            fmt_sped_valor(r["vl_cred_disp"]),
            fmt_sped_valor(r["vl_cred_desc_pa_ant"]),
            "0,00",
            "0,00",
            fmt_sped_valor(r["sld_cred_fim"]),
            fmt_sped_valor(r["vl_cred_desc_efd"]),
            fmt_sped_valor(r["vl_cred_per_efet"]),
            fmt_sped_valor(r["vl_cred_dcomp_efet"]),
            "0,00",
            "0,00",
            fmt_sped_valor(r["sld_cred_fim"]),
            "",
        ]
        linhas.append("|".join(campos))

    return "\n".join(linhas)

def injetar_creditos_no_sped(conteudo_sped: str, linhas_1100: str, linhas_1500: str) -> str:
    linhas = [l.strip() for l in conteudo_sped.splitlines() if l.strip()]
    novos_1100 = [l.strip() for l in (linhas_1100 or "").splitlines() if l.strip()]
    novos_1500 = [l.strip() for l in (linhas_1500 or "").splitlines() if l.strip()]

    linhas_filtradas = [
        l for l in linhas
        if not l.startswith("|1100|") and not l.startswith("|1500|")
    ]

    novas_linhas = []
    tem_bloco_1 = any(l.startswith("|1001|") for l in linhas_filtradas)

    for linha in linhas_filtradas:
        if linha.startswith("|1001|"):
            if novos_1100 or novos_1500:
                novas_linhas.append("|1001|0|")
            else:
                novas_linhas.append(linha)
            novas_linhas.extend(novos_1100)
            novas_linhas.extend(novos_1500)
        else:
            novas_linhas.append(linha)

    # Caso o arquivo base não tenha Bloco 1, injeta antes do encerramento do Bloco 0 (|0999|) ou início do 9
    if not tem_bloco_1 and (novos_1100 or novos_1500):
        inserido = False
        temp = []
        for l in novas_linhas:
            if not inserido and l.startswith("|9001|"):
                temp.append("|1001|0|")
                temp.extend(novos_1100)
                temp.extend(novos_1500)
                qtd_b1 = 1 + len(novos_1100) + len(novos_1500) + 1
                temp.append(f"|1990|{qtd_b1}|")
                inserido = True
            temp.append(l)
        novas_linhas = temp

    # Recalcula contador do Bloco 1 (|1990|)
    qtd_bloco_1 = sum(
        1 for l in novas_linhas
        if len(l.split("|")) > 2 and l.split("|")[1].startswith("1") and l.split("|")[1] != "1990"
    ) + 1
    novas_linhas = [
        f"|1990|{qtd_bloco_1}|" if l.startswith("|1990|") else l
        for l in novas_linhas
    ]

    # Atualiza registros |9900| para 1100 e 1500
    sem_9900_cred = [
        l for l in novas_linhas
        if not l.startswith("|9900|1100|") and not l.startswith("|9900|1500|")
    ]
    final_linhas = []
    for l in sem_9900_cred:
        if l.startswith("|9900|1990|"):
            if novos_1100:
                final_linhas.append(f"|9900|1100|{len(novos_1100)}|")
            if novos_1500:
                final_linhas.append(f"|9900|1500|{len(novos_1500)}|")
        final_linhas.append(l)

    qtd_9900 = sum(1 for l in final_linhas if l.startswith("|9900|"))
    final_linhas = [
        f"|9900|9900|{qtd_9900}|" if l.startswith("|9900|9900|") else l
        for l in final_linhas
    ]
    total_geral = len(final_linhas)
    final_linhas = [
        f"|9999|{total_geral}|" if l.startswith("|9999|") else l
        for l in final_linhas
    ]

    return "\n".join(final_linhas) + "\n"

def gerar_excel_memoria(df_pis: pd.DataFrame, df_cofins: pd.DataFrame, cnpj: str, competencia: str) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for nome_aba, df_src in [("Credito_PIS", df_pis), ("Credito_COFINS", df_cofins)]:
            if df_src is not None and not df_src.empty:
                df_exp = df_src.copy()
                for col in df_exp.columns:
                    if col.startswith(("vl_", "sld_")):
                        df_exp[col] = df_exp[col].apply(lambda x: float(to_decimal(x)))
                df_exp.insert(0, "COMPETENCIA_APUR", competencia)
                df_exp.insert(0, "CNPJ", cnpj)
                df_exp.to_excel(writer, sheet_name=nome_aba, index=False)
            else:
                pd.DataFrame([{"CNPJ": cnpj, "COMPETENCIA_APUR": competencia, "OBS": "Sem créditos no período"}]).to_excel(
                    writer, sheet_name=nome_aba, index=False
                )
    return output.getvalue()

# ---------------------------------------------------------------------------
# Inicialização
# ---------------------------------------------------------------------------
engine = get_engine()
garantir_tabela_creditos(engine)

st.title("GADFISCAL — Auditoria Fiscal, Transição IBS/CBS e Esteira de Créditos PIS/COFINS")
st.caption("Encadeamento automático de saldos credores mês a mês e geração dos registros 1100 / 1500 no arquivo SPED EFD-Contribuições.")

with st.sidebar:
    st.header("Parâmetros da Competência")
    usuario_id = st.number_input("ID do Usuário / Escritório", min_value=1, value=1, step=1)
    cnpj_input = st.text_input("CNPJ da Empresa", value="12345678000199")
    competencia = st.text_input("Competência Atual (MMAAAA)", value="022026", max_length=6)
    cod_cred_padrao = st.selectbox("Código de Crédito Padrão (COD_CRED)", options=["101", "102", "103", "108", "201"], index=0)
    st.divider()
    if engine is not None:
        st.success("PostgreSQL conectado")
    else:
        st.info("Modo memória ativo (defina DATABASE_URL para persistir no PostgreSQL)")

tab_creditos, tab_pilares = st.tabs([
    "🔄 Esteira de Créditos PIS/COFINS & SPED (1100/1500)",
    "🧭 5 Pilares & Transição IBS/CBS",
])

with tab_creditos:
    st.subheader("Encadeamento Contínuo de Créditos e Geração do Bloco 1 (SPED)")
    st.markdown(
        "Evita o recálculo e o lançamento manual todo mês: o sistema puxa o saldo credor anterior, "
        "soma os créditos do mês, abate os débitos e gera as linhas **1100** (PIS) e **1500** (COFINS) "
        "prontas para injetar no arquivo `.txt` do SPED."
    )

    col_up1, col_up2 = st.columns([2, 1])
    with col_up1:
        sped_upload = st.file_uploader("Upload do arquivo SPED EFD-Contribuições (.txt) — opcional", type=["txt"])
    with col_up2:
        st.markdown("**Dica:** Se enviar o `.txt`, o sistema lê débitos (`M200`/`M600`) e injeta os registros `1100`/`1500` recalculando `1990`, `9900` e `9999`.")

    info_sped = {"cnpj": "", "debito_pis": Decimal("0.00"), "debito_cofins": Decimal("0.00")}
    conteudo_sped_original = ""
    if sped_upload is not None:
        conteudo_sped_original = sped_upload.getvalue().decode("utf-8", errors="replace")
        info_sped = extrair_info_sped(conteudo_sped_original)
        if info_sped["cnpj"]:
            st.caption(f"CNPJ detectado no SPED: `{info_sped['cnpj']}`")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("### PIS/PASEP (Registro 1100)")
        cred_pis_mes = st.number_input("Crédito Apurado no Mês — PIS (R$)", min_value=0.0, value=1250.00, step=50.0, format="%.2f")
        deb_pis_mes = st.number_input(
            "Débito de PIS da Competência a Abater (R$)",
            min_value=0.0,
            value=float(info_sped["debito_pis"]),
            step=50.0,
            format="%.2f",
        )
    with c2:
        st.markdown("### COFINS (Registro 1500)")
        cred_cofins_mes = st.number_input("Crédito Apurado no Mês — COFINS (R$)", min_value=0.0, value=5760.00, step=50.0, format="%.2f")
        deb_cofins_mes = st.number_input(
            "Débito de COFINS da Competência a Abater (R$)",
            min_value=0.0,
            value=float(info_sped["debito_cofins"]),
            step=50.0,
            format="%.2f",
        )

    cnpj_efetivo = limpar_cnpj(cnpj_input) or info_sped["cnpj"] or "00000000000000"

    saldos_ant_pis = carregar_saldos_anteriores(engine, int(usuario_id), cnpj_efetivo, "PIS", competencia)
    saldos_ant_cofins = carregar_saldos_anteriores(engine, int(usuario_id), cnpj_efetivo, "COFINS", competencia)

    df_pis_enc, deb_pis_rest = calcular_encadeamento_creditos(
        saldos_ant_pis,
        [{"per_apu_cred": competencia, "orig_cred": "01", "cod_cred": cod_cred_padrao, "valor": to_decimal(cred_pis_mes)}],
        to_decimal(deb_pis_mes),
        competencia,
    )
    df_cofins_enc, deb_cofins_rest = calcular_encadeamento_creditos(
        saldos_ant_cofins,
        [{"per_apu_cred": competencia, "orig_cred": "01", "cod_cred": cod_cred_padrao, "valor": to_decimal(cred_cofins_mes)}],
        to_decimal(deb_cofins_mes),
        competencia,
    )

    sld_fim_pis = sum((to_decimal(x) for x in df_pis_enc["sld_cred_fim"]), Decimal("0.00")) if not df_pis_enc.empty else Decimal("0.00")
    sld_fim_cofins = sum((to_decimal(x) for x in df_cofins_enc["sld_cred_fim"]), Decimal("0.00")) if not df_cofins_enc.empty else Decimal("0.00")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Saldo Credor Final PIS", fmt_brl(sld_fim_pis))
    m2.metric("Débito PIS Residual", fmt_brl(deb_pis_rest))
    m3.metric("Saldo Credor Final COFINS", fmt_brl(sld_fim_cofins))
    m4.metric("Débito COFINS Residual", fmt_brl(deb_cofins_rest))

    st.markdown("### Memória de Cálculo Encadeada")
    col_t1, col_t2 = st.columns(2)
    with col_t1:
        st.caption("PIS")
        st.dataframe(df_pis_enc, use_container_width=True)
    with col_t2:
        st.caption("COFINS")
        st.dataframe(df_cofins_enc, use_container_width=True)

    linhas_1100 = gerar_linhas_bloco_1_sped(df_pis_enc, "PIS")
    linhas_1500 = gerar_linhas_bloco_1_sped(df_cofins_enc, "COFINS")

    st.markdown("### Registros Gerados para o Bloco 1 (1100 e 1500)")
    bloco_1_preview = "\n".join([x for x in [linhas_1100, linhas_1500] if x])
    st.code(bloco_1_preview or "|Sem movimentação de crédito com saldo|", language="text")

    col_act1, col_act2, col_act3 = st.columns(3)
    with col_act1:
        if st.button("💾 Salvar Competência e Encadear Próximo Mês", type="primary", use_container_width=True):
            salvar_competencia_creditos(engine, int(usuario_id), cnpj_efetivo, "PIS", competencia, df_pis_enc)
            salvar_competencia_creditos(engine, int(usuario_id), cnpj_efetivo, "COFINS", competencia, df_cofins_enc)
            st.success(f"Competência {competencia} salva para o CNPJ {cnpj_efetivo}! Próxima competência puxará os saldos finais automaticamente.")

    with col_act2:
        excel_bytes = gerar_excel_memoria(df_pis_enc, df_cofins_enc, cnpj_efetivo, competencia)
        st.download_button(
            label="📊 Baixar Memória de Cálculo (.xlsx)",
            data=excel_bytes,
            file_name=f"gadfiscal_creditos_{cnpj_efetivo}_{competencia}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    with col_act3:
        if conteudo_sped_original:
            sped_atualizado = injetar_creditos_no_sped(conteudo_sped_original, linhas_1100, linhas_1500)
            st.download_button(
                label="📄 Baixar SPED Corrigido (.txt)",
                data=sped_atualizado.encode("latin-1", errors="replace"),
                file_name=f"SPED_EFD_CONTRIB_{cnpj_efetivo}_{competencia}_COM_CREDITOS.txt",
                mime="text/plain",
                use_container_width=True,
            )
        else:
            st.download_button(
                label="📄 Baixar Linhas 1100 / 1500 (.txt)",
                data=(bloco_1_preview + "\n").encode("utf-8"),
                file_name=f"registros_1100_1500_{cnpj_efetivo}_{competencia}.txt",
                mime="text/plain",
                use_container_width=True,
            )

with tab_pilares:
    st.subheader("Diagnóstico por Causa-Raiz em 5 Pilares & Transição IBS/CBS")
    st.markdown(
        "Triagem rápida por **CST/CFOP**, **NCM**, **PIS**, **COFINS** e **IBS/CBS/Totais**, "
        "permitindo posicionar a operação contábil e empresarial antes do fechamento e da transição tributária."
    )
    pilares_df = pd.DataFrame([
        {"Pilar": "1. CST / CFOP", "Foco": "Consistência de operação e tributação", "Impacto Comercial": "Reduz glosa e erro de escrituração"},
        {"Pilar": "2. NCM", "Foco": "Classificação fiscal e cadastro de itens", "Impacto Comercial": "Evita enquadramento indevido e autuação"},
        {"Pilar": "3. PIS", "Foco": "Base, CST, débito e crédito encadeado", "Impacto Comercial": "Elimina recálculo manual mensal"},
        {"Pilar": "4. COFINS", "Foco": "Base, CST, débito e crédito encadeado", "Impacto Comercial": "Preserva saldo credor e previsibilidade"},
        {"Pilar": "5. IBS / CBS / Totais", "Foco": "Simulação e prontidão da reforma tributária", "Impacto Comercial": "Habilita consultoria de alto valor"},
    ])
    st.dataframe(pilares_df, use_container_width=True, hide_index=True)
