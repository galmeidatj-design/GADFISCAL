from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import hashlib
import hmac
import io
import json
import os
import platform
import re
import secrets
import socket
import time
import xml.etree.ElementTree as ET

import pandas as pd
import psycopg2
from psycopg2.extras import RealDictCursor
import streamlit as st

st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal NF-e",
    page_icon="🛡️",
    layout="wide",
)

# ---------------------------------------------------------------------------
# Helpers numéricos de precisão fiscal (Decimal / ROUND_HALF_UP)
# ---------------------------------------------------------------------------
CENT = Decimal("0.01")
PCT_QUANT = Decimal("0.0001")
_SENTINELA_NUM = Decimal("-999999999.9999")


def _d(val, padrao: str = "0") -> Decimal:
    padrao_dec = Decimal(str(padrao))
    if val is None:
        return padrao_dec
    if isinstance(val, Decimal):
        return padrao_dec if (val.is_nan() or val.is_infinite()) else val
    if isinstance(val, (int, float)):
        try:
            dec = Decimal(str(val))
            return padrao_dec if (dec.is_nan() or dec.is_infinite()) else dec
        except InvalidOperation:
            return padrao_dec

    txt = str(val).strip().replace(" ", "")
    if not txt:
        return padrao_dec

    txt = re.sub(r"[^0-9,.\-+]", "", txt)
    if not txt or txt in ("+", "-", ".", ","):
        return padrao_dec

    if "," in txt and "." in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")

    try:
        dec = Decimal(txt)
        return padrao_dec if (dec.is_nan() or dec.is_infinite()) else dec
    except InvalidOperation:
        return padrao_dec


def _r2(val) -> Decimal:
    return _d(val).quantize(CENT, rounding=ROUND_HALF_UP)


def _r4(val) -> Decimal:
    return _d(val).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)


def _float_seguro(val) -> float:
    return float(_d(val))


# ---------------------------------------------------------------------------
# Estilo visual (Banner de login maior, campos compactos, botão azul e KPIs)
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.0rem;
            padding-bottom: 2rem;
        }
        div[data-testid="stSelectbox"] label {
            display: none;
        }
        div[data-testid="stSelectbox"] [data-baseweb="select"] {
            background-color: #ffffff !important;
            border: 1px solid #cbd5e1 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
        }
        div[data-testid="stSelectbox"] [data-baseweb="select"] > div {
            background-color: transparent !important;
            color: #0f172a !important;
            opacity: 1 !important;
            visibility: visible !important;
        }
        div[data-testid="stSelectbox"] [data-baseweb="select"] span,
        div[data-testid="stSelectbox"] [data-baseweb="select"] div[class*="value"],
        div[data-testid="stSelectbox"] [data-baseweb="select"] div[class*="singleValue"],
        div[data-testid="stSelectbox"] [data-baseweb="select"] div[class*="placeholder"] {
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
            opacity: 1 !important;
            visibility: visible !important;
            background: transparent !important;
        }
        div[data-testid="stSelectbox"] svg {
            fill: #334155 !important;
            color: #334155 !important;
        }
        .login-banner {
            background: linear-gradient(115deg, #071e3d 0%, #10376b 55%, #19647e 100%);
            color: #ffffff;
            padding: 1.5rem 1.8rem;
            border-radius: 14px;
            box-shadow: 0 6px 18px rgba(7, 30, 61, 0.16);
            margin-bottom: 1.1rem;
        }
        .login-banner h2 {
            color: #ffffff !important;
            margin: 0.45rem 0 0.4rem 0 !important;
            font-size: 1.9rem !important;
            font-weight: 800 !important;
            line-height: 1.15 !important;
        }
        .login-banner p {
            color: #dbeafe;
            margin: 0;
            font-size: 0.92rem;
        }
        .login-campos-box div[data-testid="stForm"] {
            padding: 0.9rem 1.05rem !important;
            border-radius: 12px !important;
        }
        .login-campos-box div[data-testid="stForm"] input {
            padding-top: 0.35rem !important;
            padding-bottom: 0.35rem !important;
            font-size: 0.9rem !important;
        }
        .btn-logo-gadfiscal > button {
            background: linear-gradient(90deg, #0b5ed7 0%, #1d70b8 100%) !important;
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
            border: none !important;
            border-radius: 10px !important;
            font-weight: 800 !important;
            padding: 0.45rem 1.1rem !important;
            min-height: 40px !important;
            box-shadow: 0 3px 10px rgba(11, 94, 215, 0.25) !important;
            width: auto !important;
        }
        .dica-menu-topo {
            color: #374151;
            font-size: 0.85rem;
            padding-top: 0.55rem;
        }
        .hero-banner {
            background: linear-gradient(115deg, #071e3d 0%, #10376b 55%, #19647e 100%);
            color: #ffffff;
            padding: 1.5rem 1.8rem;
            border-radius: 14px;
            box-shadow: 0 6px 18px rgba(7, 30, 61, 0.16);
        }
        .hero-badges {
            display: flex;
            flex-wrap: wrap;
            gap: 0.5rem;
            margin-bottom: 0.75rem;
        }
        .badge-azul {
            background: rgba(255, 255, 255, 0.16);
            border: 1px solid rgba(255, 255, 255, 0.28);
            color: #e0f2fe;
            font-size: 0.72rem;
            font-weight: 700;
            letter-spacing: 0.04em;
            padding: 0.22rem 0.65rem;
            border-radius: 999px;
            text-transform: uppercase;
        }
        .badge-master {
            background: #78350f;
            border: 1px solid #f59e0b;
            color: #fef3c7;
            font-size: 0.72rem;
            font-weight: 800;
            letter-spacing: 0.04em;
            padding: 0.22rem 0.65rem;
            border-radius: 999px;
            text-transform: uppercase;
        }
        .hero-titulo {
            font-size: 2.1rem;
            font-weight: 800;
            line-height: 1.15;
            margin: 0 0 0.6rem 0;
            color: #ffffff;
        }
        .hero-meta {
            font-size: 0.86rem;
            color: #dbeafe;
            margin: 0;
        }
        .kpi-card {
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-top: 3px solid #38bdf8;
            border-radius: 12px;
            padding: 0.85rem 1rem;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
            min-height: 94px;
        }
        .kpi-card-docs {
            border-top-color: #0284c7;
        }
        .kpi-card-itens {
            border-top-color: #4f46e5;
        }
        .kpi-card-valor {
            border-top-color: #059669;
        }
        .kpi-card-ibs {
            border-top-color: #d97706;
        }
        .kpi-card-div-alerta {
            background: #fef2f2;
            border: 1px solid #fecaca;
            border-top: 3px solid #dc2626;
        }
        .kpi-label {
            font-size: 0.8rem;
            font-weight: 600;
            color: #4b5563;
            margin-bottom: 0.3rem;
        }
        .kpi-value {
            font-size: 1.35rem;
            font-weight: 800;
            color: #111827;
            line-height: 1.2;
            white-space: nowrap;
        }
        .kpi-val-docs {
            color: #0369a1;
        }
        .kpi-val-itens {
            color: #4338ca;
        }
        .kpi-val-valor {
            color: #047857;
        }
        .kpi-val-ibs {
            color: #b45309;
        }
        .kpi-val-div-alerta {
            color: #dc2626;
        }
        .motivo-box-ok {
            background: #f0fdf4;
            border: 1px solid #86efac;
            border-left: 4px solid #16a34a;
            border-radius: 10px;
            padding: 0.7rem 0.9rem;
            margin-bottom: 0.5rem;
        }
        .motivo-box-div {
            background: #fef2f2;
            border: 1px solid #fca5a5;
            border-left: 4px solid #dc2626;
            border-radius: 10px;
            padding: 0.7rem 0.9rem;
            margin-bottom: 0.5rem;
        }
        .motivo-titulo-ok {
            font-size: 0.75rem;
            font-weight: 800;
            color: #166534;
            text-transform: uppercase;
            margin-bottom: 0.2rem;
        }
        .motivo-titulo-div {
            font-size: 0.75rem;
            font-weight: 800;
            color: #991b1b;
            text-transform: uppercase;
            margin-bottom: 0.2rem;
        }
        .motivo-texto {
            font-size: 0.86rem;
            color: #1f2937;
        }
        .perm-card {
            background: #f8fafc;
            border: 1px solid #cbd5e1;
            border-radius: 10px;
            padding: 0.8rem 1rem;
            margin: 0.5rem 0 0.8rem 0;
        }
        .perm-libera {
            color: #166534;
            font-size: 0.86rem;
            margin-bottom: 0.3rem;
        }
        .perm-bloqueia {
            color: #991b1b;
            font-size: 0.86rem;
        }
        div[data-testid="stVerticalBlock"] > div:has(> div.stButton) > div.stButton > button {
            width: 100%;
            border-radius: 10px;
            font-weight: 600;
            padding: 0.55rem 0.9rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Conexão automática com o Supabase / PostgreSQL
# ---------------------------------------------------------------------------
def _ler_env_local(chave: str) -> str:
    if os.path.exists(".env"):
        try:
            with open(".env", "r", encoding="utf-8") as f:
                for linha in f:
                    linha = linha.strip()
                    if not linha or linha.startswith("#") or "=" not in linha:
                        continue
                    k, v = linha.split("=", 1)
                    if k.strip() == chave:
                        return v.strip().strip('"').strip("'")
        except Exception:
            pass
    return ""


def get_database_url() -> str:
    for chave in ("SUPABASE_DB_URL", "DATABASE_URL", "POSTGRES_URL", "DB_URL"):
        val = os.getenv(chave, "").strip()
        if val:
            return val
        try:
            if chave in st.secrets:
                s_val = str(st.secrets[chave]).strip()
                if s_val:
                    return s_val
        except Exception:
            pass
        env_val = _ler_env_local(chave)
        if env_val:
            return env_val

    try:
        if "supabase" in st.secrets and "db_url" in st.secrets["supabase"]:
            return str(st.secrets["supabase"]["db_url"]).strip()
    except Exception:
        pass

    return ""


def get_conn():
    db_url = get_database_url()
    if not db_url:
        raise RuntimeError(
            "URI do banco não encontrada. Configure SUPABASE_DB_URL ou DATABASE_URL."
        )
    return psycopg2.connect(db_url, cursor_factory=RealDictCursor)


# ---------------------------------------------------------------------------
# Senhas com Salt + PBKDF2-HMAC-SHA256, Permissões e Controle de Sessão
# ---------------------------------------------------------------------------
PBKDF2_ITERACOES = 200_000
MAX_TENTATIVAS_LOGIN = 5
TEMPO_BLOQUEIO_SEGUNDOS = 120
INATIVIDADE_MAX_SEGUNDOS_PADRAO = 900  # 15 minutos

REGIMES_TRIBUTARIOS = {
    "Lucro Real (Não Cumulativo)": {"pis": Decimal("1.65"), "cofins": Decimal("7.60")},
    "Lucro Presumido (Cumulativo)": {"pis": Decimal("0.65"), "cofins": Decimal("3.00")},
    "Simples Nacional": {"pis": Decimal("0.00"), "cofins": Decimal("0.00")},
}


def _serializar_json_forense(obj) -> str | None:
    if obj is None:
        return None
    return json.dumps(obj, ensure_ascii=False, default=str, sort_keys=True)


def gerar_hash_senha_pbkdf2(senha: str) -> str:
    salt_hex = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac(
        "sha256",
        senha.encode("utf-8"),
        bytes.fromhex(salt_hex),
        PBKDF2_ITERACOES,
    )
    return f"pbkdf2_sha256${PBKDF2_ITERACOES}${salt_hex}${dk.hex()}"


def verificar_senha_e_migrar(senha: str, hash_armazenado: str) -> tuple[bool, str | None]:
    armazenado = (hash_armazenado or "").strip()
    if not armazenado:
        return False, None

    if armazenado.startswith("pbkdf2_sha256$"):
        partes = armazenado.split("$")
        if len(partes) != 4:
            return False, None
        _, iter_str, salt_hex, esperado_hex = partes
        try:
            iteracoes = int(iter_str)
            salt_bytes = bytes.fromhex(salt_hex)
        except ValueError:
            return False, None
        calculado = hashlib.pbkdf2_hmac(
            "sha256",
            senha.encode("utf-8"),
            salt_bytes,
            iteracoes,
        ).hex()
        valido = hmac.compare_digest(calculado, esperado_hex)
        if valido and iteracoes < PBKDF2_ITERACOES:
            return True, gerar_hash_senha_pbkdf2(senha)
        return valido, None

    sha_legado = hashlib.sha256(senha.encode("utf-8")).hexdigest()
    if hmac.compare_digest(sha_legado, armazenado):
        return True, gerar_hash_senha_pbkdf2(senha)
    return False, None


def tem_permissao(perfil: str, acao: str) -> bool:
    p = (perfil or "").upper().strip()
    permissoes_por_perfil = {
        "MASTER": {
            "auditoria_sistema",
            "gerenciar_usuarios",
            "excluir_notas",
            "limpar_base",
            "ajustar_aliquotas",
            "importar_xml",
            "exportar",
        },
        "AUDITOR": {
            "ajustar_aliquotas",
            "importar_xml",
            "exportar",
        },
        "OPERADOR": {
            "importar_xml",
            "exportar",
        },
    }
    return acao in permissoes_por_perfil.get(p, set())


def obter_resumo_perfil(perfil: str) -> dict[str, str]:
    p = (perfil or "").upper().strip()
    if p == "MASTER":
        return {
            "titulo": "MASTER (Administração Total)",
            "libera": (
                "Auditoria completa imutável (usuário, máquina, IP, antes/depois JSON), importar/reimportar XMLs, "
                "alterar alíquotas de referência, excluir notas, limpar base, cadastrar/alterar usuários e exportar .xlsx."
            ),
            "bloqueia": "Nenhum bloqueio de funcionalidade no sistema.",
        }
    if p == "AUDITOR":
        return {
            "titulo": "AUDITOR (Análise Fiscal e Parâmetros)",
            "libera": (
                "Importar/reimportar XMLs, alterar alíquotas de referência na importação, "
                "consultar divergências/itens/UF e exportar planilhas (.xlsx)."
            ),
            "bloqueia": (
                "Auditoria do sistema, excluir notas fiscais, limpar toda a base importada e cadastrar/alterar usuários."
            ),
        }
    return {
        "titulo": "OPERADOR (Operação e Consulta)",
        "libera": (
            "Importar/reimportar XMLs com as alíquotas padrão do sistema, "
            "consultar relatórios/divergências e exportar planilhas (.xlsx)."
        ),
        "bloqueia": (
            "Auditoria do sistema, editar alíquotas de referência na importação, excluir notas fiscais, "
            "limpar toda a base importada e cadastrar/alterar usuários."
        ),
    }


def render_guia_permissoes(perfil_selecionado: str | None = None):
    if perfil_selecionado:
        info = obter_resumo_perfil(perfil_selecionado)
        st.markdown(
            f"""
            <div class="perm-card">
                <div style="font-weight:800;color:#0f172a;margin-bottom:0.35rem;">O que o perfil <strong>{info['titulo']}</strong> faz:</div>
                <div class="perm-libera">✅ <strong>LIBERA:</strong> {info['libera']}</div>
                <div class="perm-bloqueia">⛔ <strong>BLOQUEIA:</strong> {info['bloqueia']}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    df_perm = pd.DataFrame(
        [
            {
                "Perfil": "OPERADOR",
                "O que LIBERA": "Importar XMLs (alíquotas padrão), consultar auditoria fiscal/itens/UF e exportar .xlsx",
                "O que BLOQUEIA": "Auditoria do sistema, alterar alíquotas, excluir notas, limpar base e gerenciar usuários",
            },
            {
                "Perfil": "AUDITOR",
                "O que LIBERA": "Importar XMLs, ajustar alíquotas de referência, consultar auditoria fiscal e exportar .xlsx",
                "O que BLOQUEIA": "Auditoria do sistema, excluir notas, limpar base e gerenciar usuários",
            },
            {
                "Perfil": "MASTER",
                "O que LIBERA": "Acesso completo: auditoria do sistema, importar, ajustar alíquotas, excluir notas, limpar base, gerenciar usuários e exportar .xlsx",
                "O que BLOQUEIA": "Nada (acesso administrativo total)",
            },
        ]
    )
    st.dataframe(df_perm, width="stretch", hide_index=True)


def inicializar_tabelas():
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_usuarios (
                    id SERIAL PRIMARY KEY,
                    usuario TEXT UNIQUE NOT NULL,
                    senha_hash TEXT NOT NULL,
                    perfil TEXT NOT NULL DEFAULT 'OPERADOR',
                    criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_documentos (
                    id SERIAL PRIMARY KEY,
                    chave_nfe TEXT UNIQUE,
                    numero_nf TEXT,
                    uf TEXT,
                    uf_emit TEXT DEFAULT '',
                    uf_dest TEXT DEFAULT '',
                    emitente TEXT,
                    data_emissao TEXT,
                    valor_nf NUMERIC(14, 2) DEFAULT 0,
                    ibs_uf_total NUMERIC(14, 2) DEFAULT 0,
                    ibs_mun_total NUMERIC(14, 2) DEFAULT 0,
                    ibs_total NUMERIC(14, 2) DEFAULT 0,
                    cbs_total NUMERIC(14, 2) DEFAULT 0,
                    possui_ibscbs BOOLEAN DEFAULT FALSE,
                    divergencia_real BOOLEAN DEFAULT FALSE,
                    motivo_divergencia TEXT DEFAULT '',
                    xml_sha256 TEXT DEFAULT '',
                    versao_importacao INTEGER DEFAULT 1,
                    importado_por TEXT DEFAULT '',
                    maquina_origem TEXT DEFAULT '',
                    ip_origem TEXT DEFAULT '',
                    importado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_itens (
                    id SERIAL PRIMARY KEY,
                    chave_nfe TEXT,
                    numero_nf TEXT,
                    uf TEXT,
                    uf_emit TEXT DEFAULT '',
                    uf_dest TEXT DEFAULT '',
                    n_item TEXT,
                    ncm TEXT,
                    cest TEXT DEFAULT '',
                    cfop TEXT,
                    descricao TEXT,
                    valor_item NUMERIC(14, 2) DEFAULT 0,
                    cst_icms TEXT DEFAULT '',
                    aliq_icms NUMERIC(10, 4) DEFAULT 0,
                    valor_icms NUMERIC(14, 2) DEFAULT 0,
                    valor_fcp NUMERIC(14, 2) DEFAULT 0,
                    valor_difal NUMERIC(14, 2) DEFAULT 0,
                    cst_pis TEXT DEFAULT '',
                    aliq_pis NUMERIC(10, 4) DEFAULT 0,
                    valor_pis NUMERIC(14, 2) DEFAULT 0,
                    cst_cofins TEXT DEFAULT '',
                    aliq_cofins NUMERIC(10, 4) DEFAULT 0,
                    valor_cofins NUMERIC(14, 2) DEFAULT 0,
                    tem_ibscbs BOOLEAN DEFAULT FALSE,
                    ibs_uf_calculado NUMERIC(14, 2) DEFAULT 0,
                    ibs_mun_calculado NUMERIC(14, 2) DEFAULT 0,
                    ibs_calculado NUMERIC(14, 2) DEFAULT 0,
                    cbs_calculado NUMERIC(14, 2) DEFAULT 0,
                    divergente BOOLEAN DEFAULT FALSE,
                    motivo TEXT DEFAULT ''
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_auditoria_sistema (
                    id SERIAL PRIMARY KEY,
