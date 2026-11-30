from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import hashlib
import hmac
import html
import io
import json
import os
import platform
import re
import secrets
import socket
import time
import xml.etree.ElementTree as ET
import zipfile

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

    txt = re.sub(r"[^0-9,.+\-]", "", txt)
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
            margin-bottom: 0.25rem;
        }
        .motivo-titulo-div {
            font-size: 0.75rem;
            font-weight: 800;
            color: #991b1b;
            text-transform: uppercase;
            margin-bottom: 0.25rem;
        }
        .motivo-texto {
            font-size: 0.86rem;
            line-height: 1.45;
            color: #1f2937;
            max-height: calc(10 * 1.45em);
            overflow-y: auto;
            overflow-x: hidden;
            padding-right: 6px;
            white-space: pre-wrap;
            word-break: break-word;
        }
        .motivo-texto::-webkit-scrollbar {
            width: 6px;
        }
        .motivo-texto::-webkit-scrollbar-thumb {
            background-color: rgba(185, 28, 28, 0.35);
            border-radius: 999px;
        }
        .motivo-texto::-webkit-scrollbar-track {
            background-color: rgba(0, 0, 0, 0.04);
            border-radius: 999px;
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
                    n_item TEXT,
                    ncm TEXT,
                    cfop TEXT,
                    descricao TEXT,
                    valor_item NUMERIC(14, 2) DEFAULT 0,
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
                    registrado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT DEFAULT '',
                    perfil TEXT DEFAULT '',
                    acao TEXT NOT NULL,
                    chave_nfe TEXT DEFAULT '',
                    numero_nf TEXT DEFAULT '',
                    ip_cliente TEXT DEFAULT '',
                    nome_maquina TEXT DEFAULT '',
                    sistema_operacional TEXT DEFAULT '',
                    navegador TEXT DEFAULT '',
                    detalhes TEXT DEFAULT '',
                    antes_json JSONB,
                    depois_json JSONB
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_regras_ibscbs (
                    id SERIAL PRIMARY KEY,
                    codigo_regra TEXT UNIQUE NOT NULL,
                    descricao TEXT NOT NULL,
                    cst_ibscbs TEXT DEFAULT '',
                    cclass_trib TEXT DEFAULT '',
                    ncm_prefixo TEXT DEFAULT '',
                    cfop_prefixo TEXT DEFAULT '',
                    regime_alvo TEXT DEFAULT 'TODOS',
                    tratamento TEXT NOT NULL DEFAULT 'TRIBUTADO',
                    exige_destaque BOOLEAN DEFAULT TRUE,
                    aliq_ibs_uf_ref NUMERIC(10, 4) DEFAULT -1,
                    aliq_ibs_mun_ref NUMERIC(10, 4) DEFAULT -1,
                    aliq_ibs_total_ref NUMERIC(10, 4) DEFAULT -1,
                    aliq_cbs_ref NUMERIC(10, 4) DEFAULT -1,
                    tolerancia_aliq NUMERIC(10, 4) DEFAULT 0.05,
                    observacao_fiscal TEXT DEFAULT '',
                    ativo BOOLEAN DEFAULT TRUE,
                    atualizado_por TEXT DEFAULT '',
                    atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                """
            )

            cur.execute(
                """
                ALTER TABLE gadfiscal_documentos
                    ADD COLUMN IF NOT EXISTS usuario_dono TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS cnpj_emitente TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS ibs_uf_total NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS ibs_mun_total NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS ibs_total NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS cbs_total NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS xml_sha256 TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS versao_importacao INTEGER DEFAULT 1,
                    ADD COLUMN IF NOT EXISTS importado_por TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS maquina_origem TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS ip_origem TEXT DEFAULT '';
                """
            )
            cur.execute(
                """
                UPDATE gadfiscal_documentos
                SET usuario_dono = COALESCE(NULLIF(usuario_dono, ''), NULLIF(importado_por, ''), 'master')
                WHERE COALESCE(usuario_dono, '') = '';
                """
            )
            cur.execute(
                """
                ALTER TABLE gadfiscal_documentos
                    DROP CONSTRAINT IF EXISTS gadfiscal_documentos_chave_nfe_key;
                """
            )
            cur.execute(
                """
                CREATE UNIQUE INDEX IF NOT EXISTS uq_gadfiscal_doc_usuario_chave
                    ON gadfiscal_documentos (usuario_dono, chave_nfe);
                """
            )
            cur.execute(
                """
                ALTER TABLE gadfiscal_itens
                    ADD COLUMN IF NOT EXISTS usuario_dono TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS cnpj_emitente TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS cst_pis TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS aliq_pis NUMERIC(10, 4) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS valor_pis NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS cst_cofins TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS aliq_cofins NUMERIC(10, 4) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS valor_cofins NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS ibs_uf_calculado NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS ibs_mun_calculado NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS cst_ibscbs TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS cclass_trib TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS vbc_ibscbs NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS regra_ibscbs_aplicada TEXT DEFAULT '';
                """
            )
            cur.execute(
                """
                UPDATE gadfiscal_itens i
                SET usuario_dono = COALESCE(NULLIF(i.usuario_dono, ''), d.usuario_dono, 'master'),
                    cnpj_emitente = COALESCE(NULLIF(i.cnpj_emitente, ''), d.cnpj_emitente, '')
                FROM gadfiscal_documentos d
                WHERE i.chave_nfe = d.chave_nfe
                  AND (COALESCE(i.usuario_dono, '') = '' OR COALESCE(i.cnpj_emitente, '') = '');
                """
            )
            cur.execute(
                """
                UPDATE gadfiscal_itens
                SET usuario_dono = 'master'
                WHERE COALESCE(usuario_dono, '') = '';
                """
            )
            cur.execute(
                """
                ALTER TABLE gadfiscal_auditoria_sistema
                    ADD COLUMN IF NOT EXISTS antes_json JSONB,
                    ADD COLUMN IF NOT EXISTS depois_json JSONB;
                """
            )

            cur.execute(
                """
                CREATE OR REPLACE FUNCTION fn_gadfiscal_auditoria_imutavel()
                RETURNS trigger
                LANGUAGE plpgsql
                AS $$
                BEGIN
                    RAISE EXCEPTION 'Imutabilidade de auditoria: registros em gadfiscal_auditoria_sistema não podem ser alterados ou excluídos (operação: %).', TG_OP;
                END;
                $$;
                """
            )
            cur.execute(
                """
                DROP TRIGGER IF EXISTS trg_gadfiscal_auditoria_imutavel ON gadfiscal_auditoria_sistema;
                CREATE TRIGGER trg_gadfiscal_auditoria_imutavel
                BEFORE UPDATE OR DELETE ON gadfiscal_auditoria_sistema
                FOR EACH ROW
                EXECUTE FUNCTION fn_gadfiscal_auditoria_imutavel();
                """
            )

            senha_master_pbkdf2 = gerar_hash_senha_pbkdf2("master123")
            cur.execute(
                """
                INSERT INTO gadfiscal_usuarios (usuario, senha_hash, perfil)
                VALUES (%s, %s, %s)
                ON CONFLICT (usuario) DO NOTHING;
                """,
                ("master", senha_master_pbkdf2, "MASTER"),
            )
        conn.commit()
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Captura de contexto (IP, Máquina, SO, Navegador) e Log de Auditoria
# ---------------------------------------------------------------------------
def obter_contexto_origem() -> dict[str, str]:
    headers = {}
    try:
        if hasattr(st, "context") and hasattr(st.context, "headers") and st.context.headers:
            headers = {str(k).lower(): str(v) for k, v in dict(st.context.headers).items()}
    except Exception:
        headers = {}

    ip_cliente = ""
    for h_ip in ("x-forwarded-for", "x-real-ip", "cf-connecting-ip", "x-client-ip"):
        val = headers.get(h_ip, "").strip()
        if val:
            ip_cliente = val.split(",")[0].strip()
            break

    try:
        host_local = socket.gethostname() or "desconhecido"
    except Exception:
        host_local = "desconhecido"

    nome_maquina = (
        headers.get("x-machine-name")
        or os.getenv("COMPUTERNAME")
        or os.getenv("HOSTNAME")
        or host_local
    ).strip()

    so_info = platform.platform() or os.name
    navegador = headers.get("user-agent", "Streamlit / Sessão").strip()[:220]

    if not ip_cliente:
        try:
            ip_cliente = socket.gethostbyname(host_local)
        except Exception:
            ip_cliente = "N/D"

    return {
        "ip_cliente": ip_cliente,
        "nome_maquina": nome_maquina,
        "sistema_operacional": so_info,
        "navegador": navegador,
    }


def registrar_auditoria_sistema(
    acao: str,
    detalhes: str = "",
    chave_nfe: str = "",
    numero_nf: str = "",
    antes_dado=None,
    depois_dado=None,
    usuario_override: str | None = None,
    perfil_override: str | None = None,
    cur_existente=None,
):
    ctx = obter_contexto_origem()
    usuario = (
        usuario_override
        if usuario_override is not None
        else st.session_state.get("usuario_logado", "")
    )
    perfil = (
        perfil_override
        if perfil_override is not None
        else st.session_state.get("perfil_logado", "")
    )

    antes_str = _serializar_json_forense(antes_dado)
    depois_str = _serializar_json_forense(depois_dado)

    sql = """
        INSERT INTO gadfiscal_auditoria_sistema (
            usuario, perfil, acao, chave_nfe, numero_nf,
            ip_cliente, nome_maquina, sistema_operacional, navegador,
            detalhes, antes_json, depois_json
        ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s::jsonb,%s::jsonb)
    """
    params = (
        str(usuario or ""),
        str(perfil or ""),
        str(acao or ""),
        str(chave_nfe or ""),
        str(numero_nf or ""),
        ctx["ip_cliente"],
        ctx["nome_maquina"],
        ctx["sistema_operacional"],
        ctx["navegador"],
        str(detalhes or ""),
        antes_str,
        depois_str,
    )

    if cur_existente is not None:
        cur_existente.execute(sql, params)
        return

    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(sql, params)
        conn.commit()
    finally:
        conn.close()


def _montar_snapshot_nfe(doc_row: dict | None, itens_rows: list[dict]) -> dict | None:
    if not doc_row:
        return None
    itens_limpos = []
    for it in sorted(
        itens_rows,
        key=lambda r: (str(r.get("n_item", "")).zfill(6), int(r.get("id") or 0)),
    ):
        itens_limpos.append(
            {
                "n_item": str(it.get("n_item") or ""),
                "ncm": str(it.get("ncm") or ""),
                "cfop": str(it.get("cfop") or ""),
                "descricao": str(it.get("descricao") or ""),
                "valor_item": _float_seguro(_r2(it.get("valor_item"))),
                "cst_pis": str(it.get("cst_pis") or ""),
                "aliq_pis": _float_seguro(_r4(it.get("aliq_pis"))),
                "valor_pis": _float_seguro(_r2(it.get("valor_pis"))),
                "cst_cofins": str(it.get("cst_cofins") or ""),
                "aliq_cofins": _float_seguro(_r4(it.get("aliq_cofins"))),
                "valor_cofins": _float_seguro(_r2(it.get("valor_cofins"))),
                "ibs_uf_calculado": _float_seguro(_r2(it.get("ibs_uf_calculado"))),
                "ibs_mun_calculado": _float_seguro(_r2(it.get("ibs_mun_calculado"))),
                "ibs_calculado": _float_seguro(_r2(it.get("ibs_calculado"))),
                "cbs_calculado": _float_seguro(_r2(it.get("cbs_calculado"))),
                "divergente": bool(it.get("divergente")),
                "motivo": str(it.get("motivo") or ""),
            }
        )
    return {
        "chave_nfe": str(doc_row.get("chave_nfe") or ""),
        "numero_nf": str(doc_row.get("numero_nf") or ""),
        "uf": str(doc_row.get("uf") or ""),
        "emitente": str(doc_row.get("emitente") or ""),
        "data_emissao": str(doc_row.get("data_emissao") or ""),
        "valor_nf": _float_seguro(_r2(doc_row.get("valor_nf"))),
        "ibs_uf_total": _float_seguro(_r2(doc_row.get("ibs_uf_total"))),
        "ibs_mun_total": _float_seguro(_r2(doc_row.get("ibs_mun_total"))),
        "ibs_total": _float_seguro(_r2(doc_row.get("ibs_total"))),
        "cbs_total": _float_seguro(_r2(doc_row.get("cbs_total"))),
        "possui_ibscbs": bool(doc_row.get("possui_ibscbs")),
        "divergencia_real": bool(doc_row.get("divergencia_real")),
        "motivo_divergencia": str(doc_row.get("motivo_divergencia") or ""),
        "xml_sha256": str(doc_row.get("xml_sha256") or ""),
        "versao_importacao": int(doc_row.get("versao_importacao") or 1),
        "importado_por": str(doc_row.get("importado_por") or ""),
        "maquina_origem": str(doc_row.get("maquina_origem") or ""),
        "ip_origem": str(doc_row.get("ip_origem") or ""),
        "itens": itens_limpos,
    }


def _comparar_snapshots_nfe(snap_antes: dict, snap_depois: dict) -> dict:
    map_ant_nitem = {}
    for x in snap_antes.get("itens") or []:
        k = str(x.get("n_item") or "")
        map_ant_nitem.setdefault(k, []).append(x)

    map_dep_nitem = {}
    for x in snap_depois.get("itens") or []:
        k = str(x.get("n_item") or "")
        map_dep_nitem.setdefault(k, []).append(x)

    campos_item = [
        "ncm", "cfop", "descricao", "valor_item",
        "cst_pis", "aliq_pis", "valor_pis",
        "cst_cofins", "aliq_cofins", "valor_cofins",
        "ibs_uf_calculado", "ibs_mun_calculado", "ibs_calculado", "cbs_calculado",
        "divergente", "motivo",
    ]

    itens_alterados = []
    itens_adicionados = []
    itens_removidos = []

    todos_n_item = sorted(
        set(map_ant_nitem.keys()) | set(map_dep_nitem.keys()),
        key=lambda s: s.zfill(6),
    )
    for n_it in todos_n_item:
        lista_a = map_ant_nitem.get(n_it, [])
        lista_d = map_dep_nitem.get(n_it, [])
        qtd_comum = min(len(lista_a), len(lista_d))
        for i in range(qtd_comum):
            ia, id_ = lista_a[i], lista_d[i]
            diffs = {}
            for c in campos_item:
                if ia.get(c) != id_.get(c):
                    diffs[c] = {"antes": ia.get(c), "depois": id_.get(c)}
            if diffs:
                itens_alterados.append(
                    {
                        "n_item": n_it,
                        "descricao": id_.get("descricao") or ia.get("descricao"),
                        "campos": diffs,
                    }
                )
        for ia in lista_a[qtd_comum:]:
            itens_removidos.append(ia)
        for id_ in lista_d[qtd_comum:]:
            itens_adicionados.append(id_)

    campos_doc = [
        "valor_nf", "ibs_uf_total", "ibs_mun_total", "ibs_total", "cbs_total",
        "possui_ibscbs", "divergencia_real", "motivo_divergencia", "xml_sha256",
    ]
    doc_alteracoes = {}
    for c in campos_doc:
        if snap_antes.get(c) != snap_depois.get(c):
            doc_alteracoes[c] = {"antes": snap_antes.get(c), "depois": snap_depois.get(c)}

    return {
        "versao_anterior": snap_antes.get("versao_importacao"),
        "versao_nova": snap_depois.get("versao_importacao"),
        "documento_alteracoes": doc_alteracoes,
        "qtd_itens_alterados": len(itens_alterados),
        "qtd_itens_adicionados": len(itens_adicionados),
        "qtd_itens_removidos": len(itens_removidos),
        "itens_alterados": itens_alterados,
        "itens_adicionados": itens_adicionados,
        "itens_removidos": itens_removidos,
    }


def _registrar_atividade_sessao():
    if st.session_state.get("autenticado"):
        st.session_state.ultima_atividade_ts = time.monotonic()


def _encerrar_sessao_por_inatividade(segundos_inativos: int, limite_segundos: int):
    usuario = st.session_state.get("usuario_logado", "")
    perfil = st.session_state.get("perfil_logado", "")
    try:
        registrar_auditoria_sistema(
            acao="EXPIRACAO_INATIVIDADE",
            detalhes=(
                f"Sessão encerrada automaticamente após {segundos_inativos}s de inatividade "
                f"(limite configurado: {limite_segundos}s)"
            ),
            usuario_override=usuario,
            perfil_override=perfil,
        )
    except Exception:
        pass
    st.session_state.autenticado = False
    st.session_state.usuario_logado = ""
    st.session_state.perfil_logado = ""
    st.session_state.menu_aberto = False
    if "select_menu_gadfiscal" not in st.session_state:
        st.session_state["select_menu_gadfiscal"] = "Auditoria Fiscal"
    st.session_state.motivo_saida_login = (
        f"Sua sessão foi encerrada por inatividade ({segundos_inativos}s sem interação; "
        f"limite: {limite_segundos}s) para proteger máquinas compartilhadas."
    )


def _saida_limpa_manual():
    usuario = st.session_state.get("usuario_logado", "")
    perfil = st.session_state.get("perfil_logado", "")
    try:
        registrar_auditoria_sistema(
            acao="SAIR_SISTEMA",
            detalhes="Saída limpa executada pelo usuário",
            usuario_override=usuario,
            perfil_override=perfil,
        )
    except Exception:
        pass
    st.session_state.autenticado = False
    st.session_state.usuario_logado = ""
    st.session_state.perfil_logado = ""
    st.session_state.menu_aberto = False
    if "select_menu_gadfiscal" not in st.session_state:
        st.session_state["select_menu_gadfiscal"] = "Auditoria Fiscal"
    st.session_state.motivo_saida_login = "Sessão encerrada com segurança."


# ---------------------------------------------------------------------------
# Autenticação, usuários, exclusão, recálculo por NF-e e carregamento
# ---------------------------------------------------------------------------
def salvar_usuario_supabase(usuario: str, senha: str, perfil: str):
    if not tem_permissao(st.session_state.get("perfil_logado", ""), "gerenciar_usuarios"):
        raise PermissionError("Apenas perfil MASTER pode cadastrar ou alterar usuários.")
    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            hash_pbkdf2 = gerar_hash_senha_pbkdf2(senha)
            cur.execute(
                """
                INSERT INTO gadfiscal_usuarios (usuario, senha_hash, perfil)
                VALUES (%s, %s, %s)
                ON CONFLICT (usuario) DO UPDATE SET
                    senha_hash = EXCLUDED.senha_hash,
                    perfil = EXCLUDED.perfil
                """,
                (usuario.strip(), hash_pbkdf2, perfil),
            )
            registrar_auditoria_sistema(
                acao="CADASTRAR_USUARIO",
                detalhes=f"Usuário '{usuario.strip()}' salvo com perfil '{perfil}' (PBKDF2-SHA256)",
                depois_dado={"usuario": usuario.strip(), "perfil": perfil},
                cur_existente=cur,
            )
        conn.commit()
    finally:
        conn.close()


def recalcular_totais_por_nfe(cur, chaves_nfe: list[str] | None = None, usuario_dono: str | None = None):
    if chaves_nfe and usuario_dono:
        cur.execute(
            """
            UPDATE gadfiscal_documentos d
            SET
                ibs_uf_total = COALESCE(sub.soma_ibs_uf, 0),
                ibs_mun_total = COALESCE(sub.soma_ibs_mun, 0),
                ibs_total = COALESCE(sub.soma_ibs, 0),
                cbs_total = COALESCE(sub.soma_cbs, 0),
                possui_ibscbs = (
                    COALESCE(sub.tem_ibs, FALSE)
                    OR COALESCE(sub.soma_ibs, 0) > 0
                    OR COALESCE(sub.soma_cbs, 0) > 0
                )
            FROM (
                SELECT
                    usuario_dono,
                    chave_nfe,
                    ROUND(COALESCE(SUM(ibs_uf_calculado), 0)::numeric, 2) AS soma_ibs_uf,
                    ROUND(COALESCE(SUM(ibs_mun_calculado), 0)::numeric, 2) AS soma_ibs_mun,
                    ROUND(COALESCE(SUM(ibs_calculado), 0)::numeric, 2) AS soma_ibs,
                    ROUND(COALESCE(SUM(cbs_calculado), 0)::numeric, 2) AS soma_cbs,
                    BOOL_OR(COALESCE(tem_ibscbs, FALSE)) AS tem_ibs
                FROM gadfiscal_itens
                WHERE usuario_dono = %s AND chave_nfe = ANY(%s)
                GROUP BY usuario_dono, chave_nfe
            ) sub
            WHERE d.usuario_dono = sub.usuario_dono AND d.chave_nfe = sub.chave_nfe;
            """,
            (usuario_dono, chaves_nfe),
        )
    elif chaves_nfe:
        cur.execute(
            """
            UPDATE gadfiscal_documentos d
            SET
                ibs_uf_total = COALESCE(sub.soma_ibs_uf, 0),
                ibs_mun_total = COALESCE(sub.soma_ibs_mun, 0),
                ibs_total = COALESCE(sub.soma_ibs, 0),
                cbs_total = COALESCE(sub.soma_cbs, 0),
                possui_ibscbs = (
                    COALESCE(sub.tem_ibs, FALSE)
                    OR COALESCE(sub.soma_ibs, 0) > 0
                    OR COALESCE(sub.soma_cbs, 0) > 0
                )
            FROM (
                SELECT
                    usuario_dono,
                    chave_nfe,
                    ROUND(COALESCE(SUM(ibs_uf_calculado), 0)::numeric, 2) AS soma_ibs_uf,
                    ROUND(COALESCE(SUM(ibs_mun_calculado), 0)::numeric, 2) AS soma_ibs_mun,
                    ROUND(COALESCE(SUM(ibs_calculado), 0)::numeric, 2) AS soma_ibs,
                    ROUND(COALESCE(SUM(cbs_calculado), 0)::numeric, 2) AS soma_cbs,
                    BOOL_OR(COALESCE(tem_ibscbs, FALSE)) AS tem_ibs
                FROM gadfiscal_itens
                WHERE chave_nfe = ANY(%s)
                GROUP BY usuario_dono, chave_nfe
            ) sub
            WHERE d.usuario_dono = sub.usuario_dono AND d.chave_nfe = sub.chave_nfe;
            """,
            (chaves_nfe,),
        )
    else:
        cur.execute(
            """
            UPDATE gadfiscal_documentos d
            SET
                ibs_uf_total = COALESCE(sub.soma_ibs_uf, 0),
                ibs_mun_total = COALESCE(sub.soma_ibs_mun, 0),
                ibs_total = COALESCE(sub.soma_ibs, 0),
                cbs_total = COALESCE(sub.soma_cbs, 0),
                possui_ibscbs = (
                    COALESCE(sub.tem_ibs, FALSE)
                    OR COALESCE(sub.soma_ibs, 0) > 0
                    OR COALESCE(sub.soma_cbs, 0) > 0
                )
            FROM (
                SELECT
                    usuario_dono,
                    chave_nfe,
                    ROUND(COALESCE(SUM(ibs_uf_calculado), 0)::numeric, 2) AS soma_ibs_uf,
                    ROUND(COALESCE(SUM(ibs_mun_calculado), 0)::numeric, 2) AS soma_ibs_mun,
                    ROUND(COALESCE(SUM(ibs_calculado), 0)::numeric, 2) AS soma_ibs,
                    ROUND(COALESCE(SUM(cbs_calculado), 0)::numeric, 2) AS soma_cbs,
                    BOOL_OR(COALESCE(tem_ibscbs, FALSE)) AS tem_ibs
                FROM gadfiscal_itens
                GROUP BY usuario_dono, chave_nfe
            ) sub
            WHERE d.usuario_dono = sub.usuario_dono AND d.chave_nfe = sub.chave_nfe;
            """
        )


def excluir_documentos_e_itens(chaves_nfe: list[str], usuario_alvo: str | None = None) -> tuple[int, int]:
    usuario_atual = (usuario_alvo or st.session_state.get("usuario_logado", "")).strip()
    if not usuario_atual:
        raise PermissionError("Usuário não autenticado para exclusão.")
    if not chaves_nfe:
        return 0, 0
    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT * FROM gadfiscal_documentos WHERE usuario_dono = %s AND chave_nfe = ANY(%s)",
                (usuario_atual, chaves_nfe),
            )
            docs_alvo = cur.fetchall()

            cur.execute(
                "SELECT * FROM gadfiscal_itens WHERE usuario_dono = %s AND chave_nfe = ANY(%s)",
                (usuario_atual, chaves_nfe),
            )
            itens_alvo = cur.fetchall()

            itens_por_chave: dict[str, list[dict]] = {}
            for it in itens_alvo:
                itens_por_chave.setdefault(str(it.get("chave_nfe") or ""), []).append(dict(it))

            cur.execute(
                "DELETE FROM gadfiscal_itens WHERE usuario_dono = %s AND chave_nfe = ANY(%s)",
                (usuario_atual, chaves_nfe),
            )
            itens_removidos = cur.rowcount

            cur.execute(
                "DELETE FROM gadfiscal_documentos WHERE usuario_dono = %s AND chave_nfe = ANY(%s)",
                (usuario_atual, chaves_nfe),
            )
            docs_removidos = cur.rowcount

            for d in docs_alvo:
                d_dict = dict(d)
                ch = str(d_dict.get("chave_nfe", "") or "")
                snap_antes = _montar_snapshot_nfe(d_dict, itens_por_chave.get(ch, []))
                registrar_auditoria_sistema(
                    acao="EXCLUIR_NOTA",
                    chave_nfe=ch,
                    numero_nf=str(d_dict.get("numero_nf", "") or ""),
                    detalhes=(
                        f"Nota removida do espaço de '{usuario_atual}' (v{d_dict.get('versao_importacao', 1)} • "
                        f"Emitente: {d_dict.get('emitente', '')} • Valor: {d_dict.get('valor_nf', 0)} • "
                        f"{len(itens_por_chave.get(ch, []))} item(ns))"
                    ),
                    antes_dado=snap_antes,
                    depois_dado=None,
                    cur_existente=cur,
                )
        conn.commit()
    finally:
        conn.close()
    return docs_removidos, itens_removidos


def limpar_toda_base_importada(usuario_alvo: str | None = None) -> tuple[int, int]:
    usuario_atual = (usuario_alvo or st.session_state.get("usuario_logado", "")).strip()
    if not usuario_atual:
        raise PermissionError("Usuário não autenticado para limpeza da base.")
    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT * FROM gadfiscal_documentos WHERE usuario_dono = %s ORDER BY id ASC",
                (usuario_atual,),
            )
            docs_todos = [dict(r) for r in cur.fetchall()]
            cur.execute(
                "SELECT * FROM gadfiscal_itens WHERE usuario_dono = %s ORDER BY id ASC",
                (usuario_atual,),
            )
            itens_todos = [dict(r) for r in cur.fetchall()]

            itens_por_chave: dict[str, list[dict]] = {}
            for it in itens_todos:
                itens_por_chave.setdefault(str(it.get("chave_nfe") or ""), []).append(it)

            snapshots_antes = [
                _montar_snapshot_nfe(d, itens_por_chave.get(str(d.get("chave_nfe") or ""), []))
                for d in docs_todos
            ]

            cur.execute("DELETE FROM gadfiscal_itens WHERE usuario_dono = %s", (usuario_atual,))
            itens_removidos = cur.rowcount
            cur.execute("DELETE FROM gadfiscal_documentos WHERE usuario_dono = %s", (usuario_atual,))
            docs_removidos = cur.rowcount

            registrar_auditoria_sistema(
                acao="LIMPAR_BASE",
                detalhes=(
                    f"Limpeza do espaço de '{usuario_atual}': {docs_removidos} documento(s) e "
                    f"{itens_removidos} item(ns) excluídos"
                ),
                antes_dado={
                    "usuario_dono": usuario_atual,
                    "total_documentos": docs_removidos,
                    "total_itens": itens_removidos,
                    "documentos": snapshots_antes,
                },
                depois_dado=None,
                cur_existente=cur,
            )
        conn.commit()
    finally:
        conn.close()
    return docs_removidos, itens_removidos


def exigir_login():
    if "autenticado" not in st.session_state:
        st.session_state.autenticado = False
        st.session_state.usuario_logado = ""
        st.session_state.perfil_logado = ""
    if "tentativas_login_falhas" not in st.session_state:
        st.session_state.tentativas_login_falhas = 0
    if "bloqueado_ate" not in st.session_state:
        st.session_state.bloqueado_ate = 0.0
    if "limite_inatividade_seg" not in st.session_state:
        st.session_state.limite_inatividade_seg = INATIVIDADE_MAX_SEGUNDOS_PADRAO
    if "ultima_atividade_ts" not in st.session_state:
        st.session_state.ultima_atividade_ts = time.monotonic()
    if "motivo_saida_login" not in st.session_state:
        st.session_state.motivo_saida_login = ""

    if st.session_state.autenticado:
        limite_seg = int(st.session_state.get("limite_inatividade_seg") or INATIVIDADE_MAX_SEGUNDOS_PADRAO)
        ultimo_ts = float(st.session_state.get("ultima_atividade_ts") or time.monotonic())
        decorrido = int(time.monotonic() - ultimo_ts)
        if limite_seg > 0 and decorrido >= limite_seg:
            _encerrar_sessao_por_inatividade(decorrido, limite_seg)
        else:
            st.session_state.ultima_atividade_ts = time.monotonic()
            return

    agora = time.monotonic()
    bloqueio_ativo = agora < float(st.session_state.bloqueado_ate or 0.0)
    segundos_restantes = max(1, int(round(float(st.session_state.bloqueado_ate or 0.0) - agora)))

    _, col_banner_login, _ = st.columns([1, 2, 1])
    with col_banner_login:
        st.markdown(
            """
            <div class="login-banner">
                <span class="badge-azul">REFORMA TRIBUTÁRIA • IBS / CBS / IS</span>
                <h2>🛡️ GADFISCAL — Acesso ao Sistema</h2>
                <p>Auditoria Fiscal NF-e • Validação, recálculo e exportação consolidada</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    _, col_form_login, _ = st.columns([2, 1.1, 2])
    with col_form_login:
        motivo_saida = str(st.session_state.get("motivo_saida_login") or "").strip()
        if motivo_saida:
            st.warning(motivo_saida)

        if bloqueio_ativo:
            st.error(
                f"Acesso temporariamente bloqueado após {MAX_TENTATIVAS_LOGIN} tentativas inválidas. "
                f"Aguarde {segundos_restantes}s para tentar novamente."
            )

        st.markdown('<div class="login-campos-box">', unsafe_allow_html=True)
        with st.form("form_login_gadfiscal"):
            usuario = st.text_input("Usuário", value="master", disabled=bloqueio_ativo)
            senha = st.text_input("Senha", type="password", value="master123", disabled=bloqueio_ativo)
            entrar = st.form_submit_button(
                "Entrar no GADFISCAL",
                type="primary",
                width="stretch",
                disabled=bloqueio_ativo,
            )
        st.markdown("</div>", unsafe_allow_html=True)

        if entrar and not bloqueio_ativo:
            u_clean = usuario.strip()
            try:
                inicializar_tabelas()
                conn = get_conn()
                with conn.cursor() as cur:
                    cur.execute(
                        "SELECT id, usuario, senha_hash, perfil FROM gadfiscal_usuarios WHERE usuario = %s",
                        (u_clean,),
                    )
                    row = cur.fetchone()
                    senha_ok = False
                    novo_hash = None
                    if row:
                        senha_ok, novo_hash = verificar_senha_e_migrar(senha, row["senha_hash"])
                        if senha_ok and novo_hash:
                            cur.execute(
                                "UPDATE gadfiscal_usuarios SET senha_hash = %s WHERE id = %s",
                                (novo_hash, row["id"]),
                            )

                    if row and senha_ok:
                        registrar_auditoria_sistema(
                            acao="LOGIN_SUCESSO",
                            detalhes="Acesso autenticado no sistema GADFISCAL (PBKDF2)",
                            usuario_override=row["usuario"],
                            perfil_override=row["perfil"],
                            cur_existente=cur,
                        )
                    else:
                        st.session_state.tentativas_login_falhas += 1
                        falhas_atuais = st.session_state.tentativas_login_falhas
                        det_falha = f"Tentativa {falhas_atuais}/{MAX_TENTATIVAS_LOGIN} inválida para usuário '{u_clean}'"
                        if falhas_atuais >= MAX_TENTATIVAS_LOGIN:
                            st.session_state.bloqueado_ate = time.monotonic() + TEMPO_BLOQUEIO_SEGUNDOS
                            st.session_state.tentativas_login_falhas = 0
                            det_falha += f" • Bloqueio temporário de {TEMPO_BLOQUEIO_SEGUNDOS}s ativado"
                        registrar_auditoria_sistema(
                            acao="LOGIN_FALHA",
                            detalhes=det_falha,
                            usuario_override=u_clean,
                            perfil_override=row["perfil"] if row else "DESCONHECIDO",
                            cur_existente=cur,
                        )
                conn.commit()
                conn.close()

                if row and senha_ok:
                    st.session_state.tentativas_login_falhas = 0
                    st.session_state.bloqueado_ate = 0.0
                    st.session_state.autenticado = True
                    st.session_state.usuario_logado = row["usuario"]
                    st.session_state.perfil_logado = row["perfil"]
                    st.session_state.ultima_atividade_ts = time.monotonic()
                    st.session_state.motivo_saida_login = ""
                    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
                    st.rerun()
                else:
                    if time.monotonic() < float(st.session_state.bloqueado_ate or 0.0):
                        st.error(
                            f"Limite de {MAX_TENTATIVAS_LOGIN} tentativas atingido. "
                            f"Bloqueado por {TEMPO_BLOQUEIO_SEGUNDOS}s."
                        )
                    else:
                        restantes = MAX_TENTATIVAS_LOGIN - st.session_state.tentativas_login_falhas
                        st.error(f"Usuário ou senha inválidos. Tentativa(s) restante(s): {restantes}.")
            except Exception as exc:
                st.error(f"Falha ao conectar/autenticar no banco: {exc}")

    st.stop()


@st.cache_data(ttl=60, show_spinner=False)
def carregar_dados(
    db_url: str,
    usuario_logado: str,
    perfil_logado: str,
    tick: int = 0,
    incluir_auditoria_sys: bool = False,
    escopo_usuario: str = "MEU",
):
    conn = psycopg2.connect(db_url, cursor_factory=RealDictCursor)
    try:
        with conn.cursor() as cur:
            eh_master = (perfil_logado or "").upper().strip() == "MASTER"
            if eh_master and escopo_usuario == "TODOS":
                cur.execute("SELECT * FROM gadfiscal_documentos ORDER BY id DESC")
                docs = pd.DataFrame(cur.fetchall())
                cur.execute("SELECT * FROM gadfiscal_itens ORDER BY id DESC")
                itens = pd.DataFrame(cur.fetchall())
            elif eh_master and escopo_usuario and escopo_usuario != "MEU":
                cur.execute(
                    "SELECT * FROM gadfiscal_documentos WHERE usuario_dono = %s ORDER BY id DESC",
                    (escopo_usuario,),
                )
                docs = pd.DataFrame(cur.fetchall())
                cur.execute(
                    "SELECT * FROM gadfiscal_itens WHERE usuario_dono = %s ORDER BY id DESC",
                    (escopo_usuario,),
                )
                itens = pd.DataFrame(cur.fetchall())
            else:
                cur.execute(
                    "SELECT * FROM gadfiscal_documentos WHERE usuario_dono = %s ORDER BY id DESC",
                    (usuario_logado,),
                )
                docs = pd.DataFrame(cur.fetchall())
                cur.execute(
                    "SELECT * FROM gadfiscal_itens WHERE usuario_dono = %s ORDER BY id DESC",
                    (usuario_logado,),
                )
                itens = pd.DataFrame(cur.fetchall())

            cur.execute("SELECT id, usuario, perfil, criado_em FROM gadfiscal_usuarios ORDER BY id ASC")
            usuarios = pd.DataFrame(cur.fetchall())
            if incluir_auditoria_sys and eh_master:
                cur.execute("SELECT * FROM gadfiscal_auditoria_sistema ORDER BY id DESC")
                auditoria_sys = pd.DataFrame(cur.fetchall())
            else:
                auditoria_sys = pd.DataFrame()
    finally:
        conn.close()
    return docs, itens, usuarios, auditoria_sys


def formatar_moeda(valor) -> str:
    v = _r2(valor)
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


def montar_cruzamento_cnpj_periodo(
    docs: pd.DataFrame,
    itens: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    if docs.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    df_d = docs.copy()
    df_d["cnpj_norm"] = df_d.get("cnpj_emitente", pd.Series([""] * len(df_d))).fillna("").astype(str).str.strip()
    df_d["cnpj_norm"] = df_d["cnpj_norm"].replace("", "NÃO INFORMADO")
    df_d["emitente_norm"] = df_d.get("emitente", pd.Series([""] * len(df_d))).fillna("").astype(str).str.strip()
    df_d["competencia"] = (
        df_d.get("data_emissao", pd.Series([""] * len(df_d)))
        .fillna("")
        .astype(str)
        .str.slice(0, 7)
        .replace("", "SEM DATA")
    )

    if not itens.empty and "chave_nfe" in itens.columns:
        df_i = itens.copy()
        agg_itens_doc = (
            df_i.groupby("chave_nfe", dropna=False)
            .agg(
                qtd_itens=("n_item", "count"),
                qtd_itens_div=("divergente", lambda s: int(s.fillna(False).astype(bool).sum())),
                pis_itens=("valor_pis", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                cofins_itens=("valor_cofins", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            )
            .reset_index()
        )
        df_d = df_d.merge(agg_itens_doc, on="chave_nfe", how="left")
    else:
        df_d["qtd_itens"] = 0
        df_d["qtd_itens_div"] = 0
        df_d["pis_itens"] = 0.0
        df_d["cofins_itens"] = 0.0

    for col_num in ["valor_nf", "ibs_uf_total", "ibs_mun_total", "ibs_total", "cbs_total", "pis_itens", "cofins_itens"]:
        if col_num not in df_d.columns:
            df_d[col_num] = 0.0
        df_d[col_num] = df_d[col_num].apply(lambda x: _float_seguro(_r2(x)))

    df_d["qtd_itens"] = df_d["qtd_itens"].fillna(0).astype(int)
    df_d["qtd_itens_div"] = df_d["qtd_itens_div"].fillna(0).astype(int)
    df_d["possui_ibscbs_bool"] = df_d.get("possui_ibscbs", False).fillna(False).astype(bool)
    df_d["div_real_bool"] = df_d.get("divergencia_real", False).fillna(False).astype(bool)

    cruz_cnpj_comp = (
        df_d.groupby(["cnpj_norm", "emitente_norm", "competencia"], dropna=False)
        .agg(
            qtd_notas=("chave_nfe", "count"),
            notas_com_tag_ibscbs=("possui_ibscbs_bool", "sum"),
            notas_divergentes=("div_real_bool", "sum"),
            qtd_itens=("qtd_itens", "sum"),
            itens_divergentes=("qtd_itens_div", "sum"),
            valor_nf_total=("valor_nf", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            pis_total=("pis_itens", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            cofins_total=("cofins_itens", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            ibs_uf_total=("ibs_uf_total", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            ibs_mun_total=("ibs_mun_total", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            ibs_total=("ibs_total", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            cbs_total=("cbs_total", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
        )
        .reset_index()
        .sort_values(["cnpj_norm", "competencia"])
    )

    cruz_cnpj_comp["ibscbs_total"] = [
        _float_seguro(_r2(_d(a) + _d(b)))
        for a, b in zip(cruz_cnpj_comp["ibs_total"], cruz_cnpj_comp["cbs_total"])
    ]
    cruz_cnpj_comp["pis_cofins_total"] = [
        _float_seguro(_r2(_d(a) + _d(b)))
        for a, b in zip(cruz_cnpj_comp["pis_total"], cruz_cnpj_comp["cofins_total"])
    ]
    cruz_cnpj_comp["aliq_efetiva_ibscbs_pct"] = [
        _float_seguro(_r2((_d(ibscbs) / _d(vnf)) * Decimal("100"))) if _d(vnf) > 0 else 0.0
        for ibscbs, vnf in zip(cruz_cnpj_comp["ibscbs_total"], cruz_cnpj_comp["valor_nf_total"])
    ]
    cruz_cnpj_comp["taxa_divergencia_notas_pct"] = [
        _float_seguro(_r2((Decimal(int(nd)) / Decimal(int(qn))) * Decimal("100"))) if int(qn) > 0 else 0.0
        for nd, qn in zip(cruz_cnpj_comp["notas_divergentes"], cruz_cnpj_comp["qtd_notas"])
    ]

    cruz_cnpj_comp["var_aliq_efetiva_pp"] = (
        cruz_cnpj_comp.groupby("cnpj_norm")["aliq_efetiva_ibscbs_pct"]
        .diff()
        .fillna(0.0)
        .apply(lambda x: _float_seguro(_r2(x)))
    )
    cruz_cnpj_comp["alerta_historico"] = [
        "⚠️ Variação brusca (>0,20 p.p.)" if abs(_d(v)) > Decimal("0.20") else "Estável / Inicial"
        for v in cruz_cnpj_comp["var_aliq_efetiva_pp"]
    ]

    cruz_cnpj_comp = cruz_cnpj_comp.rename(
        columns={
            "cnpj_norm": "cnpj_emitente",
            "emitente_norm": "emitente",
        }
    )

    if not itens.empty:
        df_ex = itens.copy()
        df_ex["cnpj_emitente"] = df_ex.get("cnpj_emitente", pd.Series([""] * len(df_ex))).fillna("").astype(str).replace("", "NÃO INFORMADO")
        if "chave_nfe" in df_ex.columns and "emitente" in df_d.columns:
            mapa_emit = df_d[["chave_nfe", "emitente"]].drop_duplicates("chave_nfe")
            df_ex = df_ex.merge(mapa_emit, on="chave_nfe", how="left")
        else:
            df_ex["emitente"] = ""

        df_ex_div = df_ex[df_ex.get("divergente", False).fillna(False).astype(bool)].copy()
        if not df_ex_div.empty:
            for c_opt in ["cst_ibscbs", "cclass_trib", "regra_ibscbs_aplicada"]:
                if c_opt not in df_ex_div.columns:
                    df_ex_div[c_opt] = ""
            painel_excecoes = (
                df_ex_div.groupby(
                    ["cnpj_emitente", "emitente", "cfop", "ncm", "cst_ibscbs", "cclass_trib", "motivo"],
                    dropna=False,
                )
                .agg(
                    ocorrencias=("n_item", "count"),
                    valor_itens_afetados=("valor_item", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                    ibs_calculado_afetado=("ibs_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                    cbs_calculado_afetado=("cbs_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                )
                .reset_index()
                .sort_values(["ocorrencias", "valor_itens_afetados"], ascending=[False, False])
            )
        else:
            painel_excecoes = pd.DataFrame()
    else:
        painel_excecoes = pd.DataFrame()

    if not itens.empty:
        df_ncm = itens.copy()
        for c_opt in ["cst_ibscbs", "cclass_trib", "regra_ibscbs_aplicada"]:
            if c_opt not in df_ncm.columns:
                df_ncm[c_opt] = ""
        cruz_ncm = (
            df_ncm.groupby(["ncm", "cfop", "cst_ibscbs", "cclass_trib", "regra_ibscbs_aplicada"], dropna=False)
            .agg(
                qtd_itens=("n_item", "count"),
                itens_divergentes=("divergente", lambda s: int(s.fillna(False).astype(bool).sum())),
                valor_total_itens=("valor_item", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                pis_total=("valor_pis", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                cofins_total=("valor_cofins", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_total=("ibs_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                cbs_total=("cbs_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            )
            .reset_index()
            .sort_values("valor_total_itens", ascending=False)
        )
    else:
        cruz_ncm = pd.DataFrame()

    return cruz_cnpj_comp, painel_excecoes, cruz_ncm


def gerar_excel_gadfiscal(
    docs: pd.DataFrame,
    itens: pd.DataFrame,
    auditoria_sys: pd.DataFrame | None = None,
    regras_df: pd.DataFrame | None = None,
) -> bytes:
    cruz_cnpj_comp, painel_excecoes, cruz_ncm = montar_cruzamento_cnpj_periodo(docs, itens)
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        if not cruz_cnpj_comp.empty:
            cruz_cnpj_comp.to_excel(writer, sheet_name="Cruzamento_CNPJ_Periodo", index=False)
        if not painel_excecoes.empty:
            painel_excecoes.to_excel(writer, sheet_name="Excecoes_Prioritarias", index=False)
        if not cruz_ncm.empty:
            cruz_ncm.to_excel(writer, sheet_name="Consolidado_NCM_cClass", index=False)
        docs.to_excel(writer, sheet_name="Documentos", index=False)
        itens.to_excel(writer, sheet_name="Itens", index=False)
        if regras_df is not None and not regras_df.empty:
            regras_df.to_excel(writer, sheet_name="Regras_IBSCBS", index=False)
        if auditoria_sys is not None and not auditoria_sys.empty:
            auditoria_sys.to_excel(writer, sheet_name="Auditoria_Sistema", index=False)
    buffer.seek(0)
    return buffer.getvalue()


def _normalizar_lista_motivos(itens_motivo: list[str]) -> list[str]:
    limpos: list[str] = []
    vistos_norm: set[str] = set()
    for item in itens_motivo:
        txt = re.sub(r"\s+", " ", str(item or "").strip())
        if not txt:
            continue
        chave_norm = re.sub(r"[^a-z0-9]+", " ", txt.lower()).strip()
        if not chave_norm or chave_norm in vistos_norm:
            continue
        vistos_norm.add(chave_norm)
        limpos.append(txt)
    return limpos


def separar_motivos_em_campos(texto_motivo: str) -> dict[str, str]:
    partes = [p.strip() for p in re.split(r"\s*\|\s*|\s*;\s*", str(texto_motivo or "")) if p.strip()]
    cst_list, ncm_list, pis_list, cof_list, ibs_list = [], [], [], [], []

    for parte in partes:
        p_low = parte.lower()
        p_tokens = set(re.findall(r"[a-z0-9_]+", p_low))

        is_total_nfe = "total da nf-e" in p_low or "totais da nf-e" in p_low

        eh_pis = (
            "pis" in p_tokens
            or "vpis" in p_tokens
            or bool(re.search(r"\btotal da nf-e\s*\(\s*vpis\b", p_low))
        )
        eh_cofins = (
            "cofins" in p_tokens
            or "vcofins" in p_tokens
            or bool(re.search(r"\btotal da nf-e\s*\(\s*vcofins\b", p_low))
        )
        eh_ncm = (
            "ncm" in p_tokens
            or "cest" in p_tokens
            or "ncm ausente" in p_low
        )
        eh_cst_cfop_rel = (
            "cfop" in p_tokens
            or "csosn" in p_tokens
            or "cst x cfop" in p_low
            or "cst x regime" in p_low
            or (
                not eh_pis
                and not eh_cofins
                and ("cst" in p_tokens or "cclasstrib" in p_tokens)
            )
        )
        eh_ibs_cbs = (
            any(tok in p_tokens for tok in ("ibs", "ibc", "cbs", "cclasstrib", "icmstot", "ibscbs", "vibs", "vcbs", "vibsuf", "vibsmon", "pibsum"))
            or "ibs uf" in p_low
            or "ibs mun" in p_low
            or "ibs/ibc" in p_low
            or bool(re.search(r"\btotal da nf-e\s*\(\s*v(ibs|cbs|ibsuf|ibsmon)\b", p_low))
        )

        # Totais gerais da NF-e (ex.: vProd, vDesc, vFrete, vSeg, vOutro) não devem poluir IBS/CBS se não forem IBS/CBS
        if is_total_nfe and not (eh_pis or eh_cofins or eh_ibs_cbs or eh_ncm or eh_cst_cfop_rel):
            ibs_list.append(parte)
            continue

        # Regra cruzada CFOP x PIS/COFINS/Regime: direciona ao tributo específico quando presente;
        # caso contrário, vai para motivo_cst
        if eh_cst_cfop_rel and not eh_ibs_cbs:
            if eh_pis:
                pis_list.append(parte)
            elif eh_cofins:
                cof_list.append(parte)
            else:
                cst_list.append(parte)

        if eh_ncm and not eh_ibs_cbs:
            ncm_list.append(parte)

        if eh_pis and not eh_ibs_cbs and not eh_cst_cfop_rel:
            pis_list.append(parte)

        if eh_cofins and not eh_ibs_cbs and not eh_cst_cfop_rel:
            cof_list.append(parte)

        if eh_ibs_cbs or not (eh_cst_cfop_rel or eh_ncm or eh_pis or eh_cofins):
            ibs_list.append(parte)

    return {
        "motivo_cst": " • ".join(_normalizar_lista_motivos(cst_list)),
        "motivo_ncm": " • ".join(_normalizar_lista_motivos(ncm_list)),
        "motivo_pis": " • ".join(_normalizar_lista_motivos(pis_list)),
        "motivo_cofins": " • ".join(_normalizar_lista_motivos(cof_list)),
        "motivo_ibscbs": " • ".join(_normalizar_lista_motivos(ibs_list)),
    }
def _render_card_motivo_campo(titulo: str, texto_divergencia: str, texto_sem_div: str):
    tem_div = bool((texto_divergencia or "").strip())
    box_cls = "motivo-box-div" if tem_div else "motivo-box-ok"
    tit_cls = "motivo-titulo-div" if tem_div else "motivo-titulo-ok"
    conteudo_bruto = texto_divergencia.strip() if tem_div else texto_sem_div
    conteudo = html.escape(conteudo_bruto)
    st.markdown(
        f'<div class="{box_cls}"><div class="{tit_cls}">{html.escape(titulo)}</div><div class="motivo-texto">{conteudo}</div></div>',
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# Parser de XML NF-e, validação CFOP x CST, regimes, totais e IBS/CBS (Decimal)
# ---------------------------------------------------------------------------
CSTS_VALIDOS_PIS_COFINS = {
    "01", "02", "03", "04", "05", "06", "07", "08", "09",
    "49", "50", "51", "52", "53", "54", "55", "56",
    "60", "61", "62", "63", "64", "65", "66", "67",
    "70", "71", "72", "73", "74", "75", "98", "99",
}
CSTS_MONOFASICOS = {"04"}
CSTS_SEM_INCIDENCIA = {"04", "05", "06", "07", "08", "09", "49", "70", "71", "72", "73", "74", "75", "98", "99"}
CSTS_TRIBUTADOS = {"01", "02", "50", "51", "52", "53", "54", "55", "56", "60", "61", "62", "63", "64", "65", "66", "67"}

CFOPS_VALIDOS_NF = {
    "1101", "1102", "1111", "1113", "1116", "1117", "1118", "1120", "1121", "1122", "1124", "1125", "1126", "1128",
    "1151", "1152", "1153", "1154", "1201", "1202", "1203", "1204", "1205", "1206", "1207", "1208", "1209",
    "1251", "1252", "1253", "1254", "1255", "1256", "1257", "1301", "1302", "1303", "1304", "1305", "1306",
    "1351", "1352", "1353", "1354", "1355", "1356", "1401", "1403", "1406", "1407", "1408", "1409", "1410", "1411",
    "1414", "1415", "1451", "1452", "1501", "1503", "1504", "1505", "1506", "1551", "1552", "1553", "1554", "1555",
    "1601", "1602", "1603", "1604", "1605", "1651", "1652", "1653", "1658", "1659", "1660", "1661", "1662", "1663", "1664",
    "1901", "1902", "1903", "1904", "1905", "1906", "1907", "1908", "1909", "1910", "1911", "1912", "1913", "1914",
    "1915", "1916", "1917", "1918", "1919", "1920", "1921", "1922", "1923", "1924", "1925", "1926", "1931", "1932", "1933", "1934", "1949",
    "2101", "2102", "2111", "2113", "2116", "2117", "2118", "2120", "2121", "2122", "2124", "2125", "2126", "2128",
    "2151", "2152", "2153", "2154", "2201", "2202", "2203", "2204", "2205", "2206", "2207", "2208", "2209",
    "2251", "2252", "2253", "2254", "2255", "2256", "2257", "2301", "2302", "2303", "2304", "2305", "2306",
    "2351", "2352", "2353", "2354", "2355", "2356", "2401", "2403", "2406", "2407", "2408", "2409", "2410", "2411",
    "2414", "2415", "2501", "2503", "2504", "2505", "2506", "2551", "2552", "2553", "2554", "2555",
    "2603", "2651", "2652", "2653", "2658", "2659", "2660", "2661", "2662", "2663", "2664",
    "2901", "2902", "2903", "2904", "2905", "2906", "2907", "2908", "2909", "2910", "2911", "2912", "2913", "2914",
    "2915", "2916", "2917", "2918", "2919", "2920", "2921", "2922", "2923", "2924", "2925", "2931", "2932", "2933", "2934", "2949",
    "3101", "3102", "3126", "3127", "3129", "3201", "3202", "3205", "3206", "3207", "3211",
    "3251", "3301", "3351", "3352", "3353", "3354", "3355", "3356", "3357", "3503", "3551", "3553", "3930", "3949",
    "5101", "5102", "5103", "5104", "5105", "5106", "5109", "5110", "5111", "5112", "5113", "5114", "5115", "5116", "5117", "5118", "5119", "5120", "5122", "5123", "5124", "5125",
    "5151", "5152", "5153", "5155", "5156", "5201", "5202", "5205", "5206", "5207", "5208", "5209", "5210",
    "5251", "5252", "5253", "5254", "5255", "5256", "5257", "5258", "5301", "5302", "5303", "5304", "5305", "5306", "5307",
    "5351", "5352", "5353", "5354", "5355", "5356", "5357", "5359", "5360", "5401", "5402", "5403", "5405", "5408", "5409", "5410", "5411",
    "5412", "5413", "5414", "5415", "5451", "5501", "5502", "5503", "5504", "5505", "5551", "5552", "5553", "5554", "5555", "5556",
    "5601", "5602", "5603", "5605", "5606", "5651", "5652", "5653", "5654", "5655", "5656", "5657", "5658", "5659", "5660", "5661", "5662", "5663", "5664", "5665", "5666", "5667",
    "5901", "5902", "5903", "5904", "5905", "5906", "5907", "5908", "5909", "5910", "5911", "5912", "5913", "5914", "5915", "5916", "5917", "5918", "5919", "5920", "5921", "5922", "5923", "5924", "5925", "5926", "5927", "5928", "5929", "5931", "5932", "5933", "5934", "5949",
    "6101", "6102", "6103", "6104", "6105", "6106", "6107", "6108", "6109", "6110", "6111", "6112", "6113", "6114", "6115", "6116", "6117", "6118", "6119", "6120", "6122", "6123", "6124", "6125",
    "6151", "6152", "6153", "6155", "6156", "6201", "6202", "6205", "6206", "6207", "6208", "6209", "6210",
    "6251", "6252", "6253", "6254", "6255", "6256", "6257", "6258", "6301", "6302", "6303", "6304", "6305", "6306", "6307",
    "6351", "6352", "6353", "6354", "6355", "6356", "6357", "6359", "6360", "6401", "6402", "6403", "6404", "6408", "6409", "6410", "6411",
    "6412", "6413", "6414", "6415", "6451", "6501", "6502", "6503", "6504", "6505", "6551", "6552", "6553", "6554", "6555", "6556",
    "6603", "6651", "6652", "6653", "6654", "6655", "6656", "6657", "6658", "6659", "6660", "6661", "6662", "6663", "6664", "6665", "6666", "6667",
    "6901", "6902", "6903", "6904", "6905", "6906", "6907", "6908", "6909", "6910", "6911", "6912", "6913", "6914", "6915", "6916", "6917", "6918", "6919", "6920", "6921", "6922", "6923", "6924", "6925", "6929", "6931", "6932", "6933", "6934", "6949",
    "7101", "7102", "7105", "7106", "7127", "7201", "7202", "7205", "7207", "7210", "7211", "7251", "7301", "7358", "7501", "7551", "7553", "7556", "7651", "7654", "7667", "7930", "7949",
}

CFOPS_DEVOLUCAO_RETORNO = {
    "1201", "1202", "1203", "1204", "1208", "1209", "1410", "1411", "1553", "1660", "1661", "1662",
    "2201", "2202", "2203", "2204", "2208", "2209", "2410", "2411", "2553", "2660", "2661", "2662",
    "5201", "5202", "5208", "5209", "5210", "5410", "5411", "5553", "5556", "5660", "5661", "5662",
    "6201", "6202", "6208", "6209", "6210", "6410", "6411", "6553", "6556", "6660", "6661", "6662",
}
CFOPS_TRANSFERENCIA = {
    "1151", "1152", "1153", "1154", "1408", "1409", "1552", "1658", "1659",
    "2151", "2152", "2153", "2154", "2408", "2409", "2552", "2658", "2659",
    "5151", "5152", "5155", "5156", "5408", "5409", "5552", "5658", "5659",
    "6151", "6152", "6155", "6156", "6408", "6409", "6552", "6658", "6659",
}
CFOPS_BONIFICACAO_BRINDE_DOACAO = {"5910", "6910", "5911", "6911", "1910", "2910"}
CFOPS_VENDA_COMERCIAL_PADRAO = {
    "5101", "5102", "5103", "5104", "5105", "5106", "5109", "5110", "5111", "5112", "5113", "5114", "5115", "5116", "5117", "5118", "5119", "5120", "5122", "5123", "5124", "5125",
    "6101", "6102", "6103", "6104", "6105", "6106", "6107", "6108", "6109", "6110", "6111", "6112", "6113", "6114", "6115", "6116", "6117", "6118", "6119", "6120", "6122", "6123", "6124", "6125",
}


def _texto_tag(elem, tag_local: str) -> str:
    if elem is None:
        return ""
    for node in elem.iter():
        nome = node.tag.split("}")[-1] if "}" in node.tag else node.tag
        if nome == tag_local:
            return (node.text or "").strip()
    return ""


def _num_tag(elem, tag_local: str, padrao: Decimal = Decimal("0")) -> Decimal:
    txt = _texto_tag(elem, tag_local)
    if not txt:
        return padrao
    return _d(txt, str(padrao))


def _primeiro_num_tag(elem, tags_locais: list[str], padrao: Decimal = Decimal("-1")) -> Decimal:
    for tag in tags_locais:
        txt = _texto_tag(elem, tag)
        if txt != "":
            val = _d(txt, str(_SENTINELA_NUM))
            if val != _SENTINELA_NUM:
                return val
    return padrao


def _bloco_imposto(det, tag_pai: str):
    if det is None:
        return None
    for node in det.iter():
        nome = node.tag.split("}")[-1] if "}" in node.tag else node.tag
        if nome == tag_pai:
            return node
    return None


CFOPS_SEM_INCIDENCIA_COMERCIAL = {
    "5910", "6910", "5911", "6911", "1910", "2910",
    "5915", "6915", "5916", "6916", "1915", "2915", "1916", "2916",
    "5949", "6949", "1949", "2949",
}


def carregar_regras_ibscbs(apenas_ativas: bool = True) -> list[dict]:
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            if apenas_ativas:
                cur.execute(
                    "SELECT * FROM gadfiscal_regras_ibscbs WHERE ativo = TRUE ORDER BY id ASC"
                )
            else:
                cur.execute("SELECT * FROM gadfiscal_regras_ibscbs ORDER BY id ASC")
            return [dict(r) for r in cur.fetchall()]
    except Exception:
        return []
    finally:
        conn.close()


def _resolver_regra_ibscbs(
    regras: list[dict],
    cst_ibscbs: str,
    cclass_trib: str,
    ncm: str,
    cfop: str,
    regime_tributario: str,
) -> dict | None:
    cst_in = (cst_ibscbs or "").strip().upper()
    cclass_in = (cclass_trib or "").strip().upper()
    ncm_in = re.sub(r"\D", "", str(ncm or ""))
    cfop_in = re.sub(r"\D", "", str(cfop or ""))
    reg_in = (regime_tributario or "").strip().lower()

    melhor_regra = None
    melhor_score = -1

    for r in regras:
        r_cst = str(r.get("cst_ibscbs") or "").strip().upper()
        r_cclass = str(r.get("cclass_trib") or "").strip().upper()
        r_ncm = re.sub(r"\D", "", str(r.get("ncm_prefixo") or ""))
        r_cfop = re.sub(r"\D", "", str(r.get("cfop_prefixo") or ""))
        r_reg = str(r.get("regime_alvo") or "TODOS").strip().lower()

        if r_reg not in ("", "todos") and r_reg not in reg_in:
            continue
        if r_cst and r_cst != cst_in:
            continue
        if r_cclass and r_cclass != cclass_in:
            continue
        if r_ncm and not ncm_in.startswith(r_ncm):
            continue
        if r_cfop and not cfop_in.startswith(r_cfop):
            continue

        score = 0
        if r_cclass:
            score += 100
        if r_cst:
            score += 50
        if r_ncm:
            score += 10 + len(r_ncm)
        if r_cfop:
            score += 5 + len(r_cfop)
        if r_reg not in ("", "todos"):
            score += 3

        if score > melhor_score:
            melhor_score = score
            melhor_regra = r

    return melhor_regra


def _validar_estrutura_ibscbs_item(
    tem_tag_ibs: bool,
    cst_ibscbs: str,
    cclass_trib: str,
    ncm: str,
    cfop: str,
    tp_nf: str,
    id_dest: str,
    regime_tributario: str,
    base_ibscbs: Decimal,
    vprod_liq: Decimal,
    ibs_total_inf: Decimal,
    cbs_inf: Decimal,
    regra_matched: dict | None,
) -> list[str]:
    msgs: list[str] = []
    cst_limpo = (cst_ibscbs or "").strip()
    cclass_limpo = (cclass_trib or "").strip()
    cfop_limpo = re.sub(r"\D", "", str(cfop or ""))
    regime_low = (regime_tributario or "").lower()

    if tem_tag_ibs:
        if not cst_limpo:
            msgs.append("IBS/CBS: grupo informado no XML sem tag <CST> preenchida")
        if not cclass_limpo:
            msgs.append("IBS/CBS: grupo informado no XML sem tag <cClassTrib> preenchida")
        elif not re.fullmatch(r"[A-Za-z0-9]{4,10}", cclass_limpo):
            msgs.append(f"IBS/CBS: <cClassTrib> '{cclass_limpo}' fora do padrão esperado")

    if regra_matched:
        cod_r = regra_matched.get("codigo_regra", "REGRA")
        tratamento = str(regra_matched.get("tratamento") or "TRIBUTADO").upper()
        exige_dest = bool(regra_matched.get("exige_destaque", True))

        if exige_dest and not tem_tag_ibs:
            msgs.append(
                f"IBS/CBS [{cod_r}]: operação exige grupo/destaque IBS/CBS ({regra_matched.get('descricao', '')})"
            )
        if tratamento in ("ISENTO", "IMUNE", "DIFERIDO", "SUSPENSO", "SEM_INCIDENCIA"):
            if _r2(ibs_total_inf) > Decimal("0.02") or _r2(cbs_inf) > Decimal("0.02"):
                msgs.append(
                    f"IBS/CBS [{cod_r}]: tratamento '{tratamento}' não deve destacar valor "
                    f"(IBS R$ {_r2(ibs_total_inf):.2f} / CBS R$ {_r2(cbs_inf):.2f})"
                )

    if tem_tag_ibs and cfop_limpo in CFOPS_SEM_INCIDENCIA_COMERCIAL:
        if _r2(ibs_total_inf) > Decimal("0.02") or _r2(cbs_inf) > Decimal("0.02"):
            msgs.append(
                f"IBS/CBS x CFOP {cfop_limpo}: remessa/bonificação/outras com valor destacado "
                f"(IBS R$ {_r2(ibs_total_inf):.2f} / CBS R$ {_r2(cbs_inf):.2f})"
            )

    if tem_tag_ibs and (cfop_limpo in CFOPS_DEVOLUCAO_RETORNO or cfop_limpo[1:3] == "20"):
        if not cclass_limpo and not cst_limpo:
            msgs.append(
                f"IBS/CBS x CFOP {cfop_limpo}: devolução sem CST/cClassTrib de estorno/ajuste informado"
            )

    if "simples" in regime_low and tem_tag_ibs:
        if (_r2(ibs_total_inf) > Decimal("0.02") or _r2(cbs_inf) > Decimal("0.02")) and not regra_matched:
            msgs.append(
                f"IBS/CBS x Regime: Simples Nacional com destaque de IBS/CBS "
                f"(IBS R$ {_r2(ibs_total_inf):.2f} / CBS R$ {_r2(cbs_inf):.2f}) sem regra de exceção cadastrada"
            )

    if tem_tag_ibs and base_ibscbs > 0 and vprod_liq > 0:
        if base_ibscbs > (vprod_liq + Decimal("0.05")):
            msgs.append(
                f"IBS/CBS Base: vBC (R$ {_r2(base_ibscbs):.2f}) maior que valor líquido do item (R$ {_r2(vprod_liq):.2f}) sem regra de acréscimo"
            )

    return msgs


def _validar_cfop_e_cst(
    nome_trib: str,
    cst: str,
    cfop: str,
    aliq_inf: Decimal,
    val_inf: Decimal,
    regime_tributario: str,
    tp_nf: str = "1",
    id_dest: str = "",
) -> list[str]:
    msgs: list[str] = []
    cst_limpo = (cst or "").strip()
    cfop_limpo = re.sub(r"\D", "", str(cfop or ""))
    regime_low = (regime_tributario or "").lower()
    tp_nf_limpo = str(tp_nf or "1").strip()
    id_dest_limpo = str(id_dest or "").strip()

    if len(cfop_limpo) != 4 or not cfop_limpo.isdigit():
        msgs.append(f"CFOP '{cfop or 'N/I'}' inválido ou incompleto (esperado 4 dígitos)")
        return msgs

    if cfop_limpo not in CFOPS_VALIDOS_NF:
        msgs.append(f"CFOP '{cfop_limpo}' inexistente ou fora da tabela oficial de NF-e")

    primeiro_dig = cfop_limpo[0]
    if tp_nf_limpo == "0" and primeiro_dig in ("5", "6", "7"):
        msgs.append(
            f"CFOP '{cfop_limpo}' de saída (inicia com {primeiro_dig}) em NF-e de ENTRADA (tpNF=0)"
        )
    elif tp_nf_limpo == "1" and primeiro_dig in ("1", "2", "3"):
        msgs.append(
            f"CFOP '{cfop_limpo}' de entrada (inicia com {primeiro_dig}) em NF-e de SAÍDA (tpNF=1)"
        )

    if id_dest_limpo == "1" and primeiro_dig in ("2", "6"):
        msgs.append(
            f"CFOP '{cfop_limpo}' interestadual (inicia com {primeiro_dig}) para operação INTERNA (idDest=1)"
        )
    elif id_dest_limpo == "2" and primeiro_dig in ("1", "5"):
        msgs.append(
            f"CFOP '{cfop_limpo}' interno (inicia com {primeiro_dig}) para operação INTERESTADUAL (idDest=2)"
        )
    elif id_dest_limpo == "3" and primeiro_dig != "7" and tp_nf_limpo == "1":
        msgs.append(
            f"CFOP '{cfop_limpo}' não é de exterior (esperado início 7) para operação com EXTERIOR (idDest=3)"
        )

    ambito_uf = (
        "Interna (UF)"
        if primeiro_dig in ("1", "5")
        else ("Interestadual" if primeiro_dig in ("2", "6") else ("Exterior" if primeiro_dig in ("3", "7") else "Outro"))
    )

    if cfop_limpo in CFOPS_DEVOLUCAO_RETORNO or cfop_limpo[1:3] == "20":
        if cst_limpo in ("01", "02") and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"operação de devolução/retorno com débito/crédito de venda tributada (CST 01/02)"
            )

    if cfop_limpo in CFOPS_TRANSFERENCIA or cfop_limpo[1:3] == "15":
        if cst_limpo in ("01", "02") and "simples" not in regime_low:
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"transferência com CST de operação comercial tributada ({cst_limpo})"
            )

    if cfop_limpo in CFOPS_BONIFICACAO_BRINDE_DOACAO:
        if cst_limpo in ("01", "02") and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"bonificação/brinde não deve ser tratado como venda tributada padrão"
            )

    if "simples" in regime_low and cst_limpo in ("01", "02") and cfop_limpo in CFOPS_VENDA_COMERCIAL_PADRAO:
        msgs.append(
            f"CFOP x Regime ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo}): "
            f"regime Simples Nacional selecionado, mas item informa CST tributado '{cst_limpo}'"
        )

    return msgs


def _auditar_tributo_federal(
    nome_trib: str,
    cst: str,
    cfop: str,
    aliq_inf: Decimal,
    val_inf: Decimal,
    vbc_item: Decimal,
    aliq_ref_padrao: Decimal,
    regime_tributario: str,
    tp_nf: str = "1",
    id_dest: str = "",
) -> tuple[bool, list[str]]:
    mensagens: list[str] = []
    cst_limpo = (cst or "").strip()
    regime_low = (regime_tributario or "").lower()
    tol_valor = Decimal("0.02")
    tol_aliq = Decimal("0.05")

    if not cst_limpo:
        mensagens.append(f"CST {nome_trib} não informado no item")
    elif cst_limpo not in CSTS_VALIDOS_PIS_COFINS:
        mensagens.append(f"CST {nome_trib} '{cst_limpo}' inválido/inexistente na tabela oficial")

    mensagens.extend(
        _validar_cfop_e_cst(
            nome_trib, cst_limpo, cfop, aliq_inf, val_inf, regime_tributario, tp_nf=tp_nf, id_dest=id_dest
        )
    )

    if cst_limpo in CSTS_MONOFASICOS and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
        mensagens.append(
            f"CST {nome_trib} {cst_limpo} (monofásico) não deve ter alíquota ({_r2(aliq_inf):.2f}%) nem valor (R$ {_r2(val_inf):.2f})"
        )
    elif cst_limpo in CSTS_SEM_INCIDENCIA:
        if _r4(aliq_inf) > 0 or _r2(val_inf) > 0:
            mensagens.append(
                f"CST {nome_trib} {cst_limpo} (sem incidência/alíquota zero) não deve ter alíquota ({_r2(aliq_inf):.2f}%) nem valor (R$ {_r2(val_inf):.2f})"
            )
    else:
        base = vbc_item if vbc_item > 0 else Decimal("0.00")
        if "simples" in regime_low:
            if _r4(aliq_inf) > 0 or _r2(val_inf) > 0:
                mensagens.append(
                    f"{nome_trib} no Simples Nacional com alíquota/valor destacado ({_r2(aliq_inf):.2f}% / R$ {_r2(val_inf):.2f})"
                )
        else:
            if cst_limpo in CSTS_TRIBUTADOS and aliq_inf <= 0:
                mensagens.append(
                    f"CST {nome_trib} {cst_limpo} (tributado) com alíquota zerada (esperado ~{aliq_ref_padrao:.2f}% no {regime_tributario})"
                )
            elif cst_limpo in CSTS_TRIBUTADOS and abs(aliq_inf - aliq_ref_padrao) > tol_aliq:
                mensagens.append(
                    f"CST {nome_trib} {cst_limpo} com alíquota {_r2(aliq_inf):.2f}% divergente da referência ({aliq_ref_padrao:.2f}% • {regime_tributario})"
                )

            aliq_esperada = aliq_inf if aliq_inf > 0 else aliq_ref_padrao
            valor_esperado = _r2(base * (aliq_esperada / Decimal("100")))
            diff_val = _r2(_r2(val_inf) - valor_esperado)
            if abs(diff_val) > tol_valor:
                mensagens.append(
                    f"{nome_trib} divergente (CST {cst_limpo or 'N/I'}, alíq {_r2(aliq_inf):.2f}%): "
                    f"informado R$ {_r2(val_inf):.2f}, esperado R$ {valor_esperado:.2f} (dif: R$ {diff_val:+.2f})"
                )

    return (len(mensagens) > 0), mensagens


def _eh_cenario_sem_cobranca_ibscbs(cst_ibscbs: str, cclass_trib: str) -> bool:
    cods = f"{(cst_ibscbs or '').strip()} {(cclass_trib or '').strip()}".lower()
    if not cods.strip():
        return False
    for termo in ("isento", "imune", "imunidade", "diferid", "suspens", "monofas", "aliquota zero", "alíquota zero", "nao tribut", "não tribut"):
        if termo in cods:
            return True
    return False


def _auditar_componente_ibscbs(
    nome_trib: str,
    val_xml: Decimal,
    aliq_xml: Decimal,
    base_item: Decimal,
    aliq_ref_padrao: Decimal,
    cst_ibscbs: str = "",
    cclass_trib: str = "",
) -> tuple[bool, list[str], Decimal]:
    mensagens: list[str] = []
    cst_limpo = (cst_ibscbs or "").strip()
    cclass_limpo = (cclass_trib or "").strip()
    tol_valor = Decimal("0.02")
    tol_aliq = Decimal("0.05")

    if cst_limpo and not re.fullmatch(r"[A-Za-z0-9]{2,4}", cst_limpo):
        mensagens.append(f"CST {nome_trib} '{cst_limpo}' fora do padrão esperado")

    sem_cobranca = _eh_cenario_sem_cobranca_ibscbs(cst_limpo, cclass_limpo)

    if sem_cobranca:
        if val_xml > tol_valor or aliq_xml > tol_aliq:
            mensagens.append(
                f"{nome_trib} com código isento/diferido/sem cobrança ({cst_limpo or cclass_limpo}) "
                f"possui valor/alíquota informada (R$ {_r2(val_xml):.2f} / {_r2(aliq_xml):.2f}%)"
            )
        val_final = _r2(val_xml) if val_xml >= 0 else Decimal("0.00")
        return (len(mensagens) > 0), mensagens, val_final

    aliq_efetiva = aliq_xml if aliq_xml >= 0 else aliq_ref_padrao
    if aliq_xml >= 0 and aliq_ref_padrao >= 0 and abs(aliq_xml - aliq_ref_padrao) > tol_aliq:
        mensagens.append(
            f"{nome_trib} com alíquota {_r2(aliq_xml):.2f}% divergente da referência ({_r2(aliq_ref_padrao):.2f}%)"
        )

    valor_esperado = _r2(base_item * (aliq_efetiva / Decimal("100")))

    if val_xml >= 0:
        val_inf_r2 = _r2(val_xml)
        diff_val = _r2(val_inf_r2 - valor_esperado)
        if abs(diff_val) > tol_valor:
            mensagens.append(
                f"{nome_trib} divergente (CST {cst_limpo or 'N/I'}, cClassTrib {cclass_limpo or 'N/I'}, "
                f"base R$ {_r2(base_item):.2f}, alíq {_r2(aliq_efetiva):.2f}%): "
                f"informado R$ {val_inf_r2:.2f}, esperado R$ {valor_esperado:.2f} (dif: R$ {diff_val:+.2f})"
            )
        return (len(mensagens) > 0), mensagens, val_inf_r2

    return (len(mensagens) > 0), mensagens, valor_esperado


def _extrair_xmls_recursivo(
    nome_arquivo: str,
    conteudo_bytes: bytes,
    origem_zip: str | None = None,
) -> list[tuple[str, bytes]]:
    """Extrai XMLs de arquivos .xml e .zip (inclusive .zip aninhados e pastas) em memória."""
    xmls: list[tuple[str, bytes]] = []
    nome_limpo = (nome_arquivo or "").strip()
    if not nome_limpo or not conteudo_bytes:
        return xmls

    partes = nome_limpo.replace("\\", "/").split("/")
    if any(p.startswith("__MACOSX") or p.startswith("._") for p in partes):
        return xmls

    nome_lower = nome_limpo.lower()
    if nome_lower.endswith(".xml"):
        rotulo = f"{origem_zip} -> {nome_limpo}" if origem_zip else nome_limpo
        xmls.append((rotulo, conteudo_bytes))
    elif nome_lower.endswith(".zip"):
        try:
            with zipfile.ZipFile(io.BytesIO(conteudo_bytes), "r") as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    dados_internos = zf.read(info.filename)
                    rotulo_zip = f"{origem_zip}/{nome_limpo}" if origem_zip else nome_limpo
                    xmls.extend(
                        _extrair_xmls_recursivo(info.filename, dados_internos, origem_zip=rotulo_zip)
                    )
        except zipfile.BadZipFile:
            raise ValueError(f"Arquivo ZIP inválido ou corrompido: '{nome_limpo}'")

    return xmls


def coletar_xmls_de_uploads(arquivos_enviados) -> list[tuple[str, bytes]]:
    """Consolida arquivos .xml e .zip enviados no uploader em [(nome_exibicao, bytes_xml)]."""
    xmls_coletados: list[tuple[str, bytes]] = []
    for arq in arquivos_enviados or []:
        if isinstance(arq, tuple) and len(arq) == 2:
            nome = str(arq[0])
            raw = arq[1]
            if hasattr(raw, "getvalue"):
                dados = raw.getvalue()
            elif hasattr(raw, "read"):
                dados = raw.read()
            else:
                dados = bytes(raw)
        else:
            nome = str(getattr(arq, "name", "arquivo.xml"))
            if hasattr(arq, "getvalue"):
                dados = arq.getvalue()
            elif hasattr(arq, "read"):
                dados = arq.read()
            else:
                dados = bytes(arq)
        xmls_coletados.extend(_extrair_xmls_recursivo(nome, bytes(dados)))
    return xmls_coletados


def importar_xmls_para_supabase(
    arquivos_xml,
    aliq_ibs_pct: float = 0.10,
    aliq_cbs_pct: float = 0.90,
    aliq_pis_ref_pct: float = 1.65,
    aliq_cofins_ref_pct: float = 7.60,
    regime_tributario: str = "Lucro Real (Não Cumulativo)",
) -> tuple[int, int]:
    inicializar_tabelas()
    ctx = obter_contexto_origem()
    usuario_atual = st.session_state.get("usuario_logado", "")

    aliq_ibs_ref = _d(aliq_ibs_pct, "0.10")
    aliq_cbs_ref = _d(aliq_cbs_pct, "0.90")
    aliq_pis_ref = _d(aliq_pis_ref_pct, "1.65")
    aliq_cofins_ref = _d(aliq_cofins_ref_pct, "7.60")
    metade_ibs_ref = _r4(aliq_ibs_ref / Decimal("2"))
    regras_ibscbs_ativas = carregar_regras_ibscbs(apenas_ativas=True)

    tol_totais = Decimal("0.02")

    conn = get_conn()
    docs_salvos = 0
    itens_salvos = 0
    chaves_importadas: list[str] = []
    arquivos_expandidos = coletar_xmls_de_uploads(arquivos_xml)
    if not arquivos_expandidos:
        raise ValueError("Nenhum arquivo .xml válido encontrado nos arquivos ou .zip enviados.")

    try:
        with conn.cursor() as cur:
            for nome_xml, conteudo in arquivos_expandidos:
                if not conteudo:
                    continue
                xml_sha256 = hashlib.sha256(conteudo).hexdigest()
                raiz = ET.fromstring(conteudo)
                chave = _texto_tag(raiz, "chNFe") or nome_xml
                chaves_importadas.append(chave)
                n_nf = _texto_tag(raiz, "nNF")
                uf = _texto_tag(raiz, "cUF")
                tp_nf = _texto_tag(raiz, "tpNF") or "1"
                id_dest = _texto_tag(raiz, "idDest")
                emitente = _texto_tag(raiz, "xNome")
                bloco_emit = _bloco_imposto(raiz, "emit")
                cnpj_emitente = re.sub(
                    r"\D", "", _texto_tag(bloco_emit, "CNPJ") or _texto_tag(bloco_emit, "CPF")
                )
                dh_emi = _texto_tag(raiz, "dhEmi") or _texto_tag(raiz, "dEmi")
                v_nf = _num_tag(raiz, "vNF", Decimal("0"))

                bloco_total = _bloco_imposto(raiz, "total") or raiz
                vprod_tot_xml = _primeiro_num_tag(bloco_total, ["vProd"], Decimal("-1"))
                vdesc_tot_xml = _primeiro_num_tag(bloco_total, ["vDesc"], Decimal("-1"))
                vfrete_tot_xml = _primeiro_num_tag(bloco_total, ["vFrete"], Decimal("-1"))
                vseg_tot_xml = _primeiro_num_tag(bloco_total, ["vSeg"], Decimal("-1"))
                voutro_tot_xml = _primeiro_num_tag(bloco_total, ["vOutro"], Decimal("-1"))
                vpis_tot_xml = _primeiro_num_tag(bloco_total, ["vPIS"], Decimal("-1"))
                vcofins_tot_xml = _primeiro_num_tag(bloco_total, ["vCOFINS"], Decimal("-1"))
                vibs_uf_tot_xml = _primeiro_num_tag(bloco_total, ["vIBSUF"], Decimal("-1"))
                vibs_mun_tot_xml = _primeiro_num_tag(bloco_total, ["vIBSMun"], Decimal("-1"))
                vibs_tot_xml = _primeiro_num_tag(bloco_total, ["vIBS", "vIBC"], Decimal("-1"))
                vcbs_tot_xml = _primeiro_num_tag(bloco_total, ["vCBS"], Decimal("-1"))

                cur.execute(
                    "SELECT * FROM gadfiscal_documentos WHERE usuario_dono = %s AND chave_nfe = %s",
                    (usuario_atual, chave),
                )
                doc_anterior = cur.fetchone()
                ja_existia = doc_anterior is not None
                acao_nfe = "REIMPORTAR_XML" if ja_existia else "IMPORTAR_XML"
                nova_versao = (int(doc_anterior.get("versao_importacao") or 1) + 1) if ja_existia else 1

                snap_antes = None
                if ja_existia and doc_anterior:
                    cur.execute(
                        "SELECT * FROM gadfiscal_itens WHERE usuario_dono = %s AND chave_nfe = %s ORDER BY id ASC",
                        (usuario_atual, chave),
                    )
                    itens_anteriores = [dict(r) for r in cur.fetchall()]
                    snap_antes = _montar_snapshot_nfe(dict(doc_anterior), itens_anteriores)

                dets = [
                    el for el in raiz.iter()
                    if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "det"
                ]

                tem_ibscbs_doc = False
                divergencia_doc = False
                motivos_doc: list[str] = []

                ibs_uf_total_doc = Decimal("0.00")
                ibs_mun_total_doc = Decimal("0.00")
                ibs_total_doc = Decimal("0.00")
                cbs_total_doc = Decimal("0.00")

                soma_vprod_itens = Decimal("0.00")
                soma_vdesc_itens = Decimal("0.00")
                soma_vfrete_itens = Decimal("0.00")
                soma_vseg_itens = Decimal("0.00")
                soma_voutro_itens = Decimal("0.00")
                soma_vpis_itens = Decimal("0.00")
                soma_vcofins_itens = Decimal("0.00")

                itens_novos_snap: list[dict] = []

                cur.execute(
                    "DELETE FROM gadfiscal_itens WHERE usuario_dono = %s AND chave_nfe = %s",
                    (usuario_atual, chave),
                )

                for det in dets:
                    n_item = det.attrib.get("nItem", "")
                    ncm = _texto_tag(det, "NCM")
                    cfop = _texto_tag(det, "CFOP")
                    xprod = _texto_tag(det, "xProd")
                    vprod = _num_tag(det, "vProd", Decimal("0"))
                    vdesc = _num_tag(det, "vDesc", Decimal("0"))
                    vfrete = _num_tag(det, "vFrete", Decimal("0"))
                    vseg = _num_tag(det, "vSeg", Decimal("0"))
                    voutro = _num_tag(det, "vOutro", Decimal("0"))
                    base_padrao_item = max(Decimal("0.00"), vprod - vdesc)

                    soma_vprod_itens = _r2(soma_vprod_itens + vprod)
                    soma_vdesc_itens = _r2(soma_vdesc_itens + vdesc)
                    soma_vfrete_itens = _r2(soma_vfrete_itens + vfrete)
                    soma_vseg_itens = _r2(soma_vseg_itens + vseg)
                    soma_voutro_itens = _r2(soma_voutro_itens + voutro)

                    bloco_pis = _bloco_imposto(det, "PIS")
                    cst_pis = _texto_tag(bloco_pis, "CST")
                    aliq_pis = _num_tag(bloco_pis, "pPIS", Decimal("0"))
                    valor_pis = _num_tag(bloco_pis, "vPIS", Decimal("0"))
                    vbc_pis = _num_tag(bloco_pis, "vBC", base_padrao_item)

                    bloco_cofins = _bloco_imposto(det, "COFINS")
                    cst_cofins = _texto_tag(bloco_cofins, "CST")
                    aliq_cofins = _num_tag(bloco_cofins, "pCOFINS", Decimal("0"))
                    valor_cofins = _num_tag(bloco_cofins, "vCOFINS", Decimal("0"))
                    vbc_cofins = _num_tag(bloco_cofins, "vBC", base_padrao_item)

                    soma_vpis_itens = _r2(soma_vpis_itens + valor_pis)
                    soma_vcofins_itens = _r2(soma_vcofins_itens + valor_cofins)

                    bloco_ibscbs_especifico = (
                        _bloco_imposto(det, "gIBSCBS")
                        or _bloco_imposto(det, "IBSCBS")
                    )
                    bloco_ibscbs = bloco_ibscbs_especifico or det

                    tags_ibscbs_reais = {
                        "gIBSCBS", "IBSCBS", "gIBSUF", "gIBSMun", "gCBS",
                        "vIBSUF", "vIBSMun", "vIBS", "vIBC", "vCBS",
                        "pIBSUF", "pIBSMun", "pIBS", "pIBC", "pCBS",
                        "cClassTrib", "vBCIBSCBS", "gTribRegular", "gTribCompraGov",
                    }
                    nomes_tags_det = {
                        (el.tag.split("}")[-1] if "}" in el.tag else el.tag)
                        for el in det.iter()
                    }
                    tem_tag_ibs = bool(
                        bloco_ibscbs_especifico is not None
                        or (nomes_tags_det & tags_ibscbs_reais)
                    )
                    if tem_tag_ibs:
                        tem_ibscbs_doc = True

                    if bloco_ibscbs_especifico is not None:
                        cst_ibscbs = _texto_tag(bloco_ibscbs_especifico, "CST")
                        cclass_trib = _texto_tag(bloco_ibscbs_especifico, "cClassTrib")
                    else:
                        cst_ibscbs = ""
                        cclass_trib = _texto_tag(det, "cClassTrib")

                    vbc_ibscbs_xml = _primeiro_num_tag(bloco_ibscbs, ["vBC"], Decimal("-1"))
                    base_ibscbs_item = vbc_ibscbs_xml if vbc_ibscbs_xml >= 0 else base_padrao_item

                    ibs_uf_xml = _primeiro_num_tag(bloco_ibscbs, ["vIBSUF"], Decimal("-1"))
                    ibs_mun_xml = _primeiro_num_tag(bloco_ibscbs, ["vIBSMun"], Decimal("-1"))
                    ibs_tot_item_xml = _primeiro_num_tag(bloco_ibscbs, ["vIBS", "vIBC"], Decimal("-1"))

                    aliq_ibs_uf_xml = _primeiro_num_tag(bloco_ibscbs, ["pIBSUF"], Decimal("-1"))
                    aliq_ibs_mun_xml = _primeiro_num_tag(bloco_ibscbs, ["pIBSMun"], Decimal("-1"))
                    aliq_ibs_xml = _primeiro_num_tag(bloco_ibscbs, ["pIBS", "pIBC"], Decimal("-1"))

                    cbs_xml = _primeiro_num_tag(bloco_ibscbs, ["vCBS"], Decimal("-1"))
                    aliq_cbs_xml = _primeiro_num_tag(bloco_ibscbs, ["pCBS"], Decimal("-1"))

                    divergente = False
                    motivos_item: list[str] = []

                    if not ncm or len(ncm) != 8:
                        divergente = True
                        motivos_item.append("NCM ausente ou fora do padrão de 8 dígitos")

                    div_pis, msgs_pis = _auditar_tributo_federal(
                        "PIS",
                        cst_pis,
                        cfop,
                        aliq_pis,
                        valor_pis,
                        vbc_pis,
                        aliq_pis_ref,
                        regime_tributario,
                        tp_nf=tp_nf,
                        id_dest=id_dest,
                    )
                    if div_pis:
                        divergente = True
                        motivos_item.extend(msgs_pis)

                    div_cofins, msgs_cofins = _auditar_tributo_federal(
                        "COFINS",
                        cst_cofins,
                        cfop,
                        aliq_cofins,
                        valor_cofins,
                        vbc_cofins,
                        aliq_cofins_ref,
                        regime_tributario,
                        tp_nf=tp_nf,
                        id_dest=id_dest,
                    )
                    if div_cofins:
                        divergente = True
                        motivos_item.extend(msgs_cofins)

                    regra_item = _resolver_regra_ibscbs(
                        regras_ibscbs_ativas,
                        cst_ibscbs,
                        cclass_trib,
                        ncm,
                        cfop,
                        regime_tributario,
                    )
                    cod_regra_aplicada = str(regra_item.get("codigo_regra") or "") if regra_item else ""

                    aliq_ibs_item_ref = aliq_ibs_ref
                    aliq_cbs_item_ref = aliq_cbs_ref
                    metade_ibs_item_ref = metade_ibs_ref
                    ref_uf_regra = Decimal("-1")
                    ref_mun_regra = Decimal("-1")

                    if regra_item:
                        r_ibs_tot = _d(regra_item.get("aliq_ibs_total_ref"), "-1")
                        r_ibs_uf = _d(regra_item.get("aliq_ibs_uf_ref"), "-1")
                        r_ibs_mun = _d(regra_item.get("aliq_ibs_mun_ref"), "-1")
                        r_cbs = _d(regra_item.get("aliq_cbs_ref"), "-1")
                        if r_ibs_tot >= 0:
                            aliq_ibs_item_ref = r_ibs_tot
                            metade_ibs_item_ref = _r4(r_ibs_tot / Decimal("2"))
                        if r_ibs_uf >= 0:
                            ref_uf_regra = r_ibs_uf
                        if r_ibs_mun >= 0:
                            ref_mun_regra = r_ibs_mun
                        if r_cbs >= 0:
                            aliq_cbs_item_ref = r_cbs

                    ibs_inf_estimado = (
                        ibs_tot_item_xml
                        if ibs_tot_item_xml >= 0
                        else (
                            _r2(max(Decimal("0.00"), ibs_uf_xml) + max(Decimal("0.00"), ibs_mun_xml))
                            if (ibs_uf_xml >= 0 or ibs_mun_xml >= 0)
                            else Decimal("0.00")
                        )
                    )
                    cbs_inf_estimado = cbs_xml if cbs_xml >= 0 else Decimal("0.00")

                    msgs_estrutura_ibs = _validar_estrutura_ibscbs_item(
                        tem_tag_ibs=tem_tag_ibs,
                        cst_ibscbs=cst_ibscbs,
                        cclass_trib=cclass_trib,
                        ncm=ncm,
                        cfop=cfop,
                        tp_nf=tp_nf,
                        id_dest=id_dest,
                        regime_tributario=regime_tributario,
                        base_ibscbs=base_ibscbs_item,
                        vprod_liq=base_padrao_item,
                        ibs_total_inf=ibs_inf_estimado,
                        cbs_inf=cbs_inf_estimado,
                        regra_matched=regra_item,
                    )
                    if msgs_estrutura_ibs:
                        divergente = True
                        motivos_item.extend(msgs_estrutura_ibs)

                    tem_detalhe_uf_mun = (ibs_uf_xml >= 0 or ibs_mun_xml >= 0 or aliq_ibs_uf_xml >= 0 or aliq_ibs_mun_xml >= 0)

                    if tem_detalhe_uf_mun:
                        ref_uf = (
                            ref_uf_regra
                            if ref_uf_regra >= 0
                            else (aliq_ibs_uf_xml if aliq_ibs_uf_xml >= 0 else metade_ibs_item_ref)
                        )
                        ref_mun = (
                            ref_mun_regra
                            if ref_mun_regra >= 0
                            else (aliq_ibs_mun_xml if aliq_ibs_mun_xml >= 0 else metade_ibs_item_ref)
                        )

                        div_uf, msgs_uf, ibs_uf_calc = _auditar_componente_ibscbs(
                            "IBS UF", ibs_uf_xml, aliq_ibs_uf_xml, base_ibscbs_item, ref_uf, cst_ibscbs, cclass_trib
                        )
                        div_mun, msgs_mun, ibs_mun_calc = _auditar_componente_ibscbs(
                            "IBS Mun", ibs_mun_xml, aliq_ibs_mun_xml, base_ibscbs_item, ref_mun, cst_ibscbs, cclass_trib
                        )
                        if div_uf:
                            divergente = True
                            motivos_item.extend(msgs_uf)
                        if div_mun:
                            divergente = True
                            motivos_item.extend(msgs_mun)

                        ibs_calc = _r2(ibs_uf_calc + ibs_mun_calc)
                        if ibs_tot_item_xml >= 0 and abs(_r2(ibs_tot_item_xml) - ibs_calc) > tol_totais:
                            divergente = True
                            motivos_item.append(
                                f"IBS item divergente: vIBS informado R$ {_r2(ibs_tot_item_xml):.2f} vs. "
                                f"IBS UF+Mun R$ {ibs_calc:.2f} (dif: R$ {_r2(_r2(ibs_tot_item_xml) - ibs_calc):+.2f})"
                            )
                    else:
                        div_ibs, msgs_ibs, ibs_calc = _auditar_componente_ibscbs(
                            "IBS/IBC", ibs_tot_item_xml, aliq_ibs_xml, base_ibscbs_item, aliq_ibs_item_ref, cst_ibscbs, cclass_trib
                        )
                        if div_ibs:
                            divergente = True
                            motivos_item.extend(msgs_ibs)
                        ibs_uf_calc = Decimal("0.00")
                        ibs_mun_calc = Decimal("0.00")

                    div_cbs, msgs_cbs, cbs_calc = _auditar_componente_ibscbs(
                        "CBS", cbs_xml, aliq_cbs_xml, base_ibscbs_item, aliq_cbs_item_ref, cst_ibscbs, cclass_trib
                    )
                    if div_cbs:
                        divergente = True
                        motivos_item.extend(msgs_cbs)

                    ibs_uf_total_doc = _r2(ibs_uf_total_doc + ibs_uf_calc)
                    ibs_mun_total_doc = _r2(ibs_mun_total_doc + ibs_mun_calc)
                    ibs_total_doc = _r2(ibs_total_doc + ibs_calc)
                    cbs_total_doc = _r2(cbs_total_doc + cbs_calc)

                    motivo_item = " | ".join(dict.fromkeys(motivos_item))
                    if divergente:
                        divergencia_doc = True
                        for m in dict.fromkeys(motivos_item):
                            if m not in motivos_doc:
                                motivos_doc.append(m)

                    cur.execute(
                        """
                        INSERT INTO gadfiscal_itens (
                            usuario_dono, cnpj_emitente,
                            chave_nfe, numero_nf, uf, n_item, ncm, cfop, descricao,
                            valor_item, cst_pis, aliq_pis, valor_pis,
                            cst_cofins, aliq_cofins, valor_cofins,
                            tem_ibscbs, cst_ibscbs, cclass_trib, vbc_ibscbs, regra_ibscbs_aplicada,
                            ibs_uf_calculado, ibs_mun_calculado,
                            ibs_calculado, cbs_calculado, divergente, motivo
                        ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                        """,
                        (
                            usuario_atual, cnpj_emitente,
                            chave, n_nf, uf, n_item, ncm, cfop, xprod,
                            _float_seguro(_r2(vprod)),
                            cst_pis, _float_seguro(_r4(aliq_pis)), _float_seguro(_r2(valor_pis)),
                            cst_cofins, _float_seguro(_r4(aliq_cofins)), _float_seguro(_r2(valor_cofins)),
                            tem_tag_ibs, cst_ibscbs, cclass_trib,
                            _float_seguro(_r2(base_ibscbs_item)), cod_regra_aplicada,
                            _float_seguro(ibs_uf_calc), _float_seguro(ibs_mun_calc),
                            _float_seguro(ibs_calc), _float_seguro(cbs_calc),
                            divergente, motivo_item,
                        ),
                    )
                    itens_salvos += 1
                    itens_novos_snap.append(
                        {
                            "n_item": str(n_item),
                            "ncm": str(ncm),
                            "cfop": str(cfop),
                            "descricao": str(xprod),
                            "valor_item": _float_seguro(_r2(vprod)),
                            "cst_pis": str(cst_pis),
                            "aliq_pis": _float_seguro(_r4(aliq_pis)),
                            "valor_pis": _float_seguro(_r2(valor_pis)),
                            "cst_cofins": str(cst_cofins),
                            "aliq_cofins": _float_seguro(_r4(aliq_cofins)),
                            "valor_cofins": _float_seguro(_r2(valor_cofins)),
                            "ibs_uf_calculado": _float_seguro(ibs_uf_calc),
                            "ibs_mun_calculado": _float_seguro(ibs_mun_calc),
                            "ibs_calculado": _float_seguro(ibs_calc),
                            "cbs_calculado": _float_seguro(cbs_calc),
                            "divergente": bool(divergente),
                            "motivo": str(motivo_item),
                        }
                    )

                ibs_xml_consolidado = (
                    vibs_tot_xml
                    if vibs_tot_xml >= 0
                    else (
                        _r2(max(Decimal("0.00"), vibs_uf_tot_xml) + max(Decimal("0.00"), vibs_mun_tot_xml))
                        if (vibs_uf_tot_xml >= 0 or vibs_mun_tot_xml >= 0)
                        else Decimal("-1")
                    )
                )

                conferencia_totais = {
                    "vProd_xml": _float_seguro(_r2(vprod_tot_xml)) if vprod_tot_xml >= 0 else None,
                    "vProd_itens": _float_seguro(soma_vprod_itens),
                    "vDesc_xml": _float_seguro(_r2(vdesc_tot_xml)) if vdesc_tot_xml >= 0 else None,
                    "vDesc_itens": _float_seguro(soma_vdesc_itens),
                    "vFrete_xml": _float_seguro(_r2(vfrete_tot_xml)) if vfrete_tot_xml >= 0 else None,
                    "vFrete_itens": _float_seguro(soma_vfrete_itens),
                    "vSeg_xml": _float_seguro(_r2(vseg_tot_xml)) if vseg_tot_xml >= 0 else None,
                    "vSeg_itens": _float_seguro(soma_vseg_itens),
                    "vOutro_xml": _float_seguro(_r2(voutro_tot_xml)) if voutro_tot_xml >= 0 else None,
                    "vOutro_itens": _float_seguro(soma_voutro_itens),
                    "vPIS_xml": _float_seguro(_r2(vpis_tot_xml)) if vpis_tot_xml >= 0 else None,
                    "vPIS_itens": _float_seguro(soma_vpis_itens),
                    "vCOFINS_xml": _float_seguro(_r2(vcofins_tot_xml)) if vcofins_tot_xml >= 0 else None,
                    "vCOFINS_itens": _float_seguro(soma_vcofins_itens),
                    "vIBSUF_xml": _float_seguro(_r2(vibs_uf_tot_xml)) if vibs_uf_tot_xml >= 0 else None,
                    "vIBSUF_itens": _float_seguro(ibs_uf_total_doc),
                    "vIBSMun_xml": _float_seguro(_r2(vibs_mun_tot_xml)) if vibs_mun_tot_xml >= 0 else None,
                    "vIBSMun_itens": _float_seguro(ibs_mun_total_doc),
                    "vIBS_xml": _float_seguro(_r2(ibs_xml_consolidado)) if ibs_xml_consolidado >= 0 else None,
                    "vIBS_itens_calc": _float_seguro(ibs_total_doc),
                    "vCBS_xml": _float_seguro(_r2(vcbs_tot_xml)) if vcbs_tot_xml >= 0 else None,
                    "vCBS_itens_calc": _float_seguro(cbs_total_doc),
                }

                if vprod_tot_xml >= 0:
                    d_vprod = _r2(_r2(vprod_tot_xml) - soma_vprod_itens)
                    if abs(d_vprod) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vProd): informado R$ {_r2(vprod_tot_xml):.2f} vs. soma dos itens R$ {soma_vprod_itens:.2f} (dif: R$ {d_vprod:+.2f})"
                        )
                if vdesc_tot_xml >= 0:
                    d_vdesc = _r2(_r2(vdesc_tot_xml) - soma_vdesc_itens)
                    if abs(d_vdesc) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vDesc): informado R$ {_r2(vdesc_tot_xml):.2f} vs. soma dos itens R$ {soma_vdesc_itens:.2f} (dif: R$ {d_vdesc:+.2f})"
                        )
                if vfrete_tot_xml >= 0 and soma_vfrete_itens > 0:
                    d_vfrete = _r2(_r2(vfrete_tot_xml) - soma_vfrete_itens)
                    if abs(d_vfrete) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vFrete): informado R$ {_r2(vfrete_tot_xml):.2f} vs. soma dos itens R$ {soma_vfrete_itens:.2f} (dif: R$ {d_vfrete:+.2f})"
                        )
                if vseg_tot_xml >= 0 and soma_vseg_itens > 0:
                    d_vseg = _r2(_r2(vseg_tot_xml) - soma_vseg_itens)
                    if abs(d_vseg) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vSeg): informado R$ {_r2(vseg_tot_xml):.2f} vs. soma dos itens R$ {soma_vseg_itens:.2f} (dif: R$ {d_vseg:+.2f})"
                        )
                if voutro_tot_xml >= 0 and soma_voutro_itens > 0:
                    d_voutro = _r2(_r2(voutro_tot_xml) - soma_voutro_itens)
                    if abs(d_voutro) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vOutro): informado R$ {_r2(voutro_tot_xml):.2f} vs. soma dos itens R$ {soma_voutro_itens:.2f} (dif: R$ {d_voutro:+.2f})"
                        )
                if vpis_tot_xml >= 0:
                    d_vpis = _r2(_r2(vpis_tot_xml) - soma_vpis_itens)
                    if abs(d_vpis) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vPIS): informado R$ {_r2(vpis_tot_xml):.2f} vs. soma dos itens R$ {soma_vpis_itens:.2f} (dif: R$ {d_vpis:+.2f})"
                        )
                if vcofins_tot_xml >= 0:
                    d_vcof = _r2(_r2(vcofins_tot_xml) - soma_vcofins_itens)
                    if abs(d_vcof) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vCOFINS): informado R$ {_r2(vcofins_tot_xml):.2f} vs. soma dos itens R$ {soma_vcofins_itens:.2f} (dif: R$ {d_vcof:+.2f})"
                        )
                if vibs_uf_tot_xml >= 0:
                    d_ibs_uf = _r2(_r2(vibs_uf_tot_xml) - ibs_uf_total_doc)
                    if abs(d_ibs_uf) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vIBSUF): informado R$ {_r2(vibs_uf_tot_xml):.2f} vs. itens IBS UF R$ {ibs_uf_total_doc:.2f} (dif: R$ {d_ibs_uf:+.2f})"
                        )
                if vibs_mun_tot_xml >= 0:
                    d_ibs_mun = _r2(_r2(vibs_mun_tot_xml) - ibs_mun_total_doc)
                    if abs(d_ibs_mun) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vIBSMun): informado R$ {_r2(vibs_mun_tot_xml):.2f} vs. itens IBS Mun R$ {ibs_mun_total_doc:.2f} (dif: R$ {d_ibs_mun:+.2f})"
                        )
                if ibs_xml_consolidado >= 0:
                    d_ibs = _r2(_r2(ibs_xml_consolidado) - ibs_total_doc)
                    if abs(d_ibs) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vIBS): informado R$ {_r2(ibs_xml_consolidado):.2f} vs. itens IBS R$ {ibs_total_doc:.2f} (dif: R$ {d_ibs:+.2f})"
                        )
                if vcbs_tot_xml >= 0:
                    d_cbs = _r2(_r2(vcbs_tot_xml) - cbs_total_doc)
                    if abs(d_cbs) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vCBS): informado R$ {_r2(vcbs_tot_xml):.2f} vs. itens CBS R$ {cbs_total_doc:.2f} (dif: R$ {d_cbs:+.2f})"
                        )

                motivo_doc_str = " | ".join(dict.fromkeys(motivos_doc))

                cur.execute(
                    """
                    INSERT INTO gadfiscal_documentos (
                        usuario_dono, cnpj_emitente,
                        chave_nfe, numero_nf, uf, emitente, data_emissao, valor_nf,
                        ibs_uf_total, ibs_mun_total, ibs_total, cbs_total,
                        possui_ibscbs, divergencia_real, motivo_divergencia,
                        xml_sha256, versao_importacao, importado_por, maquina_origem, ip_origem
                    ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    ON CONFLICT (usuario_dono, chave_nfe) DO UPDATE SET
                        cnpj_emitente = EXCLUDED.cnpj_emitente,
                        numero_nf = EXCLUDED.numero_nf,
                        uf = EXCLUDED.uf,
                        emitente = EXCLUDED.emitente,
                        data_emissao = EXCLUDED.data_emissao,
                        valor_nf = EXCLUDED.valor_nf,
                        ibs_uf_total = EXCLUDED.ibs_uf_total,
                        ibs_mun_total = EXCLUDED.ibs_mun_total,
                        ibs_total = EXCLUDED.ibs_total,
                        cbs_total = EXCLUDED.cbs_total,
                        possui_ibscbs = EXCLUDED.possui_ibscbs,
                        divergencia_real = EXCLUDED.divergencia_real,
                        motivo_divergencia = EXCLUDED.motivo_divergencia,
                        xml_sha256 = EXCLUDED.xml_sha256,
                        versao_importacao = EXCLUDED.versao_importacao,
                        importado_por = EXCLUDED.importado_por,
                        maquina_origem = EXCLUDED.maquina_origem,
                        ip_origem = EXCLUDED.ip_origem
                    """,
                    (
                        usuario_atual, cnpj_emitente,
                        chave, n_nf, uf, emitente, dh_emi, _float_seguro(_r2(v_nf)),
                        _float_seguro(ibs_uf_total_doc), _float_seguro(ibs_mun_total_doc),
                        _float_seguro(ibs_total_doc), _float_seguro(cbs_total_doc),
                        tem_ibscbs_doc, divergencia_doc, motivo_doc_str,
                        xml_sha256, nova_versao, usuario_atual, ctx["nome_maquina"], ctx["ip_cliente"],
                    ),
                )
                docs_salvos += 1

                snap_depois = _montar_snapshot_nfe(
                    {
                        "chave_nfe": chave,
                        "numero_nf": n_nf,
                        "uf": uf,
                        "emitente": emitente,
                        "data_emissao": dh_emi,
                        "valor_nf": _float_seguro(_r2(v_nf)),
                        "ibs_uf_total": _float_seguro(ibs_uf_total_doc),
                        "ibs_mun_total": _float_seguro(ibs_mun_total_doc),
                        "ibs_total": _float_seguro(ibs_total_doc),
                        "cbs_total": _float_seguro(cbs_total_doc),
                        "possui_ibscbs": tem_ibscbs_doc,
                        "divergencia_real": divergencia_doc,
                        "motivo_divergencia": motivo_doc_str,
                        "xml_sha256": xml_sha256,
                        "versao_importacao": nova_versao,
                        "importado_por": usuario_atual,
                        "maquina_origem": ctx["nome_maquina"],
                        "ip_origem": ctx["ip_cliente"],
                    },
                    itens_novos_snap,
                )
                if snap_depois is not None:
                    snap_depois["regime_tributario"] = regime_tributario
                    snap_depois["aliquotas_referencia"] = {
                        "ibs_pct": _float_seguro(_r4(aliq_ibs_ref)),
                        "cbs_pct": _float_seguro(_r4(aliq_cbs_ref)),
                        "pis_pct": _float_seguro(_r4(aliq_pis_ref)),
                        "cofins_pct": _float_seguro(_r4(aliq_cofins_ref)),
                    }
                    snap_depois["conferencia_totais"] = conferencia_totais

                if ja_existia and snap_antes and snap_depois:
                    diff_forense = _comparar_snapshots_nfe(snap_antes, snap_depois)
                    hash_ant = str(snap_antes.get("xml_sha256") or "")
                    status_hash = (
                        "SHA256 IDENTICO"
                        if hash_ant == xml_sha256
                        else f"SHA256 ALTERADO ({hash_ant[:10]}... -> {xml_sha256[:10]}...)"
                    )
                    resumo_diff = (
                        f"Itens alterados: {diff_forense['qtd_itens_alterados']}, "
                        f"adicionados: {diff_forense['qtd_itens_adicionados']}, "
                        f"removidos: {diff_forense['qtd_itens_removidos']}"
                    )
                    detalhe_log = (
                        f"Versão v{nova_versao} • Regime: {regime_tributario} • Arquivo '{nome_xml}' • "
                        f"{status_hash} • {len(dets)} item(ns) • Diff: {resumo_diff}"
                    )
                    payload_depois = {
                        "snapshot": snap_depois,
                        "diff_forense": diff_forense,
                    }
                else:
                    detalhe_log = (
                        f"Versão v1 • Regime: {regime_tributario} • Arquivo '{nome_xml}' • "
                        f"SHA256: {xml_sha256[:12]}... • {len(dets)} item(ns) • Valor NF: {_r2(v_nf):.2f} • "
                        f"IBS: {ibs_total_doc:.2f} (UF {ibs_uf_total_doc:.2f} / Mun {ibs_mun_total_doc:.2f}) • "
                        f"CBS: {cbs_total_doc:.2f} • Divergência: {'SIM' if divergencia_doc else 'NÃO'}"
                    )
                    payload_depois = snap_depois

                registrar_auditoria_sistema(
                    acao=acao_nfe,
                    chave_nfe=chave,
                    numero_nf=n_nf,
                    detalhes=detalhe_log,
                    antes_dado=snap_antes,
                    depois_dado=payload_depois,
                    cur_existente=cur,
                )

            recalcular_totais_por_nfe(cur, chaves_importadas, usuario_dono=usuario_atual)
        conn.commit()
    finally:
        conn.close()
    return docs_salvos, itens_salvos


def _ao_mudar_menu():
    _registrar_atividade_sessao()
    escolha = st.session_state.get("select_menu_gadfiscal", "Auditoria Fiscal")
    st.session_state.menu_aberto = escolha in (
        "Menu GADFISCAL • Usuários",
        "Auditoria do Sistema",
    )


def _ao_mudar_regime_importacao():
    _registrar_atividade_sessao()
    regime_sel = st.session_state.get("sb_regime_importacao", "Lucro Real (Não Cumulativo)")
    params_reg = REGIMES_TRIBUTARIOS.get(regime_sel, {"pis": Decimal("1.65"), "cofins": Decimal("7.60")})
    st.session_state["num_ref_pis"] = float(params_reg["pis"])
    st.session_state["num_ref_cofins"] = float(params_reg["cofins"])


# ---------------------------------------------------------------------------
# Execução principal
# ---------------------------------------------------------------------------
exigir_login()

if "tick_dados" not in st.session_state:
    st.session_state.tick_dados = 0
if "ultima_atualizacao" not in st.session_state:
    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
if "menu_aberto" not in st.session_state:
    st.session_state.menu_aberto = False
if "select_menu_gadfiscal" not in st.session_state:
    st.session_state["select_menu_gadfiscal"] = "Auditoria Fiscal"

perfil_atual = st.session_state.get("perfil_logado", "")
pode_gerenciar_usuarios = tem_permissao(perfil_atual, "gerenciar_usuarios")
pode_excluir_notas = tem_permissao(perfil_atual, "excluir_notas")
pode_limpar_base = tem_permissao(perfil_atual, "limpar_base")
pode_ajustar_aliquotas = tem_permissao(perfil_atual, "ajustar_aliquotas")
pode_auditoria_sistema = tem_permissao(perfil_atual, "auditoria_sistema")

opcao_menu_atual = (
    st.session_state.get("select_menu_gadfiscal", "Auditoria Fiscal")
    if st.session_state.get("autenticado")
    else "Auditoria Fiscal"
)
visualizando_auditoria_sys = opcao_menu_atual == "Auditoria do Sistema"

escopo_usuario_sel = (
    st.session_state.get("escopo_workspace_master", "MEU")
    if pode_auditoria_sistema
    else "MEU"
)

db_url = get_database_url()
try:
    inicializar_tabelas()
    docs_df, itens_df, usuarios_df, auditoria_sys_df = carregar_dados(
        db_url,
        st.session_state.get("usuario_logado", ""),
        perfil_atual,
        st.session_state.tick_dados,
        incluir_auditoria_sys=(visualizando_auditoria_sys and pode_auditoria_sistema),
        escopo_usuario=escopo_usuario_sel,
    )
    status_banco = "PostgreSQL (Supabase)"
except Exception as exc:
    st.error(f"Erro ao carregar dados do Supabase: {exc}")
    docs_df = pd.DataFrame()
    itens_df = pd.DataFrame()
    usuarios_df = pd.DataFrame()
    auditoria_sys_df = pd.DataFrame()
    status_banco = "Conexão pendente"

ctx_sessao = obter_contexto_origem()

col_logo, col_menu_sel, col_timeout_sel, col_dica = st.columns([2, 3.2, 2.5, 4.3], vertical_alignment="center")
with col_logo:
    st.markdown('<div class="btn-logo-gadfiscal">', unsafe_allow_html=True)
    if st.button("🛡️ GADFISCAL", key="btn_logo_gadfiscal"):
        _registrar_atividade_sessao()
        st.session_state.menu_aberto = not st.session_state.menu_aberto
        if st.session_state.menu_aberto and st.session_state["select_menu_gadfiscal"] == "Auditoria Fiscal":
            st.session_state["select_menu_gadfiscal"] = "Menu GADFISCAL • Usuários"
        elif not st.session_state.menu_aberto:
            st.session_state["select_menu_gadfiscal"] = "Auditoria Fiscal"
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

with col_menu_sel:
    opcao_menu = st.selectbox(
        "Menu GADFISCAL",
        ["Auditoria Fiscal", "Menu GADFISCAL • Usuários", "Auditoria do Sistema"],
        key="select_menu_gadfiscal",
        on_change=_ao_mudar_menu,
        label_visibility="collapsed",
    )

with col_timeout_sel:
    opcoes_inatividade = {
        "⏱️ Inatividade: 5 min": 300,
        "⏱️ Inatividade: 15 min": 900,
        "⏱️ Inatividade: 30 min": 1800,
        "⏱️ Inatividade: 60 min": 3600,
    }
    rotulos_inatividade = list(opcoes_inatividade.keys())
    limite_atual_seg = int(st.session_state.get("limite_inatividade_seg") or 900)
    idx_padrao = 1
    for idx_opt, (_, seg_opt) in enumerate(opcoes_inatividade.items()):
        if seg_opt == limite_atual_seg:
            idx_padrao = idx_opt
            break
    rotulo_inativ_sel = st.selectbox(
        "Tempo de inatividade",
        options=rotulos_inatividade,
        index=idx_padrao,
        key="sb_limite_inatividade",
        label_visibility="collapsed",
    )
    novo_limite_seg = opcoes_inatividade[rotulo_inativ_sel]
    if novo_limite_seg != limite_atual_seg:
        st.session_state.limite_inatividade_seg = novo_limite_seg
        _registrar_atividade_sessao()

with col_dica:
    st.markdown(
        '<div class="dica-menu-topo">Selecione <strong>Menu GADFISCAL • Usuários</strong> ou <strong>Auditoria do Sistema</strong></div>',
        unsafe_allow_html=True,
    )

if opcao_menu == "Menu GADFISCAL • Usuários":
    with st.sidebar:
        st.markdown("### 🛡️ Menu GADFISCAL")
        st.caption(
            f"Usuário: **{st.session_state.usuario_logado}** • Perfil: **{perfil_atual}**"
        )
        st.caption(
            f"Máquina: **{ctx_sessao['nome_maquina']}** • IP: **{ctx_sessao['ip_cliente']}**"
        )
        st.caption(
            f"Auto-logout inatividade: **{int(st.session_state.limite_inatividade_seg // 60)} min**"
        )
        st.success(f"Conectado: {status_banco}")
        st.markdown("#### Cadastro de Usuários")
        if not pode_gerenciar_usuarios:
            st.warning("Apenas perfil MASTER pode cadastrar usuários.")
            render_guia_permissoes()
        else:
            with st.form("form_sidebar_usuario", clear_on_submit=True):
                u_novo = st.text_input("Usuário")
                s_novo = st.text_input("Senha inicial", type="password")
                p_novo = st.selectbox("Perfil", ["OPERADOR", "AUDITOR", "MASTER"])
                salvar_u = st.form_submit_button("Cadastrar usuário")
            render_guia_permissoes(p_novo)
            if salvar_u:
                _registrar_atividade_sessao()
                if not u_novo.strip() or not s_novo.strip():
                    st.error("Informe usuário e senha.")
                else:
                    try:
                        salvar_usuario_supabase(u_novo, s_novo, p_novo)
                        st.cache_data.clear()
                        st.session_state.tick_dados += 1
                        st.success(f"Usuário '{u_novo.strip()}' salvo.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Erro ao salvar usuário: {exc}")

        if st.button("Sair do sistema", key="btn_sair_sidebar"):
            _saida_limpa_manual()
            st.rerun()

if opcao_menu == "Menu GADFISCAL • Usuários":
    with st.expander("👥 Gerenciar e Cadastrar Usuários (Menu GADFISCAL)", expanded=True):
        if not pode_gerenciar_usuarios:
            st.warning("Apenas perfil MASTER pode cadastrar usuários.")
            render_guia_permissoes()
        else:
            with st.form("form_topo_usuario", clear_on_submit=True):
                c1, c2, c3 = st.columns([2, 2, 1])
                with c1:
                    u_top = st.text_input("Novo usuário", key="u_top")
                with c2:
                    s_top = st.text_input("Senha inicial", type="password", key="s_top")
                with c3:
                    p_top = st.selectbox("Perfil", ["OPERADOR", "AUDITOR", "MASTER"], key="p_top")
                env_top = st.form_submit_button("Salvar usuário", type="primary")

            render_guia_permissoes(p_top)

            if env_top:
                _registrar_atividade_sessao()
                if not u_top.strip() or not s_top.strip():
                    st.error("Informe usuário e senha.")
                else:
                    try:
                        salvar_usuario_supabase(u_top, s_top, p_top)
                        st.cache_data.clear()
                        st.session_state.tick_dados += 1
                        st.success(f"Usuário '{u_top.strip()}' salvo com sucesso.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Erro ao salvar usuário: {exc}")

        if not usuarios_df.empty:
            st.dataframe(usuarios_df, width="stretch", hide_index=True)

col_banner, col_acoes = st.columns([8, 4], gap="medium")

with col_banner:
    st.markdown(
        f"""
        <div class="hero-banner">
            <div class="hero-badges">
                <span class="badge-azul">REFORMA TRIBUTÁRIA • IBS / CBS</span>
                <span class="badge-master">USUÁRIO {perfil_atual or 'MASTER'}</span>
                <span class="badge-azul">CFOP x CST • REGIMES • TOTAIS NF-E</span>
            </div>
            <h1 class="hero-titulo">Auditoria Fiscal NF-e</h1>
            <p class="hero-meta">
                Usuário: <strong>{st.session_state.usuario_logado}</strong> • Máquina: <strong>{ctx_sessao['nome_maquina']}</strong> • IP: <strong>{ctx_sessao['ip_cliente']}</strong> • Sessão: <strong>{int(st.session_state.limite_inatividade_seg // 60)} min</strong> • Última atualização: <strong>{st.session_state.ultima_atualizacao}</strong>
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

with col_acoes:
    if st.button("🔄 Atualizar dados", type="primary", key="btn_atualizar_topo"):
        _registrar_atividade_sessao()
        st.cache_data.clear()
        st.session_state.tick_dados += 1
        st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
        st.rerun()

    excel_bytes = gerar_excel_gadfiscal(
        docs_df,
        itens_df,
        auditoria_sys_df if pode_auditoria_sistema else None,
    )
    st.download_button(
        label="📊 Exportar planilha (.xlsx)",
        data=excel_bytes,
        file_name=f"gadfiscal_auditoria_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="btn_exportar_topo",
        width="stretch",
        on_click=_registrar_atividade_sessao,
    )

    if st.button("🚪 Sair do sistema", key="btn_sair_topo"):
        _saida_limpa_manual()
        st.rerun()

if opcao_menu == "Auditoria do Sistema":
    st.markdown("### 🛡️ Auditoria do Sistema — Rastreabilidade Forense Imutável (Antes / Depois)")
    st.caption(
        "Registros somente-inserção (INSERT) com bloqueio de UPDATE/DELETE no banco e snapshot JSON completo de alterações/exclusões."
    )
    if not pode_auditoria_sistema:
        st.error(
            f"Acesso negado: o perfil **{perfil_atual}** não tem permissão para acessar a Auditoria do Sistema. "
            "Apenas o usuário **MASTER** pode visualizar e auditar as manipulações do sistema."
        )
    elif not auditoria_sys_df.empty:
        c_aud1, c_aud2 = st.columns([1, 1], gap="medium")
        acoes_disp = sorted(
            [str(a).strip() for a in auditoria_sys_df["acao"].dropna().unique() if str(a).strip()]
        )
        with c_aud1:
            acoes_sel = st.multiselect(
                "Filtrar por ação no sistema",
                options=acoes_disp,
                placeholder="Ex.: IMPORTAR_XML, REIMPORTAR_XML, EXCLUIR_NOTA...",
                key="aud_acao_sel",
                on_change=_registrar_atividade_sessao,
            )
        with c_aud2:
            busca_aud = st.text_input(
                "Buscar por usuário, NF-e, chave, IP, SHA256 ou máquina",
                placeholder="Ex.: master, 299050, 192.168..., DESKTOP...",
                key="aud_busca_txt",
                on_change=_registrar_atividade_sessao,
            ).strip().lower()

        df_aud_filt = auditoria_sys_df.copy()
        if acoes_sel and "acao" in df_aud_filt.columns:
            df_aud_filt = df_aud_filt[df_aud_filt["acao"].astype(str).isin(acoes_sel)]
        if busca_aud:
            masc_aud = pd.Series(False, index=df_aud_filt.index)
            for col_a in df_aud_filt.columns:
                masc_aud = masc_aud | df_aud_filt[col_a].astype(str).str.lower().str.contains(busca_aud, na=False)
            df_aud_filt = df_aud_filt[masc_aud]

        cols_aud = [
            c for c in [
                "id", "registrado_em", "usuario", "perfil", "acao",
                "numero_nf", "chave_nfe", "ip_cliente", "nome_maquina",
                "sistema_operacional", "navegador", "detalhes",
                "antes_json", "depois_json",
            ] if c in df_aud_filt.columns
        ]
        st.dataframe(df_aud_filt[cols_aud], width="stretch", hide_index=True)

        if not df_aud_filt.empty:
            st.markdown("#### 🔍 Inspetor de Snapshot Forense (Antes / Depois por Evento)")
            opcoes_ev = {}
            for _, ev in df_aud_filt.iterrows():
                ev_id = ev.get("id")
                rot = (
                    f"#{ev_id} • {ev.get('registrado_em')} • {ev.get('acao')} • "
                    f"NF {ev.get('numero_nf') or 'N/A'} • Usuário: {ev.get('usuario')}"
                )
                opcoes_ev[rot] = ev
            ev_sel_rot = st.selectbox(
                "Selecione um evento para inspecionar o diff e os JSONs antes/depois",
                options=list(opcoes_ev.keys()),
                key="sb_inspetor_forense",
                on_change=_registrar_atividade_sessao,
            )
            ev_row = opcoes_ev[ev_sel_rot]
            antes_raw = ev_row.get("antes_json")
            depois_raw = ev_row.get("depois_json")

            if isinstance(depois_raw, dict) and "diff_forense" in depois_raw:
                st.markdown("**Resumo do Diff Item a Item (Reimportação):**")
                st.json(depois_raw["diff_forense"])

            c_snap1, c_snap2 = st.columns(2, gap="medium")
            with c_snap1:
                st.markdown("**Antes (`antes_json`):**")
                st.json(antes_raw if antes_raw is not None else {})
            with c_snap2:
                st.markdown("**Depois (`depois_json`):**")
                st.json(depois_raw if depois_raw is not None else {})
    else:
        st.info("Nenhum registro de manipulação encontrado na auditoria do sistema ainda.")
    st.stop()

total_docs = len(docs_df) if not docs_df.empty else 0
total_itens = len(itens_df) if not itens_df.empty else 0

if not docs_df.empty and "valor_nf" in docs_df.columns:
    valor_nf_total = sum((_r2(x) for x in docs_df["valor_nf"]), Decimal("0.00"))
else:
    valor_nf_total = Decimal("0.00")

if not itens_df.empty and ("ibs_calculado" in itens_df.columns or "cbs_calculado" in itens_df.columns):
    ibs_soma = sum((_r2(x) for x in itens_df.get("ibs_calculado", [])), Decimal("0.00"))
    cbs_soma = sum((_r2(x) for x in itens_df.get("cbs_calculado", [])), Decimal("0.00"))
    total_ibscbs_val = _r2(ibs_soma + cbs_soma)
else:
    ibs_soma = Decimal("0.00")
    cbs_soma = Decimal("0.00")
    total_ibscbs_val = Decimal("0.00")

if not docs_df.empty and "divergencia_real" in docs_df.columns:
    qtd_div_reais = int(docs_df["divergencia_real"].fillna(False).astype(bool).sum())
else:
    qtd_div_reais = 0

if not itens_df.empty and "divergente" in itens_df.columns:
    qtd_itens_div_total = int(itens_df["divergente"].fillna(False).astype(bool).sum())
else:
    qtd_itens_div_total = 0

div_kpi_texto = (
    f"{qtd_div_reais:,} ({qtd_itens_div_total:,} it.)".replace(",", ".")
    if qtd_itens_div_total > 0
    else f"{qtd_div_reais:,}".replace(",", ".")
)

tem_divergencia_alerta = (qtd_div_reais > 0) or (qtd_itens_div_total > 0)
classe_card_div = "kpi-card kpi-card-div-alerta" if tem_divergencia_alerta else "kpi-card"
classe_val_div = "kpi-value kpi-val-div-alerta" if tem_divergencia_alerta else "kpi-value"

kpis = [
    (
        "📄 Documentos",
        f"{total_docs:,}".replace(",", "."),
        "kpi-card kpi-card-docs",
        "kpi-value kpi-val-docs",
    ),
    (
        "📦 Itens",
        f"{total_itens:,}".replace(",", "."),
        "kpi-card kpi-card-itens",
        "kpi-value kpi-val-itens",
    ),
    (
        "💰 Valor NF",
        formatar_moeda(valor_nf_total),
        "kpi-card kpi-card-valor",
        "kpi-value kpi-val-valor",
    ),
    (
        "🧾 IBS + CBS Calc.",
        formatar_moeda(total_ibscbs_val),
        "kpi-card kpi-card-ibs",
        "kpi-value kpi-val-ibs",
    ),
    (
        "⚠️ Divergências Reais",
        div_kpi_texto,
        classe_card_div,
        classe_val_div,
    ),
]

c_ws1, c_ws2 = st.columns([2, 2], gap="medium")
with c_ws1:
    if pode_auditoria_sistema and not usuarios_df.empty:
        opcoes_ws = {
            "🔒 Meu Espaço de Análise": "MEU",
            "🌐 Todos os Usuários (Consolidado)": "TODOS",
        }
        for u_nome in usuarios_df["usuario"].dropna().tolist():
            if u_nome != st.session_state.get("usuario_logado", ""):
                opcoes_ws[f"👤 Espaço de: {u_nome}"] = u_nome
        rot_ws_atual = next(
            (k for k, v in opcoes_ws.items() if v == escopo_usuario_sel),
            "🔒 Meu Espaço de Análise",
        )
        rot_ws_novo = st.selectbox(
            "Escopo de visualização (Workspace)",
            options=list(opcoes_ws.keys()),
            index=list(opcoes_ws.keys()).index(rot_ws_atual),
            key="sb_ws_master",
        )
        if opcoes_ws[rot_ws_novo] != escopo_usuario_sel:
            st.session_state["escopo_workspace_master"] = opcoes_ws[rot_ws_novo]
            st.rerun()
    else:
        st.info(
            f"🔒 Espaço isolado do usuário **{st.session_state.get('usuario_logado', '')}** — "
            "suas análises de empresas e NF-es não sofrem interferência de outros usuários."
        )

with c_ws2:
    empresas_disp = []
    if not docs_df.empty and "emitente" in docs_df.columns:
        empresas_disp = sorted(
            [str(e).strip() for e in docs_df["emitente"].dropna().unique() if str(e).strip()]
        )
    empresas_sel = st.multiselect(
        "🏢 Filtrar Empresa / Emitente em análise",
        options=empresas_disp,
        placeholder="Todas as empresas importadas no seu espaço...",
        key="ms_empresas_ativas",
        on_change=_registrar_atividade_sessao,
    )
    if empresas_sel and not docs_df.empty:
        docs_df = docs_df[docs_df["emitente"].astype(str).isin(empresas_sel)].copy()
        if not itens_df.empty and "chave_nfe" in itens_df.columns:
            chaves_emp = set(docs_df["chave_nfe"].astype(str))
            itens_df = itens_df[itens_df["chave_nfe"].astype(str).isin(chaves_emp)].copy()

kpi_cols = st.columns(5, gap="small")
for col, (rotulo, valor_str, card_cls, val_cls) in zip(kpi_cols, kpis):
    with col:
        st.markdown(
            f"""
            <div class="{card_cls}">
                <div class="kpi-label">{rotulo}</div>
                <div class="{val_cls}">{valor_str}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

st.markdown("<br>", unsafe_allow_html=True)

aba_div, aba_cruz, aba_itens, aba_uf, aba_regras, aba_importar, aba_excluir = st.tabs(
    [
        "⚠️ Divergências Reais",
        "📊 Cruzamento Contábil (CNPJ/Período)",
        "🧾 Itens (PIS/COFINS/IBS/CBS)",
        "🗺️ Totais por UF",
        "📌 Regras e Exportação",
        "📂 Importar XMLs",
        "🗑️ Excluir Importados",
    ]
)


def _colunas_sem_vazias(df: pd.DataFrame, colunas_desejadas: list[str], obrigatorias: set[str] | None = None) -> list[str]:
    obrigatorias = obrigatorias or set()
    cols_validas: list[str] = []
    for c in colunas_desejadas:
        if c not in df.columns:
            continue
        if c in obrigatorias:
            cols_validas.append(c)
            continue
        serie_txt = df[c].fillna("").astype(str).str.strip()
        serie_sem_vazio = serie_txt[~serie_txt.str.lower().isin({"", "none", "nan", "nat"})]
        if not serie_sem_vazio.empty:
            cols_validas.append(c)
    return cols_validas


def render_filtros_e_tabela(
    df_base: pd.DataFrame,
    titulo: str,
    prefixo: str,
    colunas_exibicao: list[str] | None = None,
    colunas_obrigatorias: set[str] | None = None,
    ocultar_colunas_vazias: bool = False,
) -> pd.DataFrame:
    st.markdown(f"### {titulo}")
    c_uf, c_busca = st.columns([1, 1], gap="medium")

    ufs_disponiveis = []
    if not df_base.empty and "uf" in df_base.columns:
        ufs_disponiveis = sorted(
            [str(u).strip() for u in df_base["uf"].dropna().unique() if str(u).strip()]
        )

    with c_uf:
        ufs_sel = st.multiselect(
            "Filtrar por UF",
            options=ufs_disponiveis,
            placeholder="Escolha uma ou mais UFs...",
            key=f"{prefixo}_uf",
            on_change=_registrar_atividade_sessao,
        )

    with c_busca:
        termo = st.text_input(
            "Buscar por documento, item, NCM, CFOP, CST ou produto",
            placeholder="Ex.: 5101, CST 01, 23099010 ou descrição...",
            key=f"{prefixo}_busca",
            on_change=_registrar_atividade_sessao,
        ).strip().lower()

    df_filtrado = df_base.copy() if not df_base.empty else pd.DataFrame()
    if not df_filtrado.empty:
        if ufs_sel and "uf" in df_filtrado.columns:
            df_filtrado = df_filtrado[df_filtrado["uf"].astype(str).isin(ufs_sel)]
        if termo:
            mascara = pd.Series(False, index=df_filtrado.index)
            for col_name in df_filtrado.columns:
                mascara = mascara | df_filtrado[col_name].astype(str).str.lower().str.contains(termo, na=False)
            df_filtrado = df_filtrado[mascara]

    if df_filtrado.empty:
        st.info("Nenhum registro encontrado para os critérios selecionados.")
    else:
        if colunas_exibicao:
            cols_alvo = [c for c in colunas_exibicao if c in df_filtrado.columns]
        else:
            cols_alvo = list(df_filtrado.columns)
        if ocultar_colunas_vazias:
            cols_alvo = _colunas_sem_vazias(df_filtrado, cols_alvo, obrigatorias=colunas_obrigatorias)
        st.dataframe(df_filtrado[cols_alvo] if cols_alvo else df_filtrado, width="stretch", hide_index=True)
    return df_filtrado


with aba_div:
    df_div = (
        docs_df[docs_df["divergencia_real"].fillna(False).astype(bool)].copy()
        if (not docs_df.empty and "divergencia_real" in docs_df.columns)
        else pd.DataFrame()
    )

    if not df_div.empty:
        campos_div = df_div.get("motivo_divergencia", pd.Series("", index=df_div.index)).apply(
            separar_motivos_em_campos
        )
        campos_div_df = pd.DataFrame(list(campos_div), index=df_div.index)
        df_div = pd.concat([df_div, campos_div_df], axis=1)
        df_div["motivos_resumo"] = [
            " | ".join(
                _normalizar_lista_motivos(
                    [r.get("motivo_cst", ""), r.get("motivo_ncm", ""), r.get("motivo_pis", ""), r.get("motivo_cofins", ""), r.get("motivo_ibscbs", "")]
                )
            )
            or str(r.get("motivo_divergencia") or "").strip()
            for _, r in df_div.iterrows()
        ]

    cols_docs_div_essenciais = [
        "numero_nf", "uf", "emitente", "cnpj_emitente", "data_emissao",
        "valor_nf", "ibs_total", "cbs_total", "motivos_resumo",
    ]
    df_div_filt = render_filtros_e_tabela(
        df_div,
        "Divergências Reais (Documentos)",
        "div",
        colunas_exibicao=cols_docs_div_essenciais,
        colunas_obrigatorias={"numero_nf", "emitente", "valor_nf", "motivos_resumo"},
        ocultar_colunas_vazias=True,
    )

    if not df_div_filt.empty:
        with st.expander(f"📄 Detalhe por Documento ({len(df_div_filt)} nota(s))", expanded=False):
            for _, d_row in df_div_filt.iterrows():
                nf_txt = str(d_row.get("numero_nf") or "S/N")
                emit_txt = str(d_row.get("emitente") or "")
                chave_txt = str(d_row.get("chave_nfe") or "")
                mot_doc_txt = " • ".join(
                    _normalizar_lista_motivos(str(d_row.get("motivo_divergencia") or "").split("|"))
                )
                _render_card_motivo_campo(
                    f"NF {nf_txt} • {emit_txt} • Chave {chave_txt}",
                    mot_doc_txt if mot_doc_txt else "Divergência sinalizada no documento sem descrição detalhada.",
                    "Sem divergência no documento",
                )

    st.markdown("### 🔎 Itens com Divergência (Resumo por Campo e Valores)")
    df_itens_div = (
        itens_df[itens_df["divergente"].fillna(False).astype(bool)].copy()
        if (not itens_df.empty and "divergente" in itens_df.columns)
        else pd.DataFrame()
    )

    if not df_itens_div.empty:
        campos_itens = df_itens_div.get("motivo", pd.Series("", index=df_itens_div.index)).apply(
            separar_motivos_em_campos
        )
        campos_itens_df = pd.DataFrame(list(campos_itens), index=df_itens_div.index)
        df_itens_div = pd.concat([df_itens_div, campos_itens_df], axis=1)

        def _unir_motivos_unicos(serie_col: pd.Series) -> str:
            itens_unicos: list[str] = []
            for val in serie_col.dropna().astype(str):
                for pedaco in val.split(" • "):
                    if pedaco.strip():
                        itens_unicos.append(pedaco.strip())
            return " • ".join(_normalizar_lista_motivos(itens_unicos))

        txt_cst = _unir_motivos_unicos(df_itens_div["motivo_cst"])
        txt_ncm = _unir_motivos_unicos(df_itens_div["motivo_ncm"])
        txt_pis = _unir_motivos_unicos(df_itens_div["motivo_pis"])
        txt_cof = _unir_motivos_unicos(df_itens_div["motivo_cofins"])
        txt_ibs = _unir_motivos_unicos(df_itens_div["motivo_ibscbs"])

        m_cst, m_ncm, m_pis, m_cof, m_ibs = st.columns(5, gap="small")
        with m_cst:
            _render_card_motivo_campo("CST / CFOP", txt_cst, "Sem divergência")
        with m_ncm:
            _render_card_motivo_campo("NCM", txt_ncm, "Sem divergência")
        with m_pis:
            _render_card_motivo_campo("PIS", txt_pis, "Sem divergência")
        with m_cof:
            _render_card_motivo_campo("COFINS", txt_cof, "Sem divergência")
        with m_ibs:
            _render_card_motivo_campo("IBS / CBS / TOTAIS", txt_ibs, "Sem divergência")

        cols_itens_div_unificada = [
            "numero_nf", "uf", "n_item", "ncm", "cfop", "descricao",
            "valor_item", "cst_pis", "valor_pis", "cst_cofins", "valor_cofins",
            "ibs_calculado", "cbs_calculado",
            "motivo_cst", "motivo_ncm", "motivo_pis", "motivo_cofins", "motivo_ibscbs",
        ]
        cols_itens_div_ativas = _colunas_sem_vazias(
            df_itens_div,
            cols_itens_div_unificada,
            obrigatorias={"numero_nf", "n_item", "cfop", "descricao", "valor_item"},
        )
        st.dataframe(df_itens_div[cols_itens_div_ativas], width="stretch", hide_index=True)

        with st.expander("📐 Conferência detalhada de alíquotas e IBS UF/Mun por item", expanded=False):
            cols_aliq = _colunas_sem_vazias(
                df_itens_div,
                [
                    "numero_nf", "n_item", "descricao",
                    "aliq_pis", "aliq_cofins", "cst_ibscbs", "cclass_trib",
                    "ibs_uf_calculado", "ibs_mun_calculado", "ibs_calculado", "cbs_calculado",
                ],
                obrigatorias={"numero_nf", "n_item", "descricao"},
            )
            st.dataframe(df_itens_div[cols_aliq], width="stretch", hide_index=True)
    else:
        st.info("Nenhum item divergente encontrado.")

with aba_itens:
    if not itens_df.empty:
        df_itens_exib = itens_df.copy()
        df_itens_exib["ibs_plus_cbs_item"] = [
            _float_seguro(_r2(_d(a) + _d(b)))
            for a, b in zip(
                df_itens_exib.get("ibs_calculado", [0] * len(df_itens_exib)),
                df_itens_exib.get("cbs_calculado", [0] * len(df_itens_exib)),
            )
        ]

        agrup_nfe = (
            df_itens_exib.groupby("chave_nfe", dropna=False)
            .agg(
                qtd_itens_nfe=("n_item", "count"),
                ibs_uf_nota=("ibs_uf_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_mun_nota=("ibs_mun_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_total_nota=("ibs_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                cbs_total_nota=("cbs_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            )
            .reset_index()
        )
        agrup_nfe["ibs_plus_cbs_nota"] = [
            _float_seguro(_r2(_d(a) + _d(b)))
            for a, b in zip(agrup_nfe["ibs_total_nota"], agrup_nfe["cbs_total_nota"])
        ]

        df_itens_exib = df_itens_exib.merge(agrup_nfe, on="chave_nfe", how="left")

        ordem_cols = [
            c for c in [
                "numero_nf", "uf", "n_item", "ncm", "cfop", "descricao", "valor_item",
                "cst_pis", "aliq_pis", "valor_pis",
                "cst_cofins", "aliq_cofins", "valor_cofins",
                "cst_ibscbs", "cclass_trib", "vbc_ibscbs", "regra_ibscbs_aplicada",
                "ibs_uf_calculado", "ibs_mun_calculado", "ibs_calculado", "cbs_calculado", "ibs_plus_cbs_item",
                "qtd_itens_nfe", "ibs_uf_nota", "ibs_mun_nota", "ibs_total_nota", "cbs_total_nota", "ibs_plus_cbs_nota",
                "divergente", "motivo", "chave_nfe",
            ] if c in df_itens_exib.columns
        ]
        df_itens_exib = df_itens_exib[ordem_cols]
    else:
        df_itens_exib = pd.DataFrame()
        agrup_nfe = pd.DataFrame()

    render_filtros_e_tabela(
        df_itens_exib,
        "Itens Importados — CFOP, PIS/COFINS e Cálculo IBS/CBS por Item e por NF-e",
        "itens_det",
    )

    st.markdown("### 🧾 Resumo de IBS e CBS Consolidado por NF-e (Soma dos Itens da Mesma Nota)")
    if not df_itens_exib.empty and not agrup_nfe.empty:
        resumo_nfe_exib = (
            df_itens_exib[["chave_nfe", "numero_nf", "uf"]]
            .drop_duplicates(subset=["chave_nfe"])
            .merge(agrup_nfe, on="chave_nfe", how="inner")
        )
        st.dataframe(resumo_nfe_exib, width="stretch", hide_index=True)
    else:
        st.info("Nenhum item importado para consolidar por NF-e.")

with aba_uf:
    st.markdown("### Totais por UF")
    if not docs_df.empty and "uf" in docs_df.columns:
        resumo_uf = (
            docs_df.assign(
                valor_nf_num=docs_df["valor_nf"].apply(lambda x: _float_seguro(_r2(x))),
                ibs_uf_num=docs_df.get("ibs_uf_total", 0).apply(lambda x: _float_seguro(_r2(x))),
                ibs_mun_num=docs_df.get("ibs_mun_total", 0).apply(lambda x: _float_seguro(_r2(x))),
                ibs_num=docs_df.get("ibs_total", 0).apply(lambda x: _float_seguro(_r2(x))),
                cbs_num=docs_df.get("cbs_total", 0).apply(lambda x: _float_seguro(_r2(x))),
            )
            .groupby("uf", dropna=False)
            .agg(
                documentos=("id", "count"),
                valor_nf=("valor_nf_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_uf_total=("ibs_uf_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_mun_total=("ibs_mun_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_total=("ibs_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                cbs_total=("cbs_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                divergencias=("divergencia_real", lambda s: int(s.fillna(False).astype(bool).sum())),
            )
            .reset_index()
        )
        st.dataframe(resumo_uf, width="stretch", hide_index=True)
    else:
        st.info("Nenhum registro encontrado para os critérios selecionados.")

with aba_cruz:
    st.markdown("### 📊 Cruzamento Contábil — CNPJ × Competência (`AAAA-MM`) × Tributos Atuais vs. IBS/CBS")
    st.caption(
        "Visão executiva para escritórios contábeis: consolida emissão por CNPJ/competência, compara PIS/COFINS com IBS/CBS, "
        "detecta variações bruscas de alíquota efetiva mês a mês e ranqueia exceções para ajuste no ERP do cliente."
    )
    cruz_cnpj_comp_df, painel_excecoes_df, cruz_ncm_df = montar_cruzamento_cnpj_periodo(docs_df, itens_df)

    st.markdown("#### 1. Consolidado por CNPJ Emitente e Competência (Mês a Mês)")
    if not cruz_cnpj_comp_df.empty:
        st.dataframe(cruz_cnpj_comp_df, width="stretch", hide_index=True)
    else:
        st.info("Importe XMLs de NF-e para gerar o cruzamento consolidado por CNPJ e competência.")

    st.markdown("#### 2. Painel de Exceções Prioritárias (O que cobrar ajuste do cliente)")
    if not painel_excecoes_df.empty:
        st.dataframe(painel_excecoes_df, width="stretch", hide_index=True)
    else:
        st.success("Nenhuma exceção fiscal pendente nos documentos filtrados.")

    st.markdown("#### 3. Cruzamento por NCM × CFOP × `CST` / `cClassTrib`")
    if not cruz_ncm_df.empty:
        st.dataframe(cruz_ncm_df, width="stretch", hide_index=True)
    else:
        st.info("Sem itens disponíveis para consolidar por NCM e classificação tributária.")

with aba_regras:
    st.markdown("### Regras e Exportação")
    regras_ibscbs_df = pd.DataFrame(carregar_regras_ibscbs(apenas_ativas=False))
    st.markdown(
        f"""
        * **IBS / CBS Calculado:** Soma atual de **IBS ({formatar_moeda(ibs_soma)})** + **CBS ({formatar_moeda(cbs_soma)})** = **{formatar_moeda(total_ibscbs_val)}**.
        * **Precisão Decimal (`ROUND_HALF_UP`):** Todos os cálculos de tributos, bases e conferência de totais usam aritmética decimal exata em vez de `float` binário.
        * **Validação Estruturada IBS/CBS:** Cruza `CST`, `cClassTrib`, `NCM`, `CFOP`, regime tributário, `vBC` e regras cadastradas no banco (`gadfiscal_regras_ibscbs`).
        * **Conferência de Totais e Diferenças:** Compara `<total>` (`vProd`, `vDesc`, `vFrete`, `vSeg`, `vOutro`, `vPIS`, `vCOFINS`, `vIBSUF`, `vIBSMun`, `vIBS`, `vCBS`) contra a soma dos itens exibindo a diferença exata em centavos.
        * **Integridade, Permissões e Auditoria:** `xml_sha256`, `versao_importacao`, senhas PBKDF2-HMAC-SHA256, perfis (`MASTER`, `AUDITOR`, `OPERADOR`), auditoria imutável com diff JSON e timeout por inatividade (**{int(st.session_state.limite_inatividade_seg // 60)} min**).
        """
    )
    st.download_button(
        label="📊 Baixar planilha completa multi-abas (.xlsx)",
        data=gerar_excel_gadfiscal(
            docs_df,
            itens_df,
            auditoria_sys_df if pode_auditoria_sistema else None,
            regras_df=regras_ibscbs_df if not regras_ibscbs_df.empty else None,
        ),
        file_name=f"gadfiscal_completo_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="btn_exportar_aba",
        on_click=_registrar_atividade_sessao,
    )

    st.markdown("---")
    st.markdown("### ⚙️ Regras Configuráveis de Validação IBS / CBS (`cClassTrib` • `CST` • `NCM` • `CFOP`)")
    if not regras_ibscbs_df.empty:
        st.dataframe(regras_ibscbs_df, width="stretch", hide_index=True)
    else:
        st.info("Nenhuma regra específica cadastrada ainda. O motor utiliza as alíquotas de referência da importação.")

    if pode_ajustar_aliquotas:
        with st.form("form_nova_regra_ibscbs", clear_on_submit=True):
            st.markdown("#### Cadastrar ou Atualizar Regra IBS/CBS")
            c1, c2, c3 = st.columns(3)
            with c1:
                cod_regra = st.text_input("Código da Regra *", placeholder="Ex: CESTA_BASICA_01")
                cst_regra = st.text_input("CST IBS/CBS (opcional)", placeholder="Ex: 000, 200, 410")
                ncm_regra = st.text_input("Prefixo NCM (opcional)", placeholder="Ex: 1006 ou 04012010")
            with c2:
                desc_regra = st.text_input("Descrição *", placeholder="Ex: Alíquota zero cesta básica")
                cclass_regra = st.text_input("cClassTrib (opcional)", placeholder="Ex: 200001")
                cfop_regra = st.text_input("Prefixo CFOP (opcional)", placeholder="Ex: 5102 ou 5910")
            with c3:
                trat_regra = st.selectbox(
                    "Tratamento Fiscal",
                    ["TRIBUTADO", "REDUZIDA", "ISENTO", "IMUNE", "DIFERIDO", "SUSPENSO", "SEM_INCIDENCIA"],
                )
                regime_regra = st.selectbox(
                    "Regime Alvo",
                    ["TODOS", "Lucro Real", "Lucro Presumido", "Simples Nacional"],
                )
                exige_dest_regra = st.checkbox("Exige destaque/grupo IBS-CBS no XML", value=True)

            a1, a2, a3, a4 = st.columns(4)
            with a1:
                aliq_ibs_uf_r = st.number_input("Ref. IBS UF (% | -1 = padrão)", value=-1.0, step=0.05)
            with a2:
                aliq_ibs_mun_r = st.number_input("Ref. IBS Mun (% | -1 = padrão)", value=-1.0, step=0.05)
            with a3:
                aliq_ibs_tot_r = st.number_input("Ref. IBS Total (% | -1 = padrão)", value=-1.0, step=0.05)
            with a4:
                aliq_cbs_r = st.number_input("Ref. CBS (% | -1 = padrão)", value=-1.0, step=0.05)

            obs_regra = st.text_input("Base legal / Nota Técnica / Observação")
            salvar_regra = st.form_submit_button("💾 Salvar Regra IBS/CBS", type="primary")

            if salvar_regra:
                if not cod_regra.strip() or not desc_regra.strip():
                    st.error("Informe ao menos Código da Regra e Descrição.")
                else:
                    conn_r = get_conn()
                    try:
                        with conn_r.cursor() as cur_r:
                            cur_r.execute(
                                """
                                INSERT INTO gadfiscal_regras_ibscbs (
                                    codigo_regra, descricao, cst_ibscbs, cclass_trib,
                                    ncm_prefixo, cfop_prefixo, regime_alvo, tratamento,
                                    exige_destaque, aliq_ibs_uf_ref, aliq_ibs_mun_ref,
                                    aliq_ibs_total_ref, aliq_cbs_ref, observacao_fiscal,
                                    ativo, atualizado_por, atualizado_em
                                ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,TRUE,%s,CURRENT_TIMESTAMP)
                                ON CONFLICT (codigo_regra) DO UPDATE SET
                                    descricao = EXCLUDED.descricao,
                                    cst_ibscbs = EXCLUDED.cst_ibscbs,
                                    cclass_trib = EXCLUDED.cclass_trib,
                                    ncm_prefixo = EXCLUDED.ncm_prefixo,
                                    cfop_prefixo = EXCLUDED.cfop_prefixo,
                                    regime_alvo = EXCLUDED.regime_alvo,
                                    tratamento = EXCLUDED.tratamento,
                                    exige_destaque = EXCLUDED.exige_destaque,
                                    aliq_ibs_uf_ref = EXCLUDED.aliq_ibs_uf_ref,
                                    aliq_ibs_mun_ref = EXCLUDED.aliq_ibs_mun_ref,
                                    aliq_ibs_total_ref = EXCLUDED.aliq_ibs_total_ref,
                                    aliq_cbs_ref = EXCLUDED.aliq_cbs_ref,
                                    observacao_fiscal = EXCLUDED.observacao_fiscal,
                                    ativo = TRUE,
                                    atualizado_por = EXCLUDED.atualizado_por,
                                    atualizado_em = CURRENT_TIMESTAMP
                                """,
                                (
                                    cod_regra.strip().upper(),
                                    desc_regra.strip(),
                                    cst_regra.strip(),
                                    cclass_regra.strip(),
                                    re.sub(r"\D", "", ncm_regra),
                                    re.sub(r"\D", "", cfop_regra),
                                    regime_regra,
                                    trat_regra,
                                    exige_dest_regra,
                                    aliq_ibs_uf_r,
                                    aliq_ibs_mun_r,
                                    aliq_ibs_tot_r,
                                    aliq_cbs_r,
                                    obs_regra.strip(),
                                    st.session_state.get("usuario_logado", ""),
                                ),
                            )
                            registrar_auditoria_sistema(
                                acao="SALVAR_REGRA_IBSCBS",
                                detalhes=f"Regra {cod_regra.strip().upper()} ({trat_regra}) salva/atualizada.",
                                cur_existente=cur_r,
                            )
                        conn_r.commit()
                        st.success(f"Regra '{cod_regra.strip().upper()}' salva com sucesso.")
                        st.rerun()
                    except Exception as exc_r:
                        conn_r.rollback()
                        st.error(f"Erro ao salvar regra: {exc_r}")
                    finally:
                        conn_r.close()

        if not regras_ibscbs_df.empty and "codigo_regra" in regras_ibscbs_df.columns:
            st.markdown("#### Ativar / Desativar Regra Existente")
            col_r1, col_r2, col_r3 = st.columns([2, 1, 1])
            with col_r1:
                regra_alvo_sel = st.selectbox(
                    "Selecione a regra",
                    options=regras_ibscbs_df["codigo_regra"].astype(str).tolist(),
                    key="sb_regra_toggle",
                )
            with col_r2:
                if st.button("✅ Ativar Regra", key="btn_ativar_regra"):
                    conn_t = get_conn()
                    try:
                        with conn_t.cursor() as cur_t:
                            cur_t.execute(
                                "UPDATE gadfiscal_regras_ibscbs SET ativo = TRUE, atualizado_por = %s, atualizado_em = CURRENT_TIMESTAMP WHERE codigo_regra = %s",
                                (st.session_state.get("usuario_logado", ""), regra_alvo_sel),
                            )
                            registrar_auditoria_sistema(
                                acao="ATIVAR_REGRA_IBSCBS",
                                detalhes=f"Regra {regra_alvo_sel} ativada.",
                                cur_existente=cur_t,
                            )
                        conn_t.commit()
                        st.rerun()
                    finally:
                        conn_t.close()
            with col_r3:
                if st.button("⛔ Desativar Regra", key="btn_desativar_regra"):
                    conn_t = get_conn()
                    try:
                        with conn_t.cursor() as cur_t:
                            cur_t.execute(
                                "UPDATE gadfiscal_regras_ibscbs SET ativo = FALSE, atualizado_por = %s, atualizado_em = CURRENT_TIMESTAMP WHERE codigo_regra = %s",
                                (st.session_state.get("usuario_logado", ""), regra_alvo_sel),
                            )
                            registrar_auditoria_sistema(
                                acao="DESATIVAR_REGRA_IBSCBS",
                                detalhes=f"Regra {regra_alvo_sel} desativada.",
                                cur_existente=cur_t,
                            )
                        conn_t.commit()
                        st.rerun()
                    finally:
                        conn_t.close()

with aba_importar:
    st.markdown("### Importar XMLs")
    regime_sel = st.selectbox(
        "Regime Tributário de Referência",
        options=list(REGIMES_TRIBUTARIOS.keys()),
        key="sb_regime_importacao",
        on_change=_ao_mudar_regime_importacao,
    )
    if "num_ref_pis" not in st.session_state:
        st.session_state["num_ref_pis"] = float(REGIMES_TRIBUTARIOS[regime_sel]["pis"])
    if "num_ref_cofins" not in st.session_state:
        st.session_state["num_ref_cofins"] = float(REGIMES_TRIBUTARIOS[regime_sel]["cofins"])

    if not pode_ajustar_aliquotas:
        st.caption(
            f"Perfil **{perfil_atual}**: alíquotas de referência bloqueadas para edição manual (apenas `MASTER` e `AUDITOR` podem alterar)."
        )
    p_ibs, p_cbs, p_pis, p_cof = st.columns(4)
    with p_ibs:
        aliq_ibs_inp = st.number_input(
            "Alíquota IBS (%)",
            min_value=0.0,
            max_value=50.0,
            value=0.10,
            step=0.05,
            disabled=not pode_ajustar_aliquotas,
            on_change=_registrar_atividade_sessao,
        )
    with p_cbs:
        aliq_cbs_inp = st.number_input(
            "Alíquota CBS (%)",
            min_value=0.0,
            max_value=50.0,
            value=0.90,
            step=0.05,
            disabled=not pode_ajustar_aliquotas,
            on_change=_registrar_atividade_sessao,
        )
    with p_pis:
        aliq_pis_inp = st.number_input(
            "Ref. PIS (%)",
            min_value=0.0,
            max_value=20.0,
            key="num_ref_pis",
            step=0.05,
            disabled=not pode_ajustar_aliquotas,
            on_change=_registrar_atividade_sessao,
        )
    with p_cof:
        aliq_cof_inp = st.number_input(
            "Ref. COFINS (%)",
            min_value=0.0,
            max_value=30.0,
            key="num_ref_cofins",
            step=0.05,
            disabled=not pode_ajustar_aliquotas,
            on_change=_registrar_atividade_sessao,
        )

    arquivos = st.file_uploader(
        "Selecione um ou mais arquivos XML ou ZIP de NF-e",
        type=["xml", "zip"],
        accept_multiple_files=True,
        on_change=_registrar_atividade_sessao,
    )
    if arquivos and st.button("Processar e salvar XMLs / ZIPs no Supabase", type="primary"):
        _registrar_atividade_sessao()
        pis_padrao_regime = float(REGIMES_TRIBUTARIOS.get(regime_sel, {}).get("pis", Decimal("1.65")))
        cof_padrao_regime = float(REGIMES_TRIBUTARIOS.get(regime_sel, {}).get("cofins", Decimal("7.60")))
        try:
            n_docs, n_itens = importar_xmls_para_supabase(
                arquivos,
                aliq_ibs_pct=float(aliq_ibs_inp if pode_ajustar_aliquotas else 0.10),
                aliq_cbs_pct=float(aliq_cbs_inp if pode_ajustar_aliquotas else 0.90),
                aliq_pis_ref_pct=float(aliq_pis_inp if pode_ajustar_aliquotas else pis_padrao_regime),
                aliq_cofins_ref_pct=float(aliq_cof_inp if pode_ajustar_aliquotas else cof_padrao_regime),
                regime_tributario=regime_sel,
            )
            st.cache_data.clear()
            st.session_state.tick_dados += 1
            st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
            st.success(f"Importação concluída: {n_docs} documento(s) e {n_itens} item(ns) salvos.")
            st.rerun()
        except Exception as exc:
            st.error(f"Erro ao importar XMLs: {exc}")

with aba_excluir:
    st.markdown("### Excluir Notas Importadas e Limpar Meu Espaço de Análise")
    usuario_ws_ativo = (
        st.session_state.get("usuario_logado", "")
        if escopo_usuario_sel in ("MEU", "TODOS")
        else escopo_usuario_sel
    )
    bloqueado_escopo_todos = escopo_usuario_sel == "TODOS"
    if bloqueado_escopo_todos:
        st.warning(
            "Selecione um usuário específico no seletor de Workspace acima (ou 'Meu Espaço de Análise') "
            "antes de excluir notas ou limpar a base."
        )

    if docs_df.empty:
        st.info("Não há documentos importados no espaço selecionado no momento.")
    else:
        opcoes_docs = {}
        for _, row in docs_df.iterrows():
            chave = str(row.get("chave_nfe", "") or "")
            num_nf = str(row.get("numero_nf", "") or "S/N")
            emit = str(row.get("emitente", "") or "")
            dono_row = str(row.get("usuario_dono", "") or "")
            val_fmt = formatar_moeda(row.get("valor_nf", 0))
            rotulo = f"NF {num_nf} • {emit} • {val_fmt} • [{dono_row}] • Chave: {chave}"
            opcoes_docs[rotulo] = chave

        selecionados_rotulos = st.multiselect(
            "Selecione uma ou mais notas para excluir (os itens dessas notas também serão removidos)",
            options=list(opcoes_docs.keys()),
            key="ms_excluir_notas",
            disabled=bloqueado_escopo_todos,
            on_change=_registrar_atividade_sessao,
        )

        col_exc1, col_exc2 = st.columns([2, 2], gap="medium")
        with col_exc1:
            if st.button(
                "🗑️ Excluir notas selecionadas e seus itens",
                type="primary",
                disabled=bloqueado_escopo_todos or (not selecionados_rotulos),
            ):
                _registrar_atividade_sessao()
                chaves_alvo = [opcoes_docs[r] for r in selecionados_rotulos]
                try:
                    d_rem, i_rem = excluir_documentos_e_itens(
                        chaves_alvo, usuario_alvo=usuario_ws_ativo
                    )
                    st.cache_data.clear()
                    st.session_state.tick_dados += 1
                    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
                    st.success(f"Excluídos {d_rem} documento(s) e {i_rem} item(ns) vinculados.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Erro ao excluir notas: {exc}")

        with col_exc2:
            confirmar_limpar_tudo = st.checkbox(
                f"Confirmar limpeza total dos documentos e itens de '{usuario_ws_ativo}'",
                key="chk_limpar_tudo",
                disabled=bloqueado_escopo_todos,
                on_change=_registrar_atividade_sessao,
            )
            if st.button(
                "🧹 Limpar espaço importado",
                disabled=bloqueado_escopo_todos or (not confirmar_limpar_tudo),
            ):
                _registrar_atividade_sessao()
                try:
                    d_rem, i_rem = limpar_toda_base_importada(usuario_alvo=usuario_ws_ativo)
                    st.cache_data.clear()
                    st.session_state.tick_dados += 1
                    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
                    st.success(f"Espaço limpo: {d_rem} documento(s) e {i_rem} item(ns) removidos.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Erro ao limpar base: {exc}")

        st.dataframe(docs_df, width="stretch", hide_index=True)
