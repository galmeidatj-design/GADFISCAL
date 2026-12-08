import html as _html
import hashlib
import importlib.util
import inspect
import io
import os
import re
from datetime import datetime, timezone
from decimal import Decimal
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st
from sqlalchemy import (
    Boolean,
    Column,
    DateTime,
    Float,
    ForeignKey,
    Integer,
    String,
    Text,
    UniqueConstraint,
    create_engine,
    or_,
    text as _sa_text,
)
from sqlalchemy.orm import declarative_base, defer, sessionmaker


def _importar_modulo_flexivel(candidatos: List[str]):
    ultimo_erro: Optional[Exception] = None
    for nome_mod in candidatos:
        try:
            return __import__(nome_mod, fromlist=["*"])
        except ModuleNotFoundError as exc:
            ultimo_erro = exc
            continue
    if ultimo_erro is not None:
        raise ultimo_erro
    raise ModuleNotFoundError(", ".join(candidatos))


_mod_auditoria_interna = _importar_modulo_flexivel(
    ["auditoria_interna_empresa_2", "auditoria_interna_empresa"]
)
construir_resumo_executivo_clientes = _mod_auditoria_interna.construir_resumo_executivo_clientes
formatar_diff_permissoes = _mod_auditoria_interna.formatar_diff_permissoes
renderizar_painel_auditoria_por_empresa = _mod_auditoria_interna.renderizar_painel_auditoria_por_empresa
usuario_tem_permissao_acao = _mod_auditoria_interna.usuario_tem_permissao_acao
verificar_duplicidade_sped_ou_1100 = _mod_auditoria_interna.verificar_duplicidade_sped_ou_1100

_mod_escritorios = _importar_modulo_flexivel(["escritorios_2", "escritorios"])
criar_modelo_escritorio = _mod_escritorios.criar_modelo_escritorio
garantir_estrutura_escritorios = _mod_escritorios.garantir_estrutura_escritorios
inicializar_escritorio_padrao = _mod_escritorios.inicializar_escritorio_padrao
obter_contexto_escritorio = _mod_escritorios.obter_contexto_escritorio
renderizar_aba_escritorios_e_equipe = _mod_escritorios.renderizar_aba_escritorios_e_equipe
validar_escritorio_ativo = _mod_escritorios.validar_escritorio_ativo

_mod_passaportes = _importar_modulo_flexivel(["passaportes_2", "passaportes"])
_garantir_colunas_passaporte = _mod_passaportes._garantir_colunas_passaporte
criar_modelos_passaporte = _mod_passaportes.criar_modelos_passaporte
hash_credencial_passaporte = _mod_passaportes.hash_credencial_passaporte
renderizar_aba_passaportes_mensalidades = _mod_passaportes.renderizar_aba_passaportes_mensalidades
renderizar_fluxo_acesso_cliente = _mod_passaportes.renderizar_fluxo_acesso_cliente
renderizar_secao_troca_senha_cliente = _mod_passaportes.renderizar_secao_troca_senha_cliente
verificar_passaporte_cliente = _mod_passaportes.verificar_passaporte_cliente

_mod_portal_cliente = _importar_modulo_flexivel(
    ["portal_cliente_melhorias_4", "portal_cliente_melhorias_3", "portal_cliente_melhorias"]
)
obter_abas_visiveis_cliente = _mod_portal_cliente.obter_abas_visiveis_cliente
renderizar_resumo_rapido_cliente = _mod_portal_cliente.renderizar_resumo_rapido_cliente
renderizar_reset_senha_funcionario_gestor = _mod_portal_cliente.renderizar_reset_senha_funcionario_gestor
resumir_diagnostico_xmls = _mod_portal_cliente.resumir_diagnostico_xmls

_mod_usuarios_cliente = _importar_modulo_flexivel(
    ["usuarios_cliente_3", "usuarios_cliente_2", "usuarios_cliente"]
)
_garantir_tabela_usuario_cliente = _mod_usuarios_cliente._garantir_tabela_usuario_cliente
autenticar_usuario_vinculado = _mod_usuarios_cliente.autenticar_usuario_vinculado
criar_modelo_usuario_cliente = _mod_usuarios_cliente.criar_modelo_usuario_cliente
obter_limite_usuarios_cnpj = _mod_usuarios_cliente.obter_limite_usuarios_cnpj
renderizar_aba_usuarios_empresa = _mod_usuarios_cliente.renderizar_aba_usuarios_empresa
sincronizar_gestor_inicial_cnpj = _mod_usuarios_cliente.sincronizar_gestor_inicial_cnpj

_mod_auditoria_ibs_cbs = _importar_modulo_flexivel(
    ["auditoria_ibs_cbs_48h_2_2", "auditoria_ibs_cbs_48h_2", "auditoria_ibs_cbs_48h"]
)
TABELA_CLASS_TRIB_PADRAO = _mod_auditoria_ibs_cbs.TABELA_CLASS_TRIB_PADRAO
ZERO = _mod_auditoria_ibs_cbs.ZERO
auditar_lote_ou_escritorio = _mod_auditoria_ibs_cbs.auditar_lote_ou_escritorio
avaliar_classificacao_item_ibs_cbs = _mod_auditoria_ibs_cbs.avaliar_classificacao_item_ibs_cbs
consultar_classificacao_ibs_cbs = _mod_auditoria_ibs_cbs.consultar_classificacao_ibs_cbs
cruzar_e_agrupar_xml_sped = _mod_auditoria_ibs_cbs.cruzar_e_agrupar_xml_sped
excluir_lote_escritorio = _mod_auditoria_ibs_cbs.excluir_lote_escritorio
explicar_diferencas_documento = _mod_auditoria_ibs_cbs.explicar_diferencas_documento
extrair_xmls_upload = _mod_auditoria_ibs_cbs.extrair_xmls_upload
fmt_brl = _mod_auditoria_ibs_cbs.fmt_brl
formatar_cnpj_cpf = _mod_auditoria_ibs_cbs.formatar_cnpj_cpf
gerar_cobranca_cliente = _mod_auditoria_ibs_cbs.gerar_cobranca_cliente
limpar_dados_escritorio = _mod_auditoria_ibs_cbs.limpar_dados_escritorio
parsear_sped_efd_contribuicoes = _mod_auditoria_ibs_cbs.parsear_sped_efd_contribuicoes
parsear_xml_nfe = _mod_auditoria_ibs_cbs.parsear_xml_nfe
persistir_lote_e_documentos = _mod_auditoria_ibs_cbs.persistir_lote_e_documentos
q2 = _mod_auditoria_ibs_cbs.q2
somente_digitos = _mod_auditoria_ibs_cbs.somente_digitos
to_decimal = _mod_auditoria_ibs_cbs.to_decimal

_mod_ibs_cbs_monitor = _importar_modulo_flexivel(
    ["ibs_cbs_monitor_48h_3", "ibs_cbs_monitor_48h_2", "ibs_cbs_monitor_48h"]
)
renderizar_painel_ibscbs_48h = _mod_ibs_cbs_monitor.renderizar_painel_ibscbs_48h
sincronizacao_automatica_48h_silenciosa = _mod_ibs_cbs_monitor.sincronizacao_automatica_48h_silenciosa

try:
    from openpyxl import Workbook  # noqa: F401
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal IBS / CBS / PIS / COFINS",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


CSS_GADFISCAL = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        background-color: #f8fafc;
        line-height: 1.5;
    }

    header[data-testid="stHeader"],
    [data-testid="stDecoration"] {
        display: none !important;
        height: 0 !important;
        min-height: 0 !important;
    }

    [data-testid="stAppViewContainer"],
    [data-testid="stAppViewBlockContainer"],
    .main,
    .main .block-container {
        padding-top: 1.1rem !important;
        margin-top: 0 !important;
    }

    .main .block-container {
        padding-bottom: 2.5rem;
        padding-left: 1.6rem;
        padding-right: 1.6rem;
        max-width: 1560px;
    }

    [data-testid="stSidebar"] > div:first-child {
        padding-top: 1.0rem !important;
    }

    [data-testid="stVerticalBlock"] {
        gap: 1.15rem !important;
    }
    [data-testid="stHorizontalBlock"] {
        gap: 1.0rem !important;
        margin-top: 0.25rem !important;
        margin-bottom: 0.35rem !important;
    }

    .gadfiscal-banner {
        background: linear-gradient(120deg, #061326 0%, #0b2545 55%, #0c4a6e 100%);
        color: #f8fafc;
        padding: 1.25rem 1.6rem;
        margin-top: 0 !important;
        margin-bottom: 1.25rem !important;
        border-radius: 12px;
        box-shadow: 0 8px 20px -6px rgba(6, 19, 38, 0.22);
        border: 1px solid rgba(255, 255, 255, 0.08);
    }
    .gadfiscal-pills-row {
        display: flex;
        flex-wrap: wrap;
        gap: 0.6rem;
        margin-bottom: 0.7rem;
    }
    .gadfiscal-pill-dark {
        background: rgba(255, 255, 255, 0.10);
        border: 1px solid rgba(255, 255, 255, 0.16);
        color: #e2e8f0;
        padding: 0.24rem 0.68rem;
        border-radius: 6px;
        font-size: 0.70rem;
        font-weight: 700;
        letter-spacing: 0.03em;
        text-transform: uppercase;
    }
    .gadfiscal-pill-amber {
        background: #b45309;
        border: 1px solid #d97706;
        color: #ffffff;
        padding: 0.24rem 0.68rem;
        border-radius: 6px;
        font-size: 0.70rem;
        font-weight: 800;
        letter-spacing: 0.03em;
        text-transform: uppercase;
    }
    .gadfiscal-title {
        font-size: 1.4rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        margin: 0 0 0.35rem 0;
        color: #ffffff;
        line-height: 1.2;
    }
    .gadfiscal-meta {
        font-size: 0.84rem;
        color: #cbd5e1;
        margin: 0;
    }
    .gadfiscal-meta strong {
        color: #ffffff;
        font-weight: 700;
    }

    div.stButton > button[kind="primary"] {
        background-color: #0d7a63;
        border-color: #0d7a63;
        color: #ffffff;
        font-weight: 700;
        border-radius: 8px;
        padding: 0.48rem 1.05rem;
    }
    div.stButton > button[kind="primary"]:hover {
        background-color: #095e4c;
        border-color: #095e4c;
        color: #ffffff;
    }

    .kpi-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-top-width: 3.5px;
        border-radius: 10px;
        padding: 1.0rem 1.1rem;
        margin-top: 0.35rem;
        margin-bottom: 0.5rem;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
        height: 100%;
    }
    .kpi-top-blue { border-top-color: #0284c7; }
    .kpi-top-purple { border-top-color: #7c3aed; }
    .kpi-top-green { border-top-color: #16a34a; }
    .kpi-top-amber { border-top-color: #d97706; }
    .kpi-top-red { border-top-color: #dc2626; background: #fffafb; }

    .kpi-label {
        font-size: 0.78rem;
        font-weight: 600;
        color: #475569;
        margin-bottom: 0.45rem;
    }
    .kpi-value-blue { font-size: 1.15rem; font-weight: 800; color: #0284c7; line-height: 1.3; }
    .kpi-value-purple { font-size: 1.15rem; font-weight: 800; color: #6d28d9; line-height: 1.3; }
    .kpi-value-green { font-size: 1.15rem; font-weight: 800; color: #15803d; line-height: 1.3; }
    .kpi-value-amber { font-size: 1.15rem; font-weight: 800; color: #b45309; line-height: 1.3; }
    .kpi-value-red { font-size: 1.15rem; font-weight: 800; color: #dc2626; line-height: 1.3; }

    .resumo-cli-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 10px;
        padding: 0.9rem 1.05rem;
        margin-top: 0.5rem;
        margin-bottom: 0.5rem;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
    }
    .resumo-cli-label {
        font-size: 0.76rem;
        font-weight: 600;
        color: #64748b;
        margin-bottom: 0.35rem;
    }
    .resumo-cli-value {
        font-size: 1.0rem;
        font-weight: 700;
        color: #0f172a;
        line-height: 1.35;
    }

    .section-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 1.25rem 1.4rem;
        margin-top: 0.75rem;
        margin-bottom: 1.25rem;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
    }

    [data-testid="stMetricLabel"] > div {
        font-size: 0.80rem !important;
        margin-bottom: 0.25rem !important;
    }
    [data-testid="stMetricValue"] > div {
        font-size: 1.06rem !important;
        font-weight: 700 !important;
        line-height: 1.35 !important;
        white-space: nowrap;
    }

    [data-testid="stTabs"] {
        margin-top: 0.95rem;
    }
    [data-testid="stTabs"] [role="tablist"] {
        gap: 0.65rem;
        row-gap: 0.5rem;
        flex-wrap: wrap;
        margin-bottom: 1.15rem;
        padding-bottom: 0.35rem;
    }
    [data-testid="stTabs"] [role="tab"] {
        padding: 0.52rem 0.9rem !important;
        border-radius: 8px !important;
    }

    [data-testid="stDataFrame"],
    [data-testid="stTable"] {
        margin-top: 0.65rem;
        margin-bottom: 1.15rem;
    }

    .section-title {
        font-size: 1.12rem;
        font-weight: 800;
        color: #0f172a;
        margin: 1.15rem 0 0.9rem 0;
        padding-bottom: 0.25rem;
    }

    .resumo-grid-card-ok {
        background: #f0fdf4;
        border: 1.5px solid #86efac;
        border-radius: 10px;
        padding: 1.05rem 1.2rem;
        margin-top: 0.5rem;
        margin-bottom: 0.85rem;
        height: 100%;
    }
    .resumo-grid-title-ok {
        font-size: 0.86rem;
        font-weight: 800;
        color: #166534;
        margin-bottom: 0.5rem;
    }
    .resumo-grid-ok-txt {
        font-size: 0.85rem;
        font-weight: 500;
        color: #15803d;
    }
    .explicacao-box {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-left: 4px solid #0284c7;
        border-radius: 10px;
        padding: 1.0rem 1.2rem;
        margin-top: 0.85rem;
        margin-bottom: 1.1rem;
    }
    .explicacao-item {
        font-size: 0.83rem;
        line-height: 1.55;
        color: #1e293b;
        margin-bottom: 0.8rem;
        padding-bottom: 0.7rem;
        border-bottom: 1px dashed #cbd5e1;
    }
    .explicacao-item:last-child {
        margin-bottom: 0;
        padding-bottom: 0;
        border-bottom: none;
    }
    .badge-tipo {
        display: inline-block;
        padding: 0.14rem 0.52rem;
        border-radius: 5px;
        font-size: 0.70rem;
        font-weight: 700;
        margin-left: 0.4rem;
        text-transform: uppercase;
    }
    .badge-arred {
        background: #fef3c7;
        color: #92400e;
        border: 1px solid #fcd34d;
    }
    .badge-sem-destaque {
        background: #fee2e2;
        color: #991b1b;
        border: 1px solid #fca5a5;
    }
    .badge-material {
        background: #e0e7ff;
        color: #3730a3;
        border: 1px solid #a5b4fc;
    }

    @keyframes gdf-spin {
        0% { transform: rotate(0deg); }
        100% { transform: rotate(360deg); }
    }
    .gdf-proc-inline {
        display: inline-flex;
        align-items: center;
        gap: 0.55rem;
        padding: 0.42rem 0.85rem;
        border-radius: 8px;
        background: #eff6ff;
        border: 1px solid #bfdbfe;
        color: #1e3a8a;
        font-size: 0.85rem;
        font-weight: 600;
    }
    .gdf-proc-done {
        background: #f0fdf4;
        border-color: #86efac;
        color: #166534;
    }
    .gdf-proc-warn {
        background: #fffbeb;
        border-color: #fcd34d;
        color: #92400e;
    }
    .gdf-spinner-ico {
        display: inline-block;
        width: 15px;
        height: 15px;
        border: 2.5px solid #93c5fd;
        border-top-color: #1d4ed8;
        border-radius: 50%;
        animation: gdf-spin 0.8s linear infinite;
    }
</style>
"""
st.markdown(CSS_GADFISCAL, unsafe_allow_html=True)


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _obter_config(chave: str, padrao: str = "") -> str:
    try:
        if chave in st.secrets and st.secrets[chave] is not None:
            val = str(st.secrets[chave]).strip()
            if val:
                return val
    except Exception:
        pass
    env_val = os.getenv(chave, "").strip()
    return env_val if env_val else padrao


def _resolver_database_url() -> str:
    try:
        if "connections" in st.secrets and "postgres" in st.secrets["connections"]:
            secret_url = str(st.secrets["connections"]["postgres"].get("url", "")).strip()
            if secret_url:
                return secret_url
        if "DATABASE_URL" in st.secrets and st.secrets["DATABASE_URL"] is not None:
            secret_url = str(st.secrets["DATABASE_URL"]).strip()
            if secret_url:
                return secret_url
    except Exception:
        pass

    env_url = os.getenv("DATABASE_URL", "").strip()
    if env_url:
        return env_url

    raise RuntimeError(
        "DATABASE_URL não configurada. Defina uma URL PostgreSQL válida nos Secrets do Streamlit Cloud "
        "ou nas variáveis de ambiente. O fallback para SQLite está desativado."
    )


def _normalizar_db_url(url: str) -> str:
    raw = (url or "").strip()
    if not raw:
        raise RuntimeError("DATABASE_URL vazia. Informe uma URL PostgreSQL válida.")

    if raw.startswith("postgres://"):
        base_pg = "postgresql://" + raw[len("postgres://") :]
    elif raw.startswith("postgresql://") or raw.startswith("postgresql+"):
        base_pg = raw
    else:
        raise RuntimeError(
            "Fallback para SQLite desativado. A DATABASE_URL precisa utilizar o esquema postgresql:// ou postgres://."
        )

    if "+psycopg2" in base_pg:
        base_pg = base_pg.replace("postgresql+psycopg2://", "postgresql://", 1)
    elif "+psycopg" in base_pg:
        base_pg = base_pg.replace("postgresql+psycopg://", "postgresql://", 1)

    if importlib.util.find_spec("psycopg") is not None:
        return base_pg.replace("postgresql://", "postgresql+psycopg://", 1)
    if importlib.util.find_spec("psycopg2") is not None:
        return base_pg.replace("postgresql://", "postgresql+psycopg2://", 1)

    raise RuntimeError(
        "Driver do PostgreSQL (psycopg ou psycopg2) não encontrado no ambiente. "
        "Verifique o requirements.txt e faça o redeploy da aplicação."
    )


def _criar_engine_e_session() -> Tuple[Optional[Any], Optional[Any], str]:
    try:
        raw_url = _resolver_database_url()
        norm_url = _normalizar_db_url(raw_url)
        eng = create_engine(
            norm_url,
            pool_pre_ping=True,
            pool_recycle=300,
            future=True,
        )
        sess = sessionmaker(bind=eng, autoflush=False, autocommit=False, expire_on_commit=False)
        return eng, sess, ""
    except Exception as exc:
        return None, None, str(exc)


engine, SessionLocal, _DB_INIT_ERROR = _criar_engine_e_session()
Base = declarative_base()

EscritorioContabilidade = criar_modelo_escritorio(Base)


class Usuario(Base):
    __tablename__ = "usuarios"

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    nome = Column(String(120), nullable=False)
    username = Column(String(80), unique=True, nullable=True, index=True)
    email = Column(String(180), unique=True, nullable=False, index=True)
    senha_hash = Column(String(256), nullable=False)
    papel = Column(String(30), default="AUDITOR", nullable=False)
    ativo = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utcnow)


class LoteImportacao(Base):
    __tablename__ = "lotes_importacao"

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    nome_arquivo = Column(String(255), nullable=False)
    hash_lote = Column(String(64), nullable=False, index=True)
    competencia_alvo = Column(String(7), nullable=True, index=True)
    total_arquivos_xml = Column(Integer, default=0)
    total_documentos = Column(Integer, default=0)
    total_itens = Column(Integer, default=0)
    total_divergencias = Column(Integer, default=0)
    valor_total_nf = Column(Float, default=0.0)
    status = Column(String(30), default="CONCLUIDO")
    criado_em = Column(DateTime, default=_utcnow)


class DocumentoFiscal(Base):
    __tablename__ = "documentos_fiscais"
    __table_args__ = (
        UniqueConstraint("escritorio_id", "chave_acesso", name="uq_doc_escritorio_chave"),
    )

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    lote_id = Column(Integer, ForeignKey("lotes_importacao.id"), nullable=True, index=True)
    chave_acesso = Column(String(64), nullable=False, index=True)
    numero_nf = Column(String(30), default="")
    serie_nf = Column(String(20), default="")
    data_emissao = Column(DateTime, nullable=True, index=True)
    competencia = Column(String(7), default="", index=True)
    cnpj_emitente = Column(String(20), default="", index=True)
    cnpj_destinatario = Column(String(20), default="", index=True)
    nome_emitente = Column(String(255), default="")
    uf_emitente = Column(String(5), default="")
    crt_emitente = Column(String(5), default="")
    uf_destinatario = Column(String(5), default="")
    valor_produtos = Column(Float, default=0.0)
    valor_pis = Column(Float, default=0.0)
    valor_cofins = Column(Float, default=0.0)
    valor_ibs_uf = Column(Float, default=0.0)
    valor_ibs_mun = Column(Float, default=0.0)
    valor_cbs = Column(Float, default=0.0)
    valor_total_nf = Column(Float, default=0.0)
    valor_ibs_cbs_esperado = Column(Float, default=0.0)
    diferenca_ibs_cbs = Column(Float, default=0.0)
    status_auditoria = Column(String(40), default="CONFORME", index=True)
    qtd_divergencias = Column(Integer, default=0)
    resumo_auditoria = Column(Text, default="")
    xml_raw = Column(Text, nullable=True)
    criado_em = Column(DateTime, default=_utcnow)


class ItemFiscal(Base):
    __tablename__ = "itens_fiscais"

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    documento_id = Column(Integer, ForeignKey("documentos_fiscais.id"), nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    n_item = Column(String(10), default="1")
    codigo_produto = Column(String(60), default="")
    descricao = Column(String(255), default="")
    ncm = Column(String(12), default="", index=True)
    cfop = Column(String(8), default="", index=True)
    valor_bruto = Column(Float, default=0.0)
    base_calculo_esperada = Column(Float, default=0.0)
    cst_pis = Column(String(10), default="")
    aliq_pis_xml = Column(Float, default=0.0)
    valor_pis_xml = Column(Float, default=0.0)
    valor_pis_esperado = Column(Float, default=0.0)
    cst_cofins = Column(String(10), default="")
    aliq_cofins_xml = Column(Float, default=0.0)
    valor_cofins_xml = Column(Float, default=0.0)
    valor_cofins_esperado = Column(Float, default=0.0)
    cst_ibscbs = Column(String(10), default="")
    c_class_trib = Column(String(20), default="")
    aliq_ibs_uf_xml = Column(Float, default=0.0)
    valor_ibs_uf_xml = Column(Float, default=0.0)
    valor_ibs_uf_esperado = Column(Float, default=0.0)
    valor_ibs_mun_xml = Column(Float, default=0.0)
    valor_ibs_mun_esperado = Column(Float, default=0.0)
    aliq_cbs_xml = Column(Float, default=0.0)
    valor_cbs_xml = Column(Float, default=0.0)
    valor_cbs_esperado = Column(Float, default=0.0)
    status_item = Column(String(40), default="CONFORME")
    detalhe_divergencia = Column(Text, default="")


class RegraTributaria(Base):
    __tablename__ = "regras_tributarias"

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    nome_regra = Column(String(120), nullable=False)
    ativa = Column(Boolean, default=True)
    prioridade = Column(Integer, default=100)
    crt_emitente = Column(String(10), default="")
    regime_tributario = Column(String(20), default="")
    cnpj_emitente = Column(String(20), default="")
    ncm_prefixo = Column(String(12), default="")
    cfop = Column(String(8), default="")
    cst_ibscbs = Column(String(10), default="")
    c_class_trib = Column(String(20), default="")
    aliq_ibs_uf_esperada = Column(Float, default=0.0)
    aliq_ibs_mun_esperada = Column(Float, default=0.0)
    aliq_cbs_esperada = Column(Float, default=0.0)
    aliq_pis_esperada = Column(Float, default=0.0)
    aliq_cofins_esperada = Column(Float, default=0.0)
    observacao = Column(Text, default="")
    criado_em = Column(DateTime, default=_utcnow)


class ControleCreditoMensal(Base):
    __tablename__ = "controle_credito_mensal"

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    competencia = Column(String(7), nullable=False, index=True)
    cnpj = Column(String(20), nullable=False, index=True)
    nome_empresa = Column(String(255), default="")
    credito_pis_sped = Column(Float, default=0.0)
    credito_cofins_sped = Column(Float, default=0.0)
    credito_utilizado_compensado = Column(Float, default=0.0)
    observacao = Column(Text, default="")
    atualizado_em = Column(DateTime, default=_utcnow)


class EmpresaCadastro(Base):
    __tablename__ = "empresas_cadastro"

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    cnpj = Column(String(20), nullable=False, index=True)
    razao_social = Column(String(255), nullable=False)
    regime = Column(String(60), default="")
    observacao = Column(Text, default="")
    criado_em = Column(DateTime, default=_utcnow)


class RegistroCredito1100_1500(Base):
    __tablename__ = "registros_credito_1100_1500"

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    registro = Column(String(10), nullable=False, index=True)
    competencia = Column(String(7), nullable=False, index=True)
    cnpj = Column(String(20), nullable=False, index=True)
    per_apuracao = Column(String(10), default="")
    orig_cred = Column(String(10), default="")
    valor_cred_apurado = Column(Float, default=0.0)
    valor_cred_utilizado = Column(Float, default=0.0)
    saldo_cred_disponivel = Column(Float, default=0.0)
    observacao = Column(Text, default="")
    criado_em = Column(DateTime, default=_utcnow)


class FonteAtualizacaoTributaria(Base):
    __tablename__ = "fontes_atualizacao_tributaria"

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=True, index=True)
    nome_fonte = Column(String(200), nullable=False)
    tipo_dado = Column(String(40), default="cClassTrib")
    url_endpoint = Column(Text, nullable=False)
    ativa = Column(Boolean, default=True)
    ultima_sync_em = Column(DateTime, nullable=True)
    ultimo_status = Column(String(60), default="")
    ultima_mensagem = Column(Text, default="")
    payload_cache = Column(Text, default="")
    criado_em = Column(DateTime, default=_utcnow)


class LogAuditoria(Base):
    __tablename__ = "logs_auditoria"

    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios_contabilidade.id"), default=1, nullable=False, index=True)
    doc_cliente = Column(String(20), default="", index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=True, index=True)
    usuario_nome = Column(String(180), default="")
    acao = Column(String(80), nullable=False, index=True)
    detalhes = Column(Text, default="")
    criado_em = Column(DateTime, default=_utcnow, index=True)


LicencaPassaporte, MensalidadeFatura = criar_modelos_passaporte(Base)
UsuarioCliente = criar_modelo_usuario_cliente(Base)


def _chamar_com_assinatura(fn: Callable[..., Any], kwargs: Dict[str, Any], rotulo_erro: str) -> None:
    try:
        sig = inspect.signature(fn)
        params = set(sig.parameters.keys())
        tem_kwargs = any(
            p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values()
        )
        kwargs_filtrados = (
            kwargs
            if tem_kwargs
            else {k: v for k, v in kwargs.items() if k in params}
        )
        fn(**kwargs_filtrados)
    except Exception as exc:
        st.error(f"{rotulo_erro}: {exc}")


def _fallback_identificar_e_validar_xml_por_cadastro(
    doc_parseado: Dict[str, Any],
    session_factory: Callable[[], Any],
    empresa_model: Any,
    licenca_model: Any,
    fatura_model: Any,
    escritorio_id: int,
    somente_digitos_fn: Callable[[Any], str],
    formatar_doc_fn: Callable[[Any], str],
    verificar_passaporte_fn: Callable[..., Dict[str, Any]],
    exigir_cadastro_cliente: bool = False,
    doc_cliente_restrito: str = "",
) -> Dict[str, Any]:
    emit_doc = somente_digitos_fn(doc_parseado.get("cnpj_emitente"))
    dest_doc = somente_digitos_fn(doc_parseado.get("cnpj_destinatario"))
    doc_restrito = somente_digitos_fn(doc_cliente_restrito)
    if doc_restrito and doc_restrito not in {emit_doc, dest_doc}:
        return {
            "permitido": False,
            "motivo": f"Documento fora do CNPJ/CPF autenticado ({formatar_doc_fn(doc_restrito)}).",
        }
    doc_alvo = doc_restrito or emit_doc or dest_doc
    if doc_alvo:
        try:
            chk = verificar_passaporte_fn(
                session_factory=session_factory,
                licenca_model=licenca_model,
                fatura_model=fatura_model,
                doc_cliente=doc_alvo,
                somente_digitos_fn=somente_digitos_fn,
                formatar_doc_fn=formatar_doc_fn,
                dias_tolerancia=5,
                exigir_cadastro=False,
                escritorio_id=escritorio_id,
            ) or {}
            if chk.get("tem_passaporte") and not chk.get("permitido_operar", False):
                return {
                    "permitido": False,
                    "motivo": chk.get("motivo", "Passaporte/mensalidade bloqueada."),
                }
        except Exception:
            pass
    return {"permitido": True, "motivo": "OK"}


def _fallback_renderizar_cadastro_clientes_e_passaporte(**kwargs: Any) -> None:
    st.warning(
        "Módulo `cadastro_clientes_passaporte_3_2.py` (ou `cadastro_clientes_passaporte_3.py`) "
        "não encontrado na pasta do aplicativo para habilitar o cadastro completo."
    )


try:
    _mod_cadastro_cli = _importar_modulo_flexivel(
        ["cadastro_clientes_passaporte_3_2", "cadastro_clientes_passaporte_3"]
    )
    identificar_e_validar_xml_por_cadastro = _mod_cadastro_cli.identificar_e_validar_xml_por_cadastro
    renderizar_cadastro_clientes_e_passaporte = _mod_cadastro_cli.renderizar_cadastro_clientes_e_passaporte
except ImportError:
    identificar_e_validar_xml_por_cadastro = _fallback_identificar_e_validar_xml_por_cadastro
    renderizar_cadastro_clientes_e_passaporte = _fallback_renderizar_cadastro_clientes_e_passaporte


def _hash_senha(senha: str) -> str:
    salt = _obter_config("GADFISCAL_AUTH_SALT", "")
    if not salt:
        salt = hashlib.sha256(f"gadfiscal_local_salt:{_obter_config('DATABASE_URL', 'default')}".encode("utf-8")).hexdigest()
    return hashlib.sha256(f"{salt}:{senha}".encode("utf-8")).hexdigest()


def _checar_permissao_segura(
    chave_permissao: str,
    usuario_papel: str,
    papel_empresa: str,
    permissoes_func: Any,
    eh_gestor_empresa: bool,
) -> bool:
    papel_u = str(usuario_papel or "").upper()
    if papel_u == "ADMIN":
        return True
    if eh_gestor_empresa or str(papel_empresa or "").upper() == "GESTOR":
        return True

    if isinstance(permissoes_func, (list, tuple, set)):
        lista_perms = [str(p).strip() for p in permissoes_func if str(p).strip()]
    elif isinstance(permissoes_func, str):
        lista_perms = [p.strip() for p in permissoes_func.split(",") if p.strip()]
    else:
        lista_perms = []

    try:
        sig = inspect.signature(usuario_tem_permissao_acao)
        params = set(sig.parameters.keys())
        candidatos: Dict[str, Any] = {
            "usuario_papel": usuario_papel,
            "papel": usuario_papel,
            "papel_empresa": papel_empresa,
            "permissoes_func": lista_perms,
            "permissoes": lista_perms,
            "chave_permissao": chave_permissao,
            "permissao": chave_permissao,
            "acao": chave_permissao,
            "eh_gestor_empresa": bool(eh_gestor_empresa),
            "is_gestor": bool(eh_gestor_empresa),
        }
        kwargs_validos = {k: v for k, v in candidatos.items() if k in params}
        if kwargs_validos:
            return bool(usuario_tem_permissao_acao(**kwargs_validos))
    except Exception:
        pass

    return chave_permissao in lista_perms


@st.cache_resource(show_spinner="Inicializando banco e estrutura do GADFISCAL...")
def _seed_dados_iniciais() -> bool:
    if engine is None or SessionLocal is None:
        return False
    Base.metadata.create_all(bind=engine)
    garantir_estrutura_escritorios(engine)
    _garantir_colunas_passaporte(engine)
    _garantir_tabela_usuario_cliente(engine)
    try:
        with engine.begin() as _conn_mig:
            _conn_mig.execute(_sa_text("ALTER TABLE documentos_fiscais ADD COLUMN IF NOT EXISTS cnpj_destinatario VARCHAR(20) DEFAULT ''"))
            _conn_mig.execute(_sa_text("CREATE INDEX IF NOT EXISTS ix_documentos_fiscais_cnpj_destinatario ON documentos_fiscais (cnpj_destinatario)"))
            _conn_mig.execute(_sa_text("ALTER TABLE logs_auditoria ADD COLUMN IF NOT EXISTS doc_cliente VARCHAR(20) DEFAULT ''"))
            _conn_mig.execute(_sa_text("CREATE INDEX IF NOT EXISTS ix_logs_auditoria_doc_cliente ON logs_auditoria (doc_cliente)"))
    except Exception:
        pass

    esc_matriz_id = inicializar_escritorio_padrao(
        session_factory=SessionLocal,
        escritorio_model=EscritorioContabilidade,
        usuario_model=Usuario,
        modelos_dados=[
            LoteImportacao,
            DocumentoFiscal,
            ItemFiscal,
            RegraTributaria,
            ControleCreditoMensal,
            EmpresaCadastro,
            RegistroCredito1100_1500,
            FonteAtualizacaoTributaria,
            LicencaPassaporte,
        ],
    )

    db = SessionLocal()
    try:
        admin_email = _obter_config("GADFISCAL_ADMIN_EMAIL", "admin@gadfiscal.local")
        admin_username = _obter_config("GADFISCAL_ADMIN_USERNAME", "admin")
        admin_nome = _obter_config("GADFISCAL_ADMIN_NOME", "Administrador Fiscal")
        admin_senha = _obter_config("GADFISCAL_ADMIN_SENHA", "")
        criar_passaporte_demo = _obter_config("GADFISCAL_CRIAR_PASSAPORTE_DEMO", "false").lower() == "true"

        admin = db.query(Usuario).filter(Usuario.email == admin_email).first()
        if not admin and admin_senha:
            admin = Usuario(
                escritorio_id=esc_matriz_id,
                nome=admin_nome,
                username=admin_username,
                email=admin_email,
                senha_hash=_hash_senha(admin_senha),
                papel="ADMIN",
                ativo=True,
            )
            db.add(admin)
            db.commit()
            db.refresh(admin)

        if admin and db.query(RegraTributaria).filter(RegraTributaria.escritorio_id == esc_matriz_id).count() == 0:
            db.add_all(
                [
                    RegraTributaria(
                        escritorio_id=esc_matriz_id,
                        usuario_id=admin.id,
                        nome_regra="Simples Nacional (CRT 1/2 - Sem Destaque IBS/CBS em 2026)",
                        ativa=True,
                        prioridade=10,
                        crt_emitente="1",
                        regime_tributario="SIMPLES",
                        aliq_ibs_uf_esperada=0.0,
                        aliq_ibs_mun_esperada=0.0,
                        aliq_cbs_esperada=0.0,
                        aliq_pis_esperada=0.0,
                        aliq_cofins_esperada=0.0,
                        observacao="Sem destaque de IBS/CBS e PIS/COFINS no item.",
                    ),
                    RegraTributaria(
                        escritorio_id=esc_matriz_id,
                        usuario_id=admin.id,
                        nome_regra="Padrão Operações Tributadas (IBS/CBS Teste 0,10% / 0,90%)",
                        ativa=True,
                        prioridade=100,
                        aliq_ibs_uf_esperada=0.10,
                        aliq_ibs_mun_esperada=0.00,
                        aliq_cbs_esperada=0.90,
                        aliq_pis_esperada=1.65,
                        aliq_cofins_esperada=7.60,
                        observacao="Regra base configurável por escritório.",
                    ),
                ]
            )
            db.commit()

        passaporte_demo_senha = _obter_config("GADFISCAL_DEMO_PASSAPORTE_SENHA", "")
        usuario_demo_senha = _obter_config("GADFISCAL_DEMO_USUARIO_SENHA", "")
        if (
            admin
            and criar_passaporte_demo
            and passaporte_demo_senha
            and usuario_demo_senha
            and db.query(LicencaPassaporte).filter(LicencaPassaporte.escritorio_id == esc_matriz_id).count() == 0
        ):
            db.add(
                LicencaPassaporte(
                    escritorio_id=esc_matriz_id,
                    usuario_id=admin.id,
                    codigo_passaporte="GADF-000181-TEST",
                    doc_cliente="11222333000181",
                    tipo_pessoa="PJ",
                    nome_cliente="Empresa Teste Passaporte Ltda",
                    plano="MENSAL_PRO",
                    valor_mensalidade=199.0,
                    dia_vencimento=10,
                    status="ATIVA",
                    senha_passaporte_hash=hash_credencial_passaporte(passaporte_demo_senha),
                    senha_usuario_hash=hash_credencial_passaporte(usuario_demo_senha),
                    precisa_trocar_senha=True,
                    observacao="Passaporte de demonstração configurado via variáveis de ambiente.",
                )
            )
            db.commit()
    finally:
        db.close()
    return True


def _parsear_registros_1100_1500_arquivo(raw_bytes: bytes) -> List[Dict[str, Any]]:
    import csv

    if not raw_bytes:
        return []
    texto = ""
    for enc in ("utf-8-sig", "latin-1", "cp1252"):
        try:
            texto = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if not texto:
        texto = raw_bytes.decode("latin-1", errors="ignore")

    registros_encontrados: List[Dict[str, Any]] = []
    linhas = [ln.strip() for ln in texto.splitlines() if ln.strip()]
    if not linhas:
        return []

    def _to_float_br(val: Any) -> float:
        s = str(val or "").strip().replace("R$", "").replace(" ", "")
        if not s:
            return 0.0
        if "," in s and "." in s:
            s = s.replace(".", "").replace(",", ".")
        elif "," in s:
            s = s.replace(",", ".")
        try:
            return float(Decimal(s))
        except Exception:
            return 0.0

    cnpj_0000 = ""
    comp_0000 = ""
    for ln in linhas:
        partes = [p.strip() for p in ln.strip("|").split("|")]
        if partes and partes[0] == "0000" and len(partes) >= 8:
            dt_ini = re.sub(r"\D", "", partes[5] or "")
            if len(dt_ini) >= 8:
                comp_0000 = f"{dt_ini[4:8]}-{dt_ini[2:4]}"
            cnpj_0000 = somente_digitos(partes[7] or "")

    for ln in linhas:
        if "|" in ln:
            partes = [p.strip() for p in ln.strip("|").split("|")]
            reg_id = partes[0] if partes else ""
            if reg_id in ("1100", "1500") and len(partes) >= 6:
                per_ap = re.sub(r"\D", "", partes[2] if len(partes) > 2 else "")[:6]
                comp_derivada = f"{per_ap[2:6]}-{per_ap[0:2]}" if len(per_ap) == 6 else comp_0000
                orig_cred = (partes[3] if len(partes) > 3 else "01")[:10]
                vl_apur = _to_float_br(partes[5] if len(partes) > 5 else 0)
                vl_util = _to_float_br(
                    partes[7] if len(partes) > 7 else (_to_float_br(partes[6]) if len(partes) > 6 else 0)
                )
                registros_encontrados.append(
                    {
                        "registro": reg_id,
                        "competencia": comp_derivada,
                        "cnpj": cnpj_0000,
                        "per_apuracao": per_ap,
                        "orig_cred": orig_cred,
                        "valor_cred_apurado": vl_apur,
                        "valor_cred_utilizado": vl_util,
                        "saldo_cred_disponivel": round(vl_apur - vl_util, 2),
                        "observacao": "Importado via arquivo SPED/TXT",
                    }
                )

    if registros_encontrados:
        return registros_encontrados

    delim = ";" if texto.count(";") >= texto.count(",") else ("," if "," in texto else "\t")
    try:
        reader = csv.DictReader(io.StringIO(texto), delimiter=delim)
        if reader.fieldnames:
            norm_map = {col.strip().lower(): col for col in reader.fieldnames if col}
            for row in reader:
                reg_raw = str(row.get(norm_map.get("registro", ""), "") or "").strip()
                reg_id = "1500" if "1500" in reg_raw else ("1100" if "1100" in reg_raw else "")
                if not reg_id:
                    continue
                comp_val = str(row.get(norm_map.get("competencia", norm_map.get("competência", "")), "") or "").strip()
                cnpj_val = somente_digitos(str(row.get(norm_map.get("cnpj", ""), "") or ""))
                per_val = re.sub(r"\D", "", str(row.get(norm_map.get("per_apuracao", norm_map.get("per. apuração", "")), "") or ""))[:6]
                orig_val = str(row.get(norm_map.get("orig_cred", norm_map.get("origem", norm_map.get("origem crédito", ""))), "01") or "01").strip()[:10]
                apur_val = _to_float_br(row.get(norm_map.get("valor_cred_apurado", norm_map.get("vl. apurado", norm_map.get("crédito apurado", ""))), 0))
                util_val = _to_float_br(row.get(norm_map.get("valor_cred_utilizado", norm_map.get("vl. utilizado", norm_map.get("crédito utilizado", ""))), 0))
                obs_val = str(row.get(norm_map.get("observacao", norm_map.get("obs.", "")), "") or "").strip()
                registros_encontrados.append(
                    {
                        "registro": reg_id,
                        "competencia": comp_val,
                        "cnpj": cnpj_val,
                        "per_apuracao": per_val,
                        "orig_cred": orig_val,
                        "valor_cred_apurado": apur_val,
                        "valor_cred_utilizado": util_val,
                        "saldo_cred_disponivel": round(apur_val - util_val, 2),
                        "observacao": obs_val or "Importado via arquivo CSV/TXT",
                    }
                )
    except Exception:
        pass

    return registros_encontrados


def _obter_tabela_class_trib_escritorio(db_sess: Any, esc_id: int) -> List[Dict[str, Any]]:
    import json as _json_t

    tabela_map: Dict[str, Dict[str, Any]] = {}
    for item in TABELA_CLASS_TRIB_PADRAO:
        cod_k = str(item.get("codigo", "")).strip().upper()
        if cod_k:
            tabela_map[cod_k] = dict(item)

    try:
        fontes = (
            db_sess.query(FonteAtualizacaoTributaria)
            .filter(
                FonteAtualizacaoTributaria.escritorio_id == esc_id,
                FonteAtualizacaoTributaria.ativa.is_(True),
            )
            .all()
        )
        for fnt in fontes:
            raw_p = getattr(fnt, "payload_cache", "") or ""
            if not raw_p.strip():
                continue
            try:
                parsed = _json_t.loads(raw_p)
            except Exception:
                continue
            candidatos = parsed if isinstance(parsed, list) else (
                parsed.get("registros")
                or parsed.get("dados")
                or parsed.get("items")
                or []
            )
            if isinstance(candidatos, list):
                for row in candidatos:
                    if not isinstance(row, dict):
                        continue
                    cod_v = str(row.get("codigo") or row.get("cClassTrib") or row.get("c_class_trib") or "").strip().upper()
                    if cod_v:
                        tabela_map[cod_v] = {
                            "codigo": cod_v,
                            "cst": str(row.get("cst") or row.get("CST") or "").strip(),
                            "descricao": str(row.get("descricao") or row.get("denominacao") or row.get("nome") or "").strip()[:300],
                            "vigencia_inicio": str(row.get("vigencia_inicio") or row.get("dtIni") or "").strip(),
                            "vigencia_fim": str(row.get("vigencia_fim") or row.get("dtFim") or "").strip(),
                            "origem": str(row.get("origem") or getattr(fnt, "nome_fonte", "cache_48h") or "cache_48h"),
                        }
    except Exception:
        pass
    return list(tabela_map.values())


def _carregar_regras_escritorio(db_sess: Any, esc_id: int) -> List[Any]:
    regras_esc = (
        db_sess.query(RegraTributaria)
        .filter(RegraTributaria.escritorio_id == esc_id, RegraTributaria.ativa.is_(True))
        .order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc())
        .all()
    )
    if regras_esc:
        return regras_esc
    if int(esc_id or 1) != 1:
        regras_base = (
            db_sess.query(RegraTributaria)
            .filter(RegraTributaria.escritorio_id == 1, RegraTributaria.ativa.is_(True))
            .order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc())
            .all()
        )
        if regras_base:
            return regras_base
    return (
        db_sess.query(RegraTributaria)
        .filter(RegraTributaria.escritorio_id == esc_id)
        .order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc())
        .all()
    )


def _obter_ou_criar_usuario_portal_cliente(
    esc_id: int,
    doc_cliente: str,
    nome_cliente: str,
    identificador_login: str = "",
) -> int:
    doc_limpo = somente_digitos(doc_cliente) or "00000000000000"
    tag_ident = re.sub(r"[^a-z0-9_]", "", (identificador_login or doc_limpo).lower())[:30] or doc_limpo[:20]
    email_portal = f"portal.{esc_id}.{tag_ident}.{doc_limpo}@cliente.gadfiscal.local"
    username_portal = f"cli_{esc_id}_{tag_ident}_{doc_limpo[-6:]}"[:80]

    db = SessionLocal()
    try:
        usr_cli = (
            db.query(Usuario)
            .filter(Usuario.escritorio_id == esc_id, Usuario.email == email_portal)
            .first()
        )
        if not usr_cli:
            usr_cli = db.query(Usuario).filter(Usuario.username == username_portal).first()
        if not usr_cli:
            senha_aleatoria = hashlib.sha256(f"{email_portal}:{_utcnow().isoformat()}".encode("utf-8")).hexdigest()
            usr_cli = Usuario(
                escritorio_id=esc_id,
                nome=(nome_cliente or f"Cliente {formatar_cnpj_cpf(doc_limpo)}")[:120],
                username=username_portal,
                email=email_portal,
                senha_hash=_hash_senha(senha_aleatoria),
                papel="CLIENTE",
                ativo=True,
            )
            db.add(usr_cli)
            db.commit()
            db.refresh(usr_cli)
        return int(usr_cli.id)
    finally:
        db.close()


def _renderizar_explicacao_diferencas(doc_ins: Any, itens_doc: List[Any], regras: List[Any]) -> None:
    st.markdown('<div class="explicacao-box">', unsafe_allow_html=True)
    st.markdown("**Explicação das Divergências Identificadas**")
    explicacoes: List[Dict[str, str]] = []
    try:
        resultado = explicar_diferencas_documento(doc_ins, itens_doc, regras)
        if isinstance(resultado, list):
            explicacoes = [item for item in resultado if isinstance(item, dict)]
    except Exception:
        explicacoes = []

    if explicacoes:
        for exp in explicacoes:
            item_txt = _html.escape(exp.get("item", "Item"))
            trib_txt = _html.escape(exp.get("tributo", "Tributo"))
            cat_txt = _html.escape(exp.get("categoria_classe", "Divergência"))
            badge_cls = _html.escape(exp.get("badge_css", "badge-material"))
            xml_txt = _html.escape(exp.get("xml", "R$ 0,00"))
            esp_txt = _html.escape(exp.get("esperado", "R$ 0,00"))
            dif_txt = _html.escape(exp.get("diferenca", "R$ 0,00"))
            form_txt = _html.escape(exp.get("formula", ""))
            onde_txt = _html.escape(exp.get("onde", ""))
            porque_txt = _html.escape(exp.get("porque", ""))

            html_card = (
                f'<div class="explicacao-item">'
                f'<div><strong>{item_txt}</strong> — <strong>{trib_txt}</strong>'
                f'<span class="badge-tipo {badge_cls}">{cat_txt}</span></div>'
                f'<div>XML: <strong>{xml_txt}</strong> | Esperado: <strong>{esp_txt}</strong> | Diferença: <strong>{dif_txt}</strong></div>'
                f'<div><small>Fórmula: {form_txt} | Tag: {onde_txt}</small></div>'
                f'<div>{porque_txt}</div>'
                f'</div>'
            )
            st.markdown(html_card, unsafe_allow_html=True)
    else:
        resumo = (getattr(doc_ins, "resumo_auditoria", "") or "").strip()
        dif_ibs_cbs = to_decimal(getattr(doc_ins, "diferenca_ibs_cbs", ZERO), ZERO)
        if resumo:
            st.markdown(f'<div class="explicacao-item"><strong>Resumo:</strong> {_html.escape(resumo)}</div>', unsafe_allow_html=True)
        if dif_ibs_cbs != ZERO:
            st.markdown(
                f'<div class="explicacao-item"><strong>Diferença IBS/CBS:</strong> {_html.escape(fmt_brl(dif_ibs_cbs))}</div>',
                unsafe_allow_html=True,
            )
        itens_div = [
            it for it in itens_doc
            if getattr(it, "status_item", "") == "DIVERGENTE" or (getattr(it, "detalhe_divergencia", "") or "").strip()
        ]
        for it in itens_div:
            det = (getattr(it, "detalhe_divergencia", "") or "").strip()
            if det:
                st.markdown(
                    f'<div class="explicacao-item"><strong>Item {_html.escape(str(getattr(it, "n_item", "")))} '
                    f'({_html.escape(str(getattr(it, "ncm", "")))}):</strong> {_html.escape(det)}</div>',
                    unsafe_allow_html=True,
                )
    st.markdown("</div>", unsafe_allow_html=True)


def _renderizar_resumo_cst_aliq_motivo(itens_f: List[Any], tabela_class_trib: Optional[List[Dict[str, Any]]] = None) -> None:
    st.markdown("#### Resumo por CST / cClassTrib / Alíquota / Motivo de Divergência")
    sem_cclass_com_ibs = 0
    for _it_chk in (itens_f or []):
        _tem_ibs_cbs = (
            to_decimal(getattr(_it_chk, "valor_ibs_uf_xml", ZERO), ZERO)
            + to_decimal(getattr(_it_chk, "valor_ibs_mun_xml", ZERO), ZERO)
            + to_decimal(getattr(_it_chk, "valor_cbs_xml", ZERO), ZERO)
        ) > ZERO
        _c_cls = (getattr(_it_chk, "c_class_trib", "") or "").strip()
        if _tem_ibs_cbs and not _c_cls:
            sem_cclass_com_ibs += 1
    if sem_cclass_com_ibs > 0:
        st.warning(
            f"Atenção: {sem_cclass_com_ibs} item(ns) neste recorte possuem destaque de IBS/CBS no XML sem tag `cClassTrib` preenchida."
        )
    if not itens_f:
        st.info("Nenhum item disponível para o resumo neste recorte.")
        return

    agrupado: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    for it in itens_f:
        detalhe = (getattr(it, "detalhe_divergencia", "") or "").strip()
        status_it = (getattr(it, "status_item", "") or "CONFORME").strip()
        if status_it != "DIVERGENTE" and not detalhe:
            continue
        _cclass_val = (getattr(it, "c_class_trib", "") or "").strip()
        _class_info = consultar_classificacao_ibs_cbs(
            c_class_trib=_cclass_val,
            cst_ibscbs=(getattr(it, "cst_ibscbs", "") or ""),
            tabela_custom=tabela_class_trib,
        ) if _cclass_val else None
        _class_desc = f" ({_class_info['descricao'][:45]})" if isinstance(_class_info, dict) and _class_info.get("descricao") else ""
        _base_cst = (getattr(it, "cst_ibscbs", "") or getattr(it, "cst_pis", "") or getattr(it, "cst_cofins", "") or "N/I").strip()
        cst_ref = f"{_base_cst} | cClassTrib: {_cclass_val or '--'}{_class_desc}"
        aliq_ref = f"IBS {to_decimal(getattr(it, 'aliq_ibs_uf_xml', ZERO), ZERO)}% / CBS {to_decimal(getattr(it, 'aliq_cbs_xml', ZERO), ZERO)}%"
        motivo_ref = detalhe or "Divergência identificada no item"
        chave = (cst_ref, aliq_ref, motivo_ref)
        imp_item = abs(
            (to_decimal(getattr(it, "valor_ibs_uf_xml", ZERO), ZERO) - to_decimal(getattr(it, "valor_ibs_uf_esperado", ZERO), ZERO))
            + (to_decimal(getattr(it, "valor_cbs_xml", ZERO), ZERO) - to_decimal(getattr(it, "valor_cbs_esperado", ZERO), ZERO))
            + (to_decimal(getattr(it, "valor_pis_xml", ZERO), ZERO) - to_decimal(getattr(it, "valor_pis_esperado", ZERO), ZERO))
            + (to_decimal(getattr(it, "valor_cofins_xml", ZERO), ZERO) - to_decimal(getattr(it, "valor_cofins_esperado", ZERO), ZERO))
        )
        if chave not in agrupado:
            agrupado[chave] = {
                "CST": cst_ref,
                "Alíquota (XML)": aliq_ref,
                "Motivo": motivo_ref,
                "Qtd. Itens": 0,
                "Impacto Estimado (R$)": ZERO,
            }
        agrupado[chave]["Qtd. Itens"] += 1
        agrupado[chave]["Impacto Estimado (R$)"] = q2(agrupado[chave]["Impacto Estimado (R$)"] + imp_item)

    if not agrupado:
        st.markdown(
            '<div class="resumo-grid-card-ok"><div class="resumo-grid-title-ok">Sem divergências por CST/Alíquota</div>'
            '<div class="resumo-grid-ok-txt">Todos os itens filtrados estão conformes.</div></div>',
            unsafe_allow_html=True,
        )
        return

    df_res = pd.DataFrame(
        [
            {
                "CST": v["CST"],
                "Alíquota (XML)": v["Alíquota (XML)"],
                "Motivo": v["Motivo"],
                "Qtd. Itens": v["Qtd. Itens"],
                "Impacto Estimado (R$)": float(v["Impacto Estimado (R$)"]),
            }
            for v in agrupado.values()
        ]
    ).sort_values(by=["Qtd. Itens", "Impacto Estimado (R$)"], ascending=False)
    st.dataframe(df_res, use_container_width=True, hide_index=True)


def _exportar_xlsx(abas: Dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    if OPENPYXL_AVAILABLE:
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            for nome_aba, df in abas.items():
                seguro = re.sub(r"[/*?:\[\]]", "_", nome_aba)[:31] or "Dados"
                (df if df is not None and not df.empty else pd.DataFrame({"Aviso": ["Sem registros"]})).to_excel(
                    writer, sheet_name=seguro, index=False
                )
    else:
        for nome_aba, df in abas.items():
            buf.write(f"=== {nome_aba} ===\n".encode("utf-8"))
            if df is not None and not df.empty:
                buf.write(df.to_csv(index=False).encode("utf-8"))
            buf.write(b"\n")
    buf.seek(0)
    return buf.getvalue()


def _purgar_documentos_e_lotes_cliente(
    db_sess: Any,
    esc_id: int,
    doc_cliente: str,
) -> Tuple[int, int]:
    doc_limpo = somente_digitos(doc_cliente)
    if not doc_limpo:
        return 0, 0

    docs_alvo = (
        db_sess.query(DocumentoFiscal)
        .filter(
            DocumentoFiscal.escritorio_id == esc_id,
            or_(
                DocumentoFiscal.cnpj_emitente == doc_limpo,
                DocumentoFiscal.cnpj_destinatario == doc_limpo,
            ),
        )
        .all()
    )
    doc_ids = [d.id for d in docs_alvo if getattr(d, "id", None) is not None]
    lote_ids_afetados = {d.lote_id for d in docs_alvo if getattr(d, "lote_id", None) is not None}

    qtd_docs_rem = 0
    if doc_ids:
        db_sess.query(ItemFiscal).filter(
            ItemFiscal.escritorio_id == esc_id,
            ItemFiscal.documento_id.in_(doc_ids),
        ).delete(synchronize_session=False)
        qtd_docs_rem = (
            db_sess.query(DocumentoFiscal)
            .filter(
                DocumentoFiscal.escritorio_id == esc_id,
                DocumentoFiscal.id.in_(doc_ids),
            )
            .delete(synchronize_session=False)
        )

    qtd_lotes_rem = 0
    for lid in lote_ids_afetados:
        restantes = (
            db_sess.query(DocumentoFiscal)
            .filter(
                DocumentoFiscal.escritorio_id == esc_id,
                DocumentoFiscal.lote_id == lid,
            )
            .count()
        )
        if restantes == 0:
            qtd_lotes_rem += (
                db_sess.query(LoteImportacao)
                .filter(
                    LoteImportacao.escritorio_id == esc_id,
                    LoteImportacao.id == lid,
                )
                .delete(synchronize_session=False)
            )

    return qtd_docs_rem, qtd_lotes_rem


def _registrar_log_auditoria(
    escritorio_id: int,
    usuario_id: Optional[int],
    usuario_nome: str,
    acao: str,
    detalhes: str = "",
    doc_cliente: str = "",
) -> None:
    if SessionLocal is None:
        return
    try:
        doc_limpo_log = somente_digitos(doc_cliente) if doc_cliente else ""
        if not doc_limpo_log:
            m_doc = re.search(r"(\d{11}|\d{14})", re.sub(r"\D", "", str(detalhes or "")))
            if m_doc:
                doc_limpo_log = m_doc.group(1)
        db_l = SessionLocal()
        try:
            db_l.add(
                LogAuditoria(
                    escritorio_id=int(escritorio_id or 1),
                    doc_cliente=doc_limpo_log[:20],
                    usuario_id=int(usuario_id) if usuario_id is not None else None,
                    usuario_nome=str(usuario_nome or "Sistema")[:180],
                    acao=str(acao or "ACAO")[:80],
                    detalhes=str(detalhes or ""),
                )
            )
            db_l.commit()
        finally:
            db_l.close()
    except Exception:
        pass


def _validar_senha_gestor_escritorio(escritorio_id: int, senha_digitada: str) -> bool:
    if SessionLocal is None:
        return False
    exigir_senha_gestor = _obter_config("GADFISCAL_EXIGIR_SENHA_GESTOR_LOTE", "false").lower() == "true"
    senha_limpa = (senha_digitada or "").strip()
    if not exigir_senha_gestor and not senha_limpa:
        return True
    if not senha_limpa:
        return False
    db_g = SessionLocal()
    try:
        gestores = (
            db_g.query(Usuario)
            .filter(
                Usuario.escritorio_id == escritorio_id,
                Usuario.papel.in_(["ADMIN", "GESTOR"]),
                Usuario.ativo.is_(True),
            )
            .all()
        )
        hash_in = _hash_senha(senha_limpa)
        return bool(any(g.senha_hash == hash_in for g in gestores))
    finally:
        db_g.close()


def _autenticar(login_txt: str, senha_txt: str) -> Optional[Usuario]:
    if SessionLocal is None:
        return None
    l = (login_txt or "").strip().lower()
    if not l or not senha_txt:
        return None
    db = SessionLocal()
    try:
        u = db.query(Usuario).filter(((Usuario.username == l) | (Usuario.email == l)), Usuario.ativo.is_(True)).first()
        return u if u and u.senha_hash == _hash_senha(senha_txt) else None
    finally:
        db.close()


def _ativar_sessao_cliente(dados_passaporte: Dict[str, Any]) -> None:
    esc_id_cli = int(dados_passaporte.get("escritorio_id") or 1)
    doc_cli_raw = str(dados_passaporte.get("doc_cliente", "") or "")
    nome_cli_raw = str(dados_passaporte.get("nome_cliente", "Cliente") or "Cliente")
    cod_pass_raw = str(dados_passaporte.get("codigo_passaporte", "") or "")

    uid = _obter_ou_criar_usuario_portal_cliente(
        esc_id=esc_id_cli,
        doc_cliente=doc_cli_raw,
        nome_cliente=nome_cli_raw,
        identificador_login=cod_pass_raw or doc_cli_raw,
    )

    st.session_state["usuario_id"] = uid
    st.session_state["escritorio_id"] = esc_id_cli
    st.session_state["usuario_nome"] = f"{nome_cli_raw} ({formatar_cnpj_cpf(doc_cli_raw)})"
    st.session_state["usuario_papel"] = "CLIENTE"
    st.session_state["cliente_doc_autenticado"] = doc_cli_raw
    st.session_state["cliente_passaporte_codigo"] = cod_pass_raw
    _doc_cli_sess = somente_digitos(doc_cli_raw)
    if _doc_cli_sess:
        try:
            _lim_cli_sess = obter_limite_usuarios_cnpj(
                session_factory=SessionLocal,
                licenca_model=LicencaPassaporte,
                doc_cliente=_doc_cli_sess,
                escritorio_id=esc_id_cli,
                somente_digitos_fn=somente_digitos,
            )
            sincronizar_gestor_inicial_cnpj(
                session_factory=SessionLocal,
                usuario_cliente_model=UsuarioCliente,
                escritorio_id=esc_id_cli,
                doc_cliente=_doc_cli_sess,
                nome_cliente=nome_cli_raw or "Gestor da Empresa",
                somente_digitos_fn=somente_digitos,
                limite_usuarios=_lim_cli_sess,
            )
        except Exception:
            pass
    st.rerun()


def _ocultar_controles_host_cliente(usuario_papel: str) -> None:
    if str(usuario_papel or "").upper() != "CLIENTE":
        return
    st.markdown(
        """
        <style>
            [data-testid="stToolbar"],
            [data-testid="stAppDeployButton"],
            [data-testid="stStatusWidget"],
            [data-testid="manage-app-button"],
            [data-testid="stHeaderActionElements"],
            [class*="manageApp"],
            [class*="ManageApp"],
            [class*="viewerBadge"],
            button[title*="Manage app"],
            button[aria-label*="Manage app"],
            .stAppDeployButton,
            .stDeployButton,
            .viewerBadge_container__r5tak,
            .styles_viewerBadge__1yB5_,
            ._profileContainer_gzau3_53,
            ._container_gzau3_1,
            iframe[title="streamlit_cloud_badge"],
            header[data-testid="stHeader"] {
                display: none !important;
                visibility: hidden !important;
                height: 0 !important;
                width: 0 !important;
                pointer-events: none !important;
                opacity: 0 !important;
            }
            [data-testid="stAppViewContainer"],
            [data-testid="stAppViewBlockContainer"],
            .main,
            .main .block-container {
                padding-top: 0 !important;
                margin-top: 0 !important;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )
    import streamlit.components.v1 as components
    components.html(
        """
        <script>
            (function() {
                try {
                    const pDoc = window.parent && window.parent.document;
                    if (!pDoc) return;
                    const selectors = [
                        '[data-testid="manage-app-button"]',
                        '[data-testid="stToolbar"]',
                        '[data-testid="stAppDeployButton"]',
                        '[data-testid="stHeaderActionElements"]',
                        'button[title*="Manage app"]',
                        'button[aria-label*="Manage app"]',
                        'a[href*="share.streamlit.io"]'
                    ];
                    if (!pDoc.getElementById('gadfiscal-hide-host-style')) {
                        const stEl = pDoc.createElement('style');
                        stEl.id = 'gadfiscal-hide-host-style';
                        stEl.textContent = selectors.join(',') + ` {
                            display: none !important;
                            visibility: hidden !important;
                            pointer-events: none !important;
                            opacity: 0 !important;
                            width: 0 !important;
                            height: 0 !important;
                        }`;
                        (pDoc.head || pDoc.documentElement).appendChild(stEl);
                    }
                    pDoc.querySelectorAll(selectors.join(',')).forEach(el => {
                        el.style.setProperty('display', 'none', 'important');
                        el.style.setProperty('visibility', 'hidden', 'important');
                        el.style.setProperty('pointer-events', 'none', 'important');
                        el.style.setProperty('opacity', '0', 'important');
                    });
                } catch (e) {}
            })();
        </script>
        """,
        height=0,
        width=0,
    )


def _tela_login() -> None:
    qp_modo = str(st.query_params.get("modo", "")).strip().lower()
    if qp_modo != "interno":
        _ocultar_controles_host_cliente("CLIENTE")

    st.markdown(
        """
        <div class="gadfiscal-banner" style="margin-bottom: 1.0rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">GADFISCAL v4.12</span>
                <span class="gadfiscal-pill-amber">IBS / CBS / PIS / COFINS</span>
            </div>
            <h1 class="gadfiscal-title">Painel de Auditoria Fiscal</h1>
            <p class="gadfiscal-meta">Acesso ao sistema de auditoria de XML NF-e/NFC-e e conciliação SPED.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if qp_modo == "interno":
        _, col_c, _ = st.columns([1, 1.3, 1])
        with col_c:
            with st.container(border=True):
                st.subheader("Entrar (Escritório / Equipe)")
                with st.form("form_login_v412"):
                    usr = st.text_input("Usuário ou E-mail", value="")
                    pwd = st.text_input("Senha", type="password", value="")
                    if st.form_submit_button("Acessar Painel", type="primary", use_container_width=True):
                        u = _autenticar(usr, pwd)
                        if u:
                            esc_id_u = int(u.escritorio_id or 1)
                            ok_esc, msg_esc = validar_escritorio_ativo(
                                session_factory=SessionLocal,
                                escritorio_model=EscritorioContabilidade,
                                escritorio_id=esc_id_u,
                            )
                            if not ok_esc:
                                st.error(msg_esc)
                            else:
                                st.session_state["usuario_id"] = u.id
                                st.session_state["escritorio_id"] = esc_id_u
                                st.session_state["usuario_nome"] = u.nome
                                st.session_state["usuario_papel"] = u.papel
                                st.rerun()
                        else:
                            st.error("Usuário ou senha inválidos.")
        return

    _, col_cli, _ = st.columns([1, 1.4, 1])
    with col_cli:
        aba_cli_pass, aba_cli_usr = st.tabs([
            "1. Acesso pelo Passaporte",
            "2. Usuário da Empresa (CNPJ)",
        ])
        with aba_cli_pass:
            renderizar_fluxo_acesso_cliente(
                session_factory=SessionLocal,
                licenca_model=LicencaPassaporte,
                fatura_model=MensalidadeFatura,
                on_sucesso_cliente=_ativar_sessao_cliente,
                somente_digitos_fn=somente_digitos,
                formatar_doc_fn=formatar_cnpj_cpf,
            )
        with aba_cli_usr:
            with st.container(border=True):
                st.subheader("Acesso do Usuário Vinculado")
                st.caption("Entre apenas com seu usuário e senha. O CPF/CNPJ vinculado já vem identificado automaticamente.")
                with st.form("form_login_usuario_cnpj"):
                    login_usr_in = st.text_input("Usuário / Nome", value="")
                    senha_usr_in = st.text_input("Senha", type="password", value="")
                    if st.form_submit_button("Entrar", type="primary", use_container_width=True):
                        try:
                            usr_cli = autenticar_usuario_vinculado(
                                session_factory=SessionLocal,
                                usuario_cliente_model=UsuarioCliente,
                                login_ou_email=login_usr_in,
                                senha=senha_usr_in,
                            )
                        except Exception as exc:
                            st.error(f"Erro ao autenticar usuário: {exc}")
                            usr_cli = None
                        if usr_cli is not None:
                            doc_u = somente_digitos(usr_cli.doc_cliente)
                            esc_u = int(usr_cli.escritorio_id or 1)
                            ok_e, msg_e = validar_escritorio_ativo(
                                session_factory=SessionLocal,
                                escritorio_model=EscritorioContabilidade,
                                escritorio_id=esc_u,
                            )
                            if not ok_e:
                                st.error(msg_e)
                            else:
                                check_p = verificar_passaporte_cliente(
                                    session_factory=SessionLocal,
                                    licenca_model=LicencaPassaporte,
                                    fatura_model=MensalidadeFatura,
                                    doc_cliente=doc_u,
                                    somente_digitos_fn=somente_digitos,
                                    formatar_doc_fn=formatar_cnpj_cpf,
                                    dias_tolerancia=5,
                                    exigir_cadastro=False,
                                    escritorio_id=esc_u,
                                )
                                if not check_p.get("permitido_operar", True):
                                    st.error(check_p.get("motivo", "Acesso bloqueado."))
                                else:
                                    uid_base = _obter_ou_criar_usuario_portal_cliente(
                                        esc_id=esc_u,
                                        doc_cliente=doc_u,
                                        nome_cliente=usr_cli.nome or f"Usuário {formatar_cnpj_cpf(doc_u)}",
                                        identificador_login=getattr(usr_cli, "email", "") or getattr(usr_cli, "nome", "") or doc_u,
                                    )
                                    _perms_raw = str(getattr(usr_cli, "permissoes", "") or "").strip()
                                    _lista_perms = [p.strip() for p in _perms_raw.split(",") if p.strip()]
                                    st.session_state["usuario_id"] = uid_base
                                    st.session_state["escritorio_id"] = esc_u
                                    st.session_state["usuario_nome"] = f"{usr_cli.nome} ({formatar_cnpj_cpf(doc_u)})"
                                    st.session_state["usuario_papel"] = "CLIENTE"
                                    st.session_state["cliente_doc_autenticado"] = doc_u
                                    st.session_state["cliente_papel_empresa"] = usr_cli.papel_empresa
                                    st.session_state["cliente_permissoes_func"] = _lista_perms
                                    _registrar_log_auditoria(
                                        esc_u,
                                        uid_base,
                                        st.session_state["usuario_nome"],
                                        "LOGIN_USUARIO_EMPRESA",
                                        f"CNPJ {formatar_cnpj_cpf(doc_u)} | Papel: {usr_cli.papel_empresa} | Permissoes: {_perms_raw or 'PADRAO'}",
                                        doc_cliente=doc_u,
                                    )
                                    st.rerun()
                        elif login_usr_in.strip() or senha_usr_in:
                            st.error("Usuário ou senha inválidos (ou usuário inativo).")


def main() -> None:
    if engine is None or SessionLocal is None:
        st.error(
            "Falha na configuração do banco de dados PostgreSQL: "
            f"{_DB_INIT_ERROR or 'DATABASE_URL ausente ou driver indisponível.'}"
        )
        return

    _seed_dados_iniciais()

    if "usuario_id" not in st.session_state:
        _tela_login()
        return

    usuario_id = int(st.session_state["usuario_id"])
    escritorio_id = int(st.session_state.get("escritorio_id") or 1)
    usuario_nome = str(st.session_state.get("usuario_nome") or "Auditor")
    usuario_papel = str(st.session_state.get("usuario_papel") or "AUDITOR")
    _ocultar_controles_host_cliente(usuario_papel)
    cliente_doc_restrito = somente_digitos(st.session_state.get("cliente_doc_autenticado", "")) if usuario_papel == "CLIENTE" else ""

    ok_esc_sess, msg_esc_sess = validar_escritorio_ativo(
        session_factory=SessionLocal,
        escritorio_model=EscritorioContabilidade,
        escritorio_id=escritorio_id,
    )
    if not ok_esc_sess:
        st.error(msg_esc_sess)
        if st.button("Voltar ao Login"):
            for k in ["usuario_id", "escritorio_id", "usuario_nome", "usuario_papel", "cliente_doc_autenticado", "cliente_passaporte_codigo"]:
                st.session_state.pop(k, None)
            st.rerun()
        return

    ctx_escritorio = obter_contexto_escritorio(
        session_factory=SessionLocal,
        escritorio_model=EscritorioContabilidade,
        escritorio_id=escritorio_id,
    )
    is_super_admin = bool(ctx_escritorio.get("is_master")) and usuario_papel == "ADMIN"

    if usuario_papel != "CLIENTE":
        _sync_48h_key = f"_sync_ibscbs_48h_done_{escritorio_id}_{_utcnow().strftime('%Y-%m-%d-%H')}"
        if not st.session_state.get(_sync_48h_key):
            st.session_state[_sync_48h_key] = True
            try:
                sincronizacao_automatica_48h_silenciosa(
                    session_factory=SessionLocal,
                    fonte_model=FonteAtualizacaoTributaria,
                    escritorio_id=escritorio_id,
                    usuario_id=usuario_id,
                    registrar_log_fn=_registrar_log_auditoria,
                    usuario_nome=usuario_nome,
                )
            except Exception:
                pass

    db = SessionLocal()
    try:
        empresas_cad = (
            db.query(EmpresaCadastro)
            .filter(EmpresaCadastro.escritorio_id == escritorio_id)
            .order_by(EmpresaCadastro.id.desc())
            .all()
        )
        if cliente_doc_restrito:
            empresas_cad = [e for e in empresas_cad if somente_digitos(e.cnpj) == cliente_doc_restrito]

        cnpjs_cadastrados_ativos = sorted(
            {somente_digitos(e.cnpj) for e in empresas_cad if somente_digitos(e.cnpj)}
        )
        if cliente_doc_restrito:
            cnpjs_cadastrados_ativos = [cliente_doc_restrito]

        if cnpjs_cadastrados_ativos:
            docs = (
                db.query(DocumentoFiscal)
                .options(defer(DocumentoFiscal.xml_raw))
                .filter(
                    DocumentoFiscal.escritorio_id == escritorio_id,
                    or_(
                        DocumentoFiscal.cnpj_emitente.in_(cnpjs_cadastrados_ativos),
                        DocumentoFiscal.cnpj_destinatario.in_(cnpjs_cadastrados_ativos),
                    ),
                )
                .order_by(DocumentoFiscal.id.desc())
                .all()
            )
        else:
            docs = []

        doc_ids = [d.id for d in docs]
        q_itens = db.query(ItemFiscal).filter(ItemFiscal.escritorio_id == escritorio_id)
        itens = q_itens.filter(ItemFiscal.documento_id.in_(doc_ids)).all() if doc_ids else []

        q_ctrl = db.query(ControleCreditoMensal).filter(ControleCreditoMensal.escritorio_id == escritorio_id)
        if cnpjs_cadastrados_ativos:
            q_ctrl = q_ctrl.filter(ControleCreditoMensal.cnpj.in_(cnpjs_cadastrados_ativos))
        else:
            q_ctrl = q_ctrl.filter(False)
        controles = q_ctrl.order_by(ControleCreditoMensal.id.desc()).all()

        regras = _carregar_regras_escritorio(db, escritorio_id)
        tabela_class_trib = _obter_tabela_class_trib_escritorio(db, escritorio_id)

        lote_ids_ativos = sorted({d.lote_id for d in docs if getattr(d, "lote_id", None) is not None})
        if lote_ids_ativos:
            lotes = (
                db.query(LoteImportacao)
                .filter(
                    LoteImportacao.escritorio_id == escritorio_id,
                    LoteImportacao.id.in_(lote_ids_ativos),
                )
                .order_by(LoteImportacao.id.desc())
                .all()
            )
        else:
            lotes = []

        q_r11 = db.query(RegistroCredito1100_1500).filter(RegistroCredito1100_1500.escritorio_id == escritorio_id)
        if cnpjs_cadastrados_ativos:
            q_r11 = q_r11.filter(RegistroCredito1100_1500.cnpj.in_(cnpjs_cadastrados_ativos))
        regs_1100_1500 = q_r11.order_by(RegistroCredito1100_1500.id.desc()).all()
    finally:
        db.close()

    with st.sidebar:
        st.markdown("### ⚙️ Filtros e Sessão")
        st.caption(f"🏢 {ctx_escritorio.get('razao_social')} ({ctx_escritorio.get('codigo_escritorio')})")
        comps = ["TODAS"] + sorted({d.competencia for d in docs if d.competencia}, reverse=True)
        comp_sel = st.selectbox("Competência", comps)

        cnpjs_carteira = list(cnpjs_cadastrados_ativos)
        cnpjs_opcoes = [cliente_doc_restrito] if cliente_doc_restrito else (["TODOS"] + cnpjs_carteira)
        cnpj_sel = st.selectbox(
            "Cliente (CPF / CNPJ)",
            cnpjs_opcoes,
            index=0,
            format_func=lambda x: "TODOS" if x == "TODOS" else formatar_cnpj_cpf(x),
            disabled=bool(cliente_doc_restrito),
        )
        if cnpj_sel != "TODOS":
            st_cli_side = verificar_passaporte_cliente(
                session_factory=SessionLocal,
                licenca_model=LicencaPassaporte,
                fatura_model=MensalidadeFatura,
                doc_cliente=cnpj_sel,
                somente_digitos_fn=somente_digitos,
                formatar_doc_fn=formatar_cnpj_cpf,
                dias_tolerancia=5,
                exigir_cadastro=False,
                escritorio_id=escritorio_id,
            )
            if st_cli_side.get("tem_passaporte"):
                if st_cli_side.get("permitido_operar"):
                    st.success(st_cli_side.get("motivo", ""))
                else:
                    st.warning(st_cli_side.get("motivo", ""))
        status_sel = st.selectbox("Status Auditoria", ["TODOS", "CONFORME", "DIVERGENTE"])
        busca_txt = st.text_input("Buscar NF / Emitente / NCM / CFOP", value="").strip().lower()
        st.divider()
        if st.button("🔄 Recalcular Auditoria", use_container_width=True):
            qtd_rec, bloq_rec = auditar_lote_ou_escritorio(
                session_factory=SessionLocal,
                documento_model=DocumentoFiscal,
                item_model=ItemFiscal,
                regra_model=RegraTributaria,
                escritorio_id=escritorio_id,
                usuario_id=usuario_id,
                lote_id=None,
                doc_cliente_restrito=cliente_doc_restrito,
                verificar_passaporte_fn=verificar_passaporte_cliente,
                licenca_model=LicencaPassaporte,
                fatura_model=MensalidadeFatura,
                formatar_doc_fn=formatar_cnpj_cpf,
                tabela_class_trib=tabela_class_trib,
            )
            if bloq_rec:
                st.warning("Alguns documentos não foram recalculados por passaporte/mensalidade:\n- " + "\n- ".join(bloq_rec))
            st.success(f"Auditoria recalculada em {qtd_rec} documento(s).")
            st.rerun()
        if usuario_papel != "CLIENTE":
            with st.expander("🧹 Manutenção de Dados"):
                alvo_limpeza = st.selectbox(
                    "Escopo da Limpeza",
                    ["TODOS"] + cnpjs_carteira,
                    format_func=lambda x: "Todo o Escritório" if x == "TODOS" else f"Apenas {formatar_cnpj_cpf(x)}",
                    key="escopo_limpeza_cpf_cnpj",
                )
                confirmar_limpeza = st.checkbox(
                    "Confirmo que desejo apagar permanentemente os documentos e lotes selecionados",
                    value=False,
                    key="chk_confirmar_limpeza_dados",
                )
                senha_gestor_limpeza = st.text_input(
                    "Senha do Gestor / Admin (quando exigida ou para confirmar)",
                    type="password",
                    value="",
                    key="pwd_gestor_limpeza_dados",
                )
                if st.button("Limpar Docs e Lotes", use_container_width=True, disabled=not confirmar_limpeza):
                    if not _validar_senha_gestor_escritorio(escritorio_id, senha_gestor_limpeza):
                        st.error("Senha do gestor/admin inválida para limpar documentos e lotes.")
                    else:
                        qtd_rem = limpar_dados_escritorio(
                            session_factory=SessionLocal,
                            lote_model=LoteImportacao,
                            documento_model=DocumentoFiscal,
                            item_model=ItemFiscal,
                            escritorio_id=escritorio_id,
                            doc_cliente_alvo=alvo_limpeza,
                        )
                        _registrar_log_auditoria(
                            escritorio_id,
                            usuario_id,
                            usuario_nome,
                            "LIMPEZA_DOCS_LOTES",
                            f"Escopo: {alvo_limpeza} | Docs removidos: {qtd_rem}",
                        )
                        if alvo_limpeza == "TODOS":
                            st.success(f"Documentos e lotes do escritório removidos ({qtd_rem} doc(s)).")
                        else:
                            st.success(f"Removidos {qtd_rem} documento(s) do cliente {formatar_cnpj_cpf(alvo_limpeza)}.")
                        st.rerun()
        if usuario_papel == "CLIENTE" and st.session_state.get("cliente_doc_autenticado"):
            renderizar_secao_troca_senha_cliente(
                session_factory=SessionLocal,
                licenca_model=LicencaPassaporte,
                doc_cliente=st.session_state["cliente_doc_autenticado"],
                somente_digitos_fn=somente_digitos,
            )
        if st.button("Sair", use_container_width=True):
            for k in [
                "usuario_id",
                "escritorio_id",
                "usuario_nome",
                "usuario_papel",
                "cliente_doc_autenticado",
                "cliente_passaporte_codigo",
                "cliente_papel_empresa",
                "cliente_permissoes_func",
                "cli_etapa",
                "cli_passaporte_ctx",
            ]:
                st.session_state.pop(k, None)
            st.rerun()

    itens_por_doc: Dict[int, List[Any]] = {}
    for it in itens:
        itens_por_doc.setdefault(it.documento_id, []).append(it)

    docs_f = docs
    if comp_sel != "TODAS":
        docs_f = [d for d in docs_f if (d.competencia or "").strip() == comp_sel]
    if cnpj_sel != "TODOS":
        cnpj_alvo_d = somente_digitos(cnpj_sel)
        docs_f = [
            d for d in docs_f
            if somente_digitos(d.cnpj_emitente) == cnpj_alvo_d
            or somente_digitos(getattr(d, "cnpj_destinatario", "")) == cnpj_alvo_d
        ]
    if status_sel != "TODOS":
        docs_f = [d for d in docs_f if (d.status_auditoria or "").upper() == status_sel.upper()]
    if busca_txt:
        def _casou_doc_ou_item(d_obj: Any) -> bool:
            if (
                busca_txt in (d_obj.numero_nf or "").lower()
                or busca_txt in (d_obj.nome_emitente or "").lower()
                or busca_txt in somente_digitos(d_obj.cnpj_emitente)
                or busca_txt in somente_digitos(getattr(d_obj, "cnpj_destinatario", ""))
                or busca_txt in (d_obj.chave_acesso or "").lower()
            ):
                return True
            for it_d in itens_por_doc.get(d_obj.id, []):
                if (
                    busca_txt in (it_d.descricao or "").lower()
                    or busca_txt in (it_d.codigo_produto or "").lower()
                    or busca_txt in somente_digitos(it_d.ncm)
                    or busca_txt in somente_digitos(it_d.cfop)
                ):
                    return True
            return False

        docs_f = [d for d in docs_f if _casou_doc_ou_item(d)]

    ids_f = {d.id for d in docs_f}
    itens_f = [it for it in itens if it.documento_id in ids_f]
    if busca_txt and itens_f:
        itens_match_termo = [
            it
            for it in itens_f
            if busca_txt in (it.descricao or "").lower()
            or busca_txt in (it.codigo_produto or "").lower()
            or busca_txt in somente_digitos(it.ncm)
            or busca_txt in somente_digitos(it.cfop)
        ]
        if itens_match_termo:
            itens_f = itens_match_termo

    total_docs = len(docs_f)
    total_nf = sum((to_decimal(d.valor_total_nf, ZERO) for d in docs_f), ZERO)
    total_ibs_cbs_xml = sum(
        (to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO) for d in docs_f),
        ZERO,
    )
    total_ibs_cbs_esp = sum((to_decimal(d.valor_ibs_cbs_esperado, ZERO) for d in docs_f), ZERO)
    qtd_div = sum(1 for d in docs_f if d.status_auditoria == "DIVERGENTE")

    esc_pill = f"{ctx_escritorio.get('codigo_escritorio')} • {ctx_escritorio.get('razao_social')}"
    st.markdown(
        f"""
        <div class="gadfiscal-banner" style="margin-bottom: 1.0rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">GADFISCAL v4.12</span>
                <span class="gadfiscal-pill-amber">IBS / CBS / PIS / COFINS</span>
                <span class="gadfiscal-pill-dark">{_html.escape(esc_pill)}</span>
                <span class="gadfiscal-pill-dark">COMPETÊNCIA: {_html.escape(comp_sel)}</span>
            </div>
            <h1 class="gadfiscal-title">Painel de Auditoria Fiscal</h1>
            <p class="gadfiscal-meta">Operador: <strong>{_html.escape(usuario_nome)}</strong> ({_html.escape(usuario_papel)})</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    k1, k2, k3, k4, k5 = st.columns(5)
    with k1:
        st.markdown(f'<div class="kpi-card kpi-top-blue"><div class="kpi-label">📄 Documentos</div><div class="kpi-value-blue">{total_docs}</div></div>', unsafe_allow_html=True)
    with k2:
        st.markdown(f'<div class="kpi-card kpi-top-purple"><div class="kpi-label">💰 Valor Total NF-e</div><div class="kpi-value-purple">{fmt_brl(total_nf)}</div></div>', unsafe_allow_html=True)
    with k3:
        st.markdown(f'<div class="kpi-card kpi-top-green"><div class="kpi-label">🏛️ IBS + CBS (XML)</div><div class="kpi-value-green">{fmt_brl(total_ibs_cbs_xml)}</div></div>', unsafe_allow_html=True)
    with k4:
        st.markdown(f'<div class="kpi-card kpi-top-amber"><div class="kpi-label">📐 IBS + CBS (Esperado)</div><div class="kpi-value-amber">{fmt_brl(total_ibs_cbs_esp)}</div></div>', unsafe_allow_html=True)
    with k5:
        st.markdown(f'<div class="kpi-card kpi-top-red"><div class="kpi-label">⚠️ Divergentes</div><div class="kpi-value-red">{qtd_div}</div></div>', unsafe_allow_html=True)

    _papel_emp_cli = str(st.session_state.get("cliente_papel_empresa") or "GESTOR").upper()
    _eh_gestor_empresa = (
        usuario_papel == "CLIENTE"
        and bool(cliente_doc_restrito)
        and (
            _papel_emp_cli == "GESTOR"
            or bool(st.session_state.get("cliente_passaporte_codigo"))
        )
    )

    if usuario_papel == "CLIENTE" and cliente_doc_restrito:
        _st_pass_cli = verificar_passaporte_cliente(
            session_factory=SessionLocal,
            licenca_model=LicencaPassaporte,
            fatura_model=MensalidadeFatura,
            doc_cliente=cliente_doc_restrito,
            somente_digitos_fn=somente_digitos,
            formatar_doc_fn=formatar_cnpj_cpf,
            dias_tolerancia=5,
            exigir_cadastro=False,
            escritorio_id=escritorio_id,
        )
        renderizar_resumo_rapido_cliente(
            doc_cliente=cliente_doc_restrito,
            usuario_nome=usuario_nome,
            papel_empresa=_papel_emp_cli,
            eh_gestor_empresa=_eh_gestor_empresa,
            permissoes_func=st.session_state.get("cliente_permissoes_func"),
            docs_filtrados=docs_f,
            lotes_cliente=lotes,
            status_passaporte=_st_pass_cli,
            formatar_doc_fn=formatar_cnpj_cpf,
            fmt_brl_fn=fmt_brl,
        )

    nomes_abas = [
        "📊 Visão Geral",
        "🧾 Auditoria de Itens",
        "⚠️ Divergências e Checklist",
        "💳 Cruzamento XML × SPED",
        "📣 Cobrança e Causa Raiz",
        "📂 Importar XMLs / SPED",
        "📌 Regras Tributárias",
        "📦 Lotes e Exportação",
        "👥 Cadastro de Clientes",
    ]
    mostrar_aba_usuarios_cli = _eh_gestor_empresa
    if mostrar_aba_usuarios_cli:
        nomes_abas.append("👤 Usuários da Empresa")

    nome_aba_equipe_admin = "🏢 Escritórios e Equipe" if is_super_admin else "👥 Equipe do Escritório"
    nome_aba_passaportes_admin = "🎟️ Passaportes e Mensalidades"
    if usuario_papel == "ADMIN":
        nomes_abas.append(nome_aba_equipe_admin)
        nomes_abas.append(nome_aba_passaportes_admin)

    abas_visiveis = obter_abas_visiveis_cliente(
        abas_padrao=nomes_abas,
        usuario_papel=usuario_papel,
        eh_gestor_empresa=_eh_gestor_empresa,
        permissoes_func=st.session_state.get("cliente_permissoes_func"),
    )
    abas = st.tabs(abas_visiveis)
    _idx_por_nome = {nome: i for i, nome in enumerate(abas_visiveis)}

    def _render_aba(nome_aba: str, fn: Callable[[], None]) -> None:
        idx = _idx_por_nome.get(nome_aba)
        if idx is not None:
            with abas[idx]:
                fn()

    def _render_visao_geral() -> None:
        st.markdown('<div class="section-title">Documentos Auditados e Inspeção</div>', unsafe_allow_html=True)
        if docs_f:
            df_d = pd.DataFrame(
                [
                    {
                        "ID": d.id,
                        "NF": d.numero_nf,
                        "Série": d.serie_nf,
                        "Competência": d.competencia,
                        "CNPJ/CPF": formatar_cnpj_cpf(d.cnpj_emitente),
                        "Destinatário": formatar_cnpj_cpf(getattr(d, "cnpj_destinatario", "")),
                        "Emitente": d.nome_emitente,
                        "UF": d.uf_emitente,
                        "CRT": d.crt_emitente,
                        "Valor NF": d.valor_total_nf,
                        "PIS XML": d.valor_pis,
                        "COFINS XML": d.valor_cofins,
                        "IBS+CBS XML": round(float(to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)), 2),
                        "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                        "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                        "Status": d.status_auditoria,
                        "Resumo": d.resumo_auditoria,
                    }
                    for d in docs_f
                ]
            )
            st.dataframe(df_d, use_container_width=True, hide_index=True)

            opcoes_doc = {
                f"NF {d.numero_nf or d.id} — {d.nome_emitente or formatar_cnpj_cpf(d.cnpj_emitente)} ({d.status_auditoria})": d
                for d in docs_f
            }
            sel_doc_lbl = st.selectbox("Inspecionar Documento Selecionado", list(opcoes_doc.keys()))
            doc_ins = opcoes_doc[sel_doc_lbl]
            db_xml = SessionLocal()
            try:
                xml_raw_doc = (
                    db_xml.query(DocumentoFiscal.xml_raw)
                    .filter(DocumentoFiscal.id == doc_ins.id, DocumentoFiscal.escritorio_id == escritorio_id)
                    .scalar()
                ) or ""
            finally:
                db_xml.close()
            itens_doc = [it for it in itens if it.documento_id == doc_ins.id]
            with st.expander(
                f"🔍 Detalhes e Itens da NF {doc_ins.numero_nf} (Chave: {doc_ins.chave_acesso})",
                expanded=doc_ins.status_auditoria == "DIVERGENTE",
            ):
                if itens_doc:
                    st.dataframe(
                        pd.DataFrame(
                            [
                                {
                                    "Item": it.n_item,
                                    "Cód.": it.codigo_produto,
                                    "Descrição": it.descricao,
                                    "NCM": it.ncm,
                                    "CFOP": it.cfop,
                                    "Valor": it.valor_bruto,
                                    "IBS_UF XML": it.valor_ibs_uf_xml,
                                    "IBS_UF Esp.": it.valor_ibs_uf_esperado,
                                    "CBS XML": it.valor_cbs_xml,
                                    "CBS Esp.": it.valor_cbs_esperado,
                                    "PIS XML": it.valor_pis_xml,
                                    "PIS Esp.": it.valor_pis_esperado,
                                    "COFINS XML": it.valor_cofins_xml,
                                    "COFINS Esp.": it.valor_cofins_esperado,
                                    "Status": it.status_item,
                                    "Detalhe": it.detalhe_divergencia,
                                }
                                for it in itens_doc
                            ]
                        ),
                        use_container_width=True,
                        hide_index=True,
                    )
                if doc_ins.status_auditoria == "DIVERGENTE":
                    _renderizar_explicacao_diferencas(doc_ins, itens_doc, regras)
                if xml_raw_doc:
                    st.code(xml_raw_doc[:4000], language="xml")
        else:
            st.info("Nenhum documento encontrado para o filtro atual.")

    def _render_auditoria_itens() -> None:
        st.markdown('<div class="section-title">Auditoria por Item</div>', unsafe_allow_html=True)
        if itens_f:
            mapa_d = {d.id: d for d in docs}
            df_i = pd.DataFrame(
                [
                    {
                        "NF": mapa_d.get(it.documento_id).numero_nf if mapa_d.get(it.documento_id) else "",
                        "Emitente": mapa_d.get(it.documento_id).nome_emitente if mapa_d.get(it.documento_id) else "",
                        "Item": it.n_item,
                        "Produto": it.descricao,
                        "NCM": it.ncm,
                        "CFOP": it.cfop,
                        "Valor Bruto": it.valor_bruto,
                        "CST IBS/CBS": it.cst_ibscbs,
                        "cClassTrib": it.c_class_trib,
                        "CST PIS": it.cst_pis,
                        "PIS XML": it.valor_pis_xml,
                        "PIS Esp.": it.valor_pis_esperado,
                        "CST COFINS": it.cst_cofins,
                        "COFINS XML": it.valor_cofins_xml,
                        "COFINS Esp.": it.valor_cofins_esperado,
                        "IBS+CBS XML": round(float(to_decimal(it.valor_ibs_uf_xml, ZERO) + to_decimal(it.valor_ibs_mun_xml, ZERO) + to_decimal(it.valor_cbs_xml, ZERO)), 2),
                        "IBS+CBS Esp.": round(float(to_decimal(it.valor_ibs_uf_esperado, ZERO) + to_decimal(it.valor_ibs_mun_esperado, ZERO) + to_decimal(it.valor_cbs_esperado, ZERO)), 2),
                        "Status": it.status_item,
                        "Detalhe": it.detalhe_divergencia,
                    }
                    for it in itens_f
                ]
            )
            st.dataframe(df_i, use_container_width=True, hide_index=True)
        else:
            st.info("Nenhum item disponível para o filtro atual.")

    def _render_divergencias_checklist() -> None:
        st.markdown('<div class="section-title">Divergências e Checklist de Fechamento</div>', unsafe_allow_html=True)
        divs = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]
        if not divs:
            st.success("Nenhuma divergência pendente neste recorte.")
        else:
            df_divs = pd.DataFrame(
                [
                    {
                        "NF": d.numero_nf,
                        "Competência": d.competencia,
                        "UF": d.uf_emitente,
                        "Emitente": d.nome_emitente or formatar_cnpj_cpf(d.cnpj_emitente),
                        "CNPJ": d.cnpj_emitente,
                        "Emissão": d.data_emissao.strftime("%d/%m/%Y %H:%M") if d.data_emissao else "",
                        "Valor NF": d.valor_total_nf,
                        "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                        "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                        "Resumo da Divergência": d.resumo_auditoria,
                    }
                    for d in divs
                ]
            )
            st.dataframe(df_divs, use_container_width=True, hide_index=True)

            with st.expander(f"📄 Detalhe por Documento ({len(divs)} nota(s))", expanded=True):
                for d_item in divs:
                    st.markdown(
                        f"**NF {d_item.numero_nf or d_item.id}** — {d_item.nome_emitente or formatar_cnpj_cpf(d_item.cnpj_emitente)} "
                        f"| Comp.: `{d_item.competencia or '--'}` | Valor NF: **{fmt_brl(d_item.valor_total_nf)}** | Dif. IBS/CBS: **{fmt_brl(d_item.diferenca_ibs_cbs)}**"
                    )
                    st.caption(f"Chave: {d_item.chave_acesso} | Resumo: {d_item.resumo_auditoria}")
                    its_d = [it for it in itens if it.documento_id == d_item.id and it.status_item == "DIVERGENTE"]
                    if not its_d:
                        its_d = [it for it in itens if it.documento_id == d_item.id]
                    if its_d:
                        st.dataframe(
                            pd.DataFrame(
                                [
                                    {
                                        "Item": it.n_item,
                                        "Cód.": it.codigo_produto,
                                        "NCM": it.ncm,
                                        "CFOP": it.cfop,
                                        "Valor": it.valor_bruto,
                                        "IBS_UF XML": it.valor_ibs_uf_xml,
                                        "IBS_UF Esp.": it.valor_ibs_uf_esperado,
                                        "IBS_Mun XML": it.valor_ibs_mun_xml,
                                        "CBS XML": it.valor_cbs_xml,
                                        "CBS Esp.": it.valor_cbs_esperado,
                                        "PIS XML": it.valor_pis_xml,
                                        "PIS Esp.": it.valor_pis_esperado,
                                        "COFINS XML": it.valor_cofins_xml,
                                        "COFINS Esp.": it.valor_cofins_esperado,
                                        "Detalhe": it.detalhe_divergencia,
                                    }
                                    for it in its_d
                                ]
                            ),
                            use_container_width=True,
                            hide_index=True,
                        )
                    _renderizar_explicacao_diferencas(d_item, its_d, regras)
                    st.divider()

        st.divider()
        st.markdown("#### Checklist Operacional de Fechamento")
        checks = [
            st.checkbox("XMLs e ZIPs da competência importados e conferidos", value=bool(docs_f)),
            st.checkbox("Regras de IBS/CBS e PIS/COFINS revisadas e recalculadas", value=True),
            st.checkbox("Divergências comunicadas ao cliente / fornecedor (aba Cobrança e Causa Raiz)", value=len(divs) == 0),
            st.checkbox("Créditos SPED EFD-Contribuições conciliados", value=bool(controles)),
        ]
        st.progress(sum(1 for c in checks if c) / len(checks))
        _renderizar_resumo_cst_aliq_motivo(itens_f, tabela_class_trib=tabela_class_trib)
        st.info("Dica: utilize a aba **📣 Cobrança e Causa Raiz** para agrupar ocorrências por causa raiz e gerar mensagens de cobrança via WhatsApp ou E-mail.")

    def _render_cruzamento_xml_sped() -> None:
        st.markdown('<div class="section-title">💳 Créditos PIS/COFINS (XML x SPED — M100/M500/1100/1500)</div>', unsafe_allow_html=True)

        mapa_empresas_nome: Dict[str, str] = {
            somente_digitos(e.cnpj): e.razao_social for e in empresas_cad if somente_digitos(e.cnpj)
        }
        for d in docs:
            cd = somente_digitos(d.cnpj_emitente)
            if cd and d.nome_emitente and cd not in mapa_empresas_nome:
                mapa_empresas_nome[cd] = d.nome_emitente
        for c in controles:
            cd = somente_digitos(c.cnpj)
            if cd and c.nome_empresa and cd not in mapa_empresas_nome:
                mapa_empresas_nome[cd] = c.nome_empresa

        with st.expander("➕ Lançar / Atualizar Controle Mensal de Crédito (PIS / COFINS)", expanded=False):
            with st.form("form_ctrl_sped"):
                fc1, fc2, fc3 = st.columns(3)
                c_comp = fc1.text_input("Competência (AAAA-MM)", value=comp_sel if comp_sel != "TODAS" else "2026-09")
                c_cnpj = fc2.text_input("CNPJ / CPF", value=cliente_doc_restrito or (cnpj_sel if cnpj_sel != "TODOS" else ""))
                c_emp = fc3.text_input("Empresa", value=mapa_empresas_nome.get(somente_digitos(cliente_doc_restrito or cnpj_sel), ""))
                fc4, fc5, fc6 = st.columns(3)
                c_pis = fc4.number_input("Crédito PIS SPED (R$)", min_value=0.0, step=10.0, format="%.2f")
                c_cof = fc5.number_input("Crédito COFINS SPED (R$)", min_value=0.0, step=10.0, format="%.2f")
                c_uti = fc6.number_input("Crédito Utilizado / Compensado (R$)", min_value=0.0, step=10.0, format="%.2f")
                c_obs = st.text_input("Observação", value="")
                if st.form_submit_button("Salvar Controle SPED", type="primary"):
                    cnpj_c = somente_digitos(c_cnpj)
                    comp_c = c_comp.strip()
                    if cliente_doc_restrito and cnpj_c != cliente_doc_restrito:
                        st.error(f"CNPJ fora do escopo permitido ({formatar_cnpj_cpf(cliente_doc_restrito)}).")
                    elif comp_c and cnpj_c:
                        db_s = SessionLocal()
                        try:
                            existente_c = (
                                db_s.query(ControleCreditoMensal)
                                .filter(
                                    ControleCreditoMensal.escritorio_id == escritorio_id,
                                    ControleCreditoMensal.competencia == comp_c,
                                    ControleCreditoMensal.cnpj == cnpj_c,
                                )
                                .first()
                            )
                            if existente_c:
                                existente_c.nome_empresa = c_emp.strip() or existente_c.nome_empresa
                                existente_c.credito_pis_sped = float(c_pis)
                                existente_c.credito_cofins_sped = float(c_cof)
                                existente_c.credito_utilizado_compensado = float(c_uti)
                                existente_c.observacao = c_obs.strip()
                                existente_c.atualizado_em = _utcnow()
                            else:
                                db_s.add(
                                    ControleCreditoMensal(
                                        escritorio_id=escritorio_id,
                                        usuario_id=usuario_id,
                                        competencia=comp_c,
                                        cnpj=cnpj_c,
                                        nome_empresa=c_emp.strip(),
                                        credito_pis_sped=float(c_pis),
                                        credito_cofins_sped=float(c_cof),
                                        credito_utilizado_compensado=float(c_uti),
                                        observacao=c_obs.strip(),
                                    )
                                )
                            db_s.commit()
                        finally:
                            db_s.close()
                        st.success("Controle SPED salvo.")
                        st.rerun()
                    else:
                        st.warning("Informe a Competência (AAAA-MM) e o CNPJ/CPF.")

        with st.expander("🧾 Importar / Lançar Registros 1100 (PIS) e 1500 (COFINS)", expanded=False):
            st.markdown("##### Importar Arquivo (SPED .txt / CSV)")
            arq_1100_1500 = st.file_uploader(
                "Selecione arquivo SPED (.txt) ou planilha (.csv) contendo registros 1100 / 1500",
                type=["txt", "csv"],
                accept_multiple_files=False,
                key="up_reg_1100_1500_file",
            )
            imp_c1, imp_c2 = st.columns(2)
            comp_padrao_1100 = imp_c1.text_input(
                "Competência padrão se ausente no arquivo (AAAA-MM)",
                value=comp_sel if comp_sel != "TODAS" else "2026-09",
                key="imp_1100_comp_padrao",
            )
            cnpj_padrao_1100 = imp_c2.text_input(
                "CNPJ padrão se ausente no arquivo",
                value=cliente_doc_restrito or (cnpj_sel if cnpj_sel != "TODOS" else ""),
                key="imp_1100_cnpj_padrao",
            )
            if st.button("📥 Importar Registros 1100 / 1500 do Arquivo", type="primary", disabled=not arq_1100_1500, key="btn_imp_1100_1500_arq"):
                parsed_1100 = _parsear_registros_1100_1500_arquivo(arq_1100_1500.getvalue())
                cnpj_fb = somente_digitos(cnpj_padrao_1100)
                comp_fb = comp_padrao_1100.strip()
                inseridos_1100 = 0
                bloqueados_1100: List[str] = []
                db_imp11 = SessionLocal()
                try:
                    for item_r in parsed_1100:
                        c_item = (item_r.get("competencia") or comp_fb).strip()
                        doc_item = somente_digitos(item_r.get("cnpj")) or cnpj_fb
                        if not c_item or not doc_item:
                            continue
                        if usuario_papel == "CLIENTE" and cliente_doc_restrito and doc_item != cliente_doc_restrito:
                            bloqueados_1100.append(formatar_cnpj_cpf(doc_item))
                            continue
                        _dup_check = verificar_duplicidade_sped_ou_1100(
                            session_factory=SessionLocal,
                            escritorio_id=escritorio_id,
                            cnpj=doc_item,
                            competencia=c_item,
                            registro=item_r.get("registro", "1100"),
                            per_apuracao=str(item_r.get("per_apuracao", "") or ""),
                            modelo_1100=RegistroCredito1100_1500,
                            somente_digitos_fn=somente_digitos,
                        )
                        if _dup_check.get("duplicado"):
                            st.info(_dup_check["resumo"])
                        apur_f = float(item_r.get("valor_cred_apurado", 0.0))
                        util_f = float(item_r.get("valor_cred_utilizado", 0.0))
                        saldo_f = round(float(to_decimal(apur_f, ZERO) - to_decimal(util_f, ZERO)), 2)
                        db_imp11.add(
                            RegistroCredito1100_1500(
                                escritorio_id=escritorio_id,
                                usuario_id=usuario_id,
                                registro=item_r.get("registro", "1100"),
                                competencia=c_item,
                                cnpj=doc_item,
                                per_apuracao=str(item_r.get("per_apuracao", "") or ""),
                                orig_cred=str(item_r.get("orig_cred", "01") or "01"),
                                valor_cred_apurado=apur_f,
                                valor_cred_utilizado=util_f,
                                saldo_cred_disponivel=saldo_f,
                                observacao=str(item_r.get("observacao") or f"Importado de {arq_1100_1500.name}"),
                            )
                        )
                        inseridos_1100 += 1
                    db_imp11.commit()
                finally:
                    db_imp11.close()
                if bloqueados_1100:
                    st.warning("Registros ignorados por pertencerem a outro CNPJ: " + ", ".join(sorted(set(bloqueados_1100))))
                if inseridos_1100 > 0:
                    st.success(f"{inseridos_1100} registro(s) 1100 / 1500 importado(s) com sucesso.")
                    st.rerun()
                else:
                    st.info("Nenhum registro 1100/1500 encontrado no arquivo (verifique se o arquivo possui linhas 1100/1500 e Competência/CNPJ).")

            st.divider()
            st.markdown("##### Registros 1100 / 1500 Cadastrados")
            if regs_1100_1500:
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "ID": r.id,
                                "Registro": r.registro,
                                "Competência": r.competencia,
                                "CNPJ": formatar_cnpj_cpf(r.cnpj),
                                "Per. Apuração": r.per_apuracao,
                                "Origem": r.orig_cred,
                                "Vl. Apurado": r.valor_cred_apurado,
                                "Vl. Utilizado": r.valor_cred_utilizado,
                                "Saldo Disponível": r.saldo_cred_disponivel,
                                "Obs.": r.observacao,
                            }
                            for r in regs_1100_1500
                        ]
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
            with st.form("form_reg_1100_1500_v412"):
                r11_1, r11_2, r11_3, r11_4 = st.columns(4)
                reg_tipo = r11_1.selectbox("Registro", ["1100 (PIS)", "1500 (COFINS)"])
                reg_comp = r11_2.text_input("Competência (AAAA-MM)", value=comp_sel if comp_sel != "TODAS" else "2026-09", key="r11_comp")
                reg_cnpj = r11_3.text_input("CNPJ", value=cliente_doc_restrito or (cnpj_sel if cnpj_sel != "TODOS" else ""), key="r11_cnpj")
                reg_per = r11_4.text_input("Per. Apuração (MMAAAA)", value="", key="r11_per")
                r11_5, r11_6, r11_7, r11_8 = st.columns(4)
                reg_orig = r11_5.text_input("Origem Crédito (01/02)", value="01", key="r11_orig")
                reg_apur = r11_6.number_input("Crédito Apurado (R$)", min_value=0.0, step=10.0, format="%.2f", key="r11_apur")
                reg_util = r11_7.number_input("Crédito Utilizado (R$)", min_value=0.0, step=10.0, format="%.2f", key="r11_util")
                reg_obs = r11_8.text_input("Observação", value="", key="r11_obs")
                if st.form_submit_button("Salvar Registro 1100 / 1500", type="primary"):
                    cnpj_r11 = somente_digitos(reg_cnpj)
                    if cliente_doc_restrito and cnpj_r11 != cliente_doc_restrito:
                        st.error(f"CNPJ fora do escopo permitido ({formatar_cnpj_cpf(cliente_doc_restrito)}).")
                    elif reg_comp.strip() and cnpj_r11:
                        saldo_disp = round(float(to_decimal(reg_apur, ZERO) - to_decimal(reg_util, ZERO)), 2)
                        db_r11 = SessionLocal()
                        try:
                            db_r11.add(
                                RegistroCredito1100_1500(
                                    escritorio_id=escritorio_id,
                                    usuario_id=usuario_id,
                                    registro="1100" if reg_tipo.startswith("1100") else "1500",
                                    competencia=reg_comp.strip(),
                                    cnpj=cnpj_r11,
                                    per_apuracao=reg_per.strip(),
                                    orig_cred=reg_orig.strip(),
                                    valor_cred_apurado=float(reg_apur),
                                    valor_cred_utilizado=float(reg_util),
                                    saldo_cred_disponivel=saldo_disp,
                                    observacao=reg_obs.strip(),
                                )
                            )
                            db_r11.commit()
                        finally:
                            db_r11.close()
                        st.success("Registro de crédito salvo.")
                        st.rerun()
                    else:
                        st.warning("Informe a Competência e o CNPJ.")

        st.markdown("#### Resumo Executivo por Cliente (Documentos, Divergências e Créditos SPED)")
        df_res_exec_cli = construir_resumo_executivo_clientes(
            docs=docs_f,
            controles=controles,
            empresas_cad=empresas_cad,
            somente_digitos_fn=somente_digitos,
            formatar_doc_fn=formatar_cnpj_cpf,
            fmt_brl_fn=fmt_brl,
        )
        if not df_res_exec_cli.empty:
            st.dataframe(df_res_exec_cli, use_container_width=True, hide_index=True)

        st.markdown("### Conciliação SPED Contribuições × Documentos Fiscais (XML)")

        xml_por_chave: Dict[Tuple[str, str], Dict[str, Decimal]] = {}
        for d in docs_f:
            c_doc = (d.competencia or "").strip()
            cnpj_doc = somente_digitos(d.cnpj_emitente)
            if not c_doc and not cnpj_doc:
                continue
            chave_conc = (c_doc, cnpj_doc)
            if chave_conc not in xml_por_chave:
                xml_por_chave[chave_conc] = {"pis_xml": ZERO, "cofins_xml": ZERO}
            xml_por_chave[chave_conc]["pis_xml"] = q2(xml_por_chave[chave_conc]["pis_xml"] + to_decimal(d.valor_pis, ZERO))
            xml_por_chave[chave_conc]["cofins_xml"] = q2(xml_por_chave[chave_conc]["cofins_xml"] + to_decimal(d.valor_cofins, ZERO))

        ctrl_por_chave: Dict[Tuple[str, str], ControleCreditoMensal] = {}
        for c in controles:
            c_ctrl = (c.competencia or "").strip()
            cnpj_ctrl = somente_digitos(c.cnpj)
            if comp_sel != "TODAS" and c_ctrl != comp_sel:
                continue
            if cnpj_sel != "TODOS" and cnpj_ctrl != somente_digitos(cnpj_sel):
                continue
            ctrl_por_chave[(c_ctrl, cnpj_ctrl)] = c

        todas_chaves = sorted(set(xml_por_chave.keys()) | set(ctrl_por_chave.keys()), reverse=True)
        linhas_conc: List[Dict[str, Any]] = []
        for c_k, cnpj_k in todas_chaves:
            xml_vals = xml_por_chave.get((c_k, cnpj_k), {"pis_xml": ZERO, "cofins_xml": ZERO})
            ctrl_obj = ctrl_por_chave.get((c_k, cnpj_k))

            pis_xml_v = q2(xml_vals["pis_xml"])
            cof_xml_v = q2(xml_vals["cofins_xml"])
            tot_xml_v = q2(pis_xml_v + cof_xml_v)

            pis_sped_v = q2(to_decimal(ctrl_obj.credito_pis_sped, ZERO)) if ctrl_obj else ZERO
            cof_sped_v = q2(to_decimal(ctrl_obj.credito_cofins_sped, ZERO)) if ctrl_obj else ZERO
            tot_sped_v = q2(pis_sped_v + cof_sped_v)
            util_v = q2(to_decimal(ctrl_obj.credito_utilizado_compensado, ZERO)) if ctrl_obj else ZERO
            dif_v = q2(tot_sped_v - tot_xml_v)
            saldo_v = q2(tot_sped_v - util_v)

            nome_emp = (
                (ctrl_obj.nome_empresa if ctrl_obj and ctrl_obj.nome_empresa else "")
                or mapa_empresas_nome.get(cnpj_k, "")
                or formatar_cnpj_cpf(cnpj_k)
            )
            linhas_conc.append(
                {
                    "Competência": c_k,
                    "CNPJ": formatar_cnpj_cpf(cnpj_k),
                    "Empresa": nome_emp,
                    "PIS SPED": float(pis_sped_v),
                    "PIS XML": float(pis_xml_v),
                    "COFINS SPED": float(cof_sped_v),
                    "COFINS XML": float(cof_xml_v),
                    "Total SPED": float(tot_sped_v),
                    "Total XML": float(tot_xml_v),
                    "Dif. (SPED - XML)": float(dif_v),
                    "Utilizado/Comp.": float(util_v),
                    "Saldo / Obs.": (ctrl_obj.observacao if ctrl_obj and ctrl_obj.observacao else f"Saldo: {fmt_brl(saldo_v)}"),
                }
            )

        if linhas_conc:
            st.dataframe(pd.DataFrame(linhas_conc), use_container_width=True, hide_index=True)

        if not ctrl_por_chave:
            st.info("Nenhum controle mensal de crédito SPED carregado para esta competência.")

    def _render_cobranca_causa_raiz() -> None:
        st.markdown('<div class="section-title">Cobrança ao Cliente e Análise de Causa Raiz</div>', unsafe_allow_html=True)

        divs_cr = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]
        pend_rows_cr = [
            {
                "competencia": d.competencia,
                "cnpj": d.cnpj_emitente,
                "cliente_fornecedor": d.nome_emitente or formatar_cnpj_cpf(d.cnpj_emitente),
                "categoria": "Divergência Fiscal",
                "numero_doc": d.numero_nf,
                "resumo_pendencia": d.resumo_auditoria,
                "impacto_rs": abs(float(to_decimal(d.diferenca_ibs_cbs, ZERO))),
            }
            for d in divs_cr
        ]

        st.markdown("#### 1. Gerador de Cobrança ao Cliente")
        c_cob1, c_cob2, c_cob3 = st.columns(3)
        nome_cli_cob = c_cob1.text_input("Nome do Cliente / Destinatário", value=usuario_nome, key="cob_nome_cliente")
        prazo_cob = c_cob2.text_input("Prazo de retorno", value="até amanhã às 17h", key="cob_prazo")
        apenas_com_imp = c_cob3.checkbox("Filtrar apenas pendências com impacto > R$ 0,00", value=False, key="cob_apenas_imp")

        df_pend_cr = pd.DataFrame(pend_rows_cr)
        if not df_pend_cr.empty and apenas_com_imp:
            df_pend_cr = df_pend_cr[df_pend_cr["impacto_rs"] > 0.0]

        pacote_cr = gerar_cobranca_cliente(
            df_pend_cr,
            nome_cliente=nome_cli_cob.strip() or usuario_nome,
            cnpj=cnpj_sel,
            competencia=comp_sel,
            prazo_envio=prazo_cob.strip() or "até amanhã às 17h",
        )
        if not pacote_cr["tem_pendencia"]:
            st.success("Nenhuma pendência de cobrança neste recorte.")
        else:
            st.dataframe(pacote_cr["df_exportacao"], use_container_width=True, hide_index=True)
            c_wa, c_em = st.columns(2)
            with c_wa:
                st.markdown("**Mensagem WhatsApp**")
                st.code(pacote_cr["msg_whatsapp"], language="text")
            with c_em:
                st.markdown("**Mensagem E-mail**")
                st.code(pacote_cr["msg_email"], language="text")

            df_exp_cob = pacote_cr.get("df_exportacao")
            if isinstance(df_exp_cob, pd.DataFrame) and not df_exp_cob.empty:
                st.markdown("#### Exportação Pronta da Cobrança")
                _nome_cli_txt = nome_cli_cob.strip() or usuario_nome
                _prazo_txt = prazo_cob.strip() or "até amanhã às 17h"
                _wa_txt = str(pacote_cr.get("msg_whatsapp", ""))
                _em_txt = str(pacote_cr.get("msg_email", ""))
                _resumo_txt_cob = (
                    f"RESUMO DE COBRANCA - {_nome_cli_txt}\n"
                    f"CNPJ: {cnpj_sel} | Competencia: {comp_sel} | Prazo: {_prazo_txt}\n\n"
                    f"--- WHATSAPP ---\n{_wa_txt}\n\n"
                    f"--- E-MAIL ---\n{_em_txt}\n"
                )
                ec1, ec2, ec3 = st.columns(3)
                with ec1:
                    st.download_button(
                        "⬇️ Baixar Cobrança (CSV)",
                        data=df_exp_cob.to_csv(index=False).encode("utf-8-sig"),
                        file_name=f"cobranca_pendencias_{comp_sel}_{cnpj_sel}.csv",
                        mime="text/csv",
                        key="btn_dl_cobranca_csv",
                    )
                with ec2:
                    st.download_button(
                        "⬇️ Baixar Cobrança (Consolidado)",
                        data=_exportar_xlsx({"Cobranca_Pendencias": df_exp_cob}),
                        file_name=f"cobranca_pendencias_{comp_sel}_{cnpj_sel}.xlsx" if OPENPYXL_AVAILABLE else f"cobranca_pendencias_{comp_sel}_{cnpj_sel}.csv",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if OPENPYXL_AVAILABLE else "text/csv",
                        key="btn_dl_cobranca_xlsx",
                    )
                with ec3:
                    st.download_button(
                        "⬇️ Baixar Mensagens (TXT)",
                        data=_resumo_txt_cob.encode("utf-8"),
                        file_name=f"mensagens_cobranca_{comp_sel}_{cnpj_sel}.txt",
                        mime="text/plain",
                        key="btn_dl_cobranca_txt",
                    )

        st.divider()
        st.markdown("#### 2. Agrupamento por Causa Raiz (Itens PIS/COFINS e Divergências)")
        tol_cruz_cr = st.number_input("Tolerância de divergência (R$)", min_value=0.0, max_value=100.0, value=0.05, step=0.01, format="%.2f", key="cr_tol")
        mapa_d_cr = {d.id: d for d in docs_f}
        df_it_cr = pd.DataFrame(
            [
                {
                    "fornecedor": (mapa_d_cr.get(it.documento_id).nome_emitente if mapa_d_cr.get(it.documento_id) else "") or "Não informado",
                    "cnpj_emitente": (mapa_d_cr.get(it.documento_id).cnpj_emitente if mapa_d_cr.get(it.documento_id) else ""),
                    "cst_pis": it.cst_pis,
                    "cst_cofins": it.cst_cofins,
                    "cfop": it.cfop,
                    "valor_pis_xml": it.valor_pis_xml,
                    "valor_pis_esperado": it.valor_pis_esperado,
                    "valor_cofins_xml": it.valor_cofins_xml,
                    "valor_cofins_esperado": it.valor_cofins_esperado,
                }
                for it in itens_f
            ]
        )
        res_cruz_cr = cruzar_e_agrupar_xml_sped(df_it_cr, pd.DataFrame(), tolerancia_rs=float(tol_cruz_cr))
        df_agrup_cr = res_cruz_cr.get("agrupamento_itens")
        if df_agrup_cr is not None and not df_agrup_cr.empty:
            st.dataframe(df_agrup_cr, use_container_width=True, hide_index=True)
        else:
            st.info("Nenhuma divergência de item agrupada para os filtros atuais.")

    def _render_importar_xmls_sped() -> None:
        st.markdown('<div class="section-title">Importar XMLs (NF-e / NFC-e / ZIP) ou SPED EFD-Contribuições</div>', unsafe_allow_html=True)

        if usuario_papel == "CLIENTE" and cliente_doc_restrito:
            _check_cli_up = verificar_passaporte_cliente(
                session_factory=SessionLocal,
                licenca_model=LicencaPassaporte,
                fatura_model=MensalidadeFatura,
                doc_cliente=cliente_doc_restrito,
                somente_digitos_fn=somente_digitos,
                formatar_doc_fn=formatar_cnpj_cpf,
                dias_tolerancia=5,
                exigir_cadastro=False,
                escritorio_id=escritorio_id,
            )
            if not _check_cli_up.get("permitido_operar", True):
                st.error(
                    f"Importação de XMLs bloqueada: {_check_cli_up.get('motivo', 'passaporte/mensalidade pendente')}. "
                    "Regularize o passaporte/mensalidade para enviar novos XMLs."
                )
                return

        if usuario_papel == "CLIENTE":
            perm_ok_up = _checar_permissao_segura(
                chave_permissao="importar_xml",
                usuario_papel=usuario_papel,
                papel_empresa=str(st.session_state.get("cliente_papel_empresa") or ""),
                permissoes_func=st.session_state.get("cliente_permissoes_func"),
                eh_gestor_empresa=_eh_gestor_empresa,
            )
            if not perm_ok_up:
                st.warning(
                    "Seu usuário na empresa não possui permissão para **Importar XMLs**. "
                    "Solicite ao Gestor da Empresa a liberação dessa permissão."
                )
                return

        uploads = st.file_uploader(
            "Selecione um ou mais arquivos (.xml, .zip)",
            type=["xml", "zip"],
            accept_multiple_files=True,
        )
        if uploads:
            pares_xml = extrair_xmls_upload(uploads)
            st.write(f"Arquivos XML detectados: **{len(pares_xml)}**")

            col_btn, col_proc = st.columns([1.3, 3.7], vertical_alignment="center")
            with col_btn:
                clicou_processar = st.button("🚀 Processar e Persistir XMLs", type="primary")
            with col_proc:
                indicador_proc = st.empty()

            if clicou_processar:
                total_pares = len(pares_xml)
                indicador_proc.markdown(
                    f'<div class="gdf-proc-inline"><span class="gdf-spinner-ico"></span>'
                    f'<span>Processando 0 de {total_pares} XML(s)...</span></div>',
                    unsafe_allow_html=True,
                )

                mapa_cad_lote: Dict[str, Any] = {}
                try:
                    db_mc = SessionLocal()
                    try:
                        for emp_m in db_mc.query(EmpresaCadastro).filter(EmpresaCadastro.escritorio_id == escritorio_id).all():
                            c_m = somente_digitos(getattr(emp_m, "cnpj", ""))
                            if c_m:
                                mapa_cad_lote[c_m] = emp_m
                    finally:
                        db_mc.close()
                except Exception:
                    mapa_cad_lote = {}

                docs_ok: List[Dict[str, Any]] = []
                falhas_xml: List[str] = []
                bloqueados_licenca: List[str] = []
                for idx_x, (nome_a, raw_x) in enumerate(pares_xml, start=1):
                    if idx_x == 1 or idx_x % 15 == 0 or idx_x == total_pares:
                        indicador_proc.markdown(
                            f'<div class="gdf-proc-inline"><span class="gdf-spinner-ico"></span>'
                            f'<span>Processando {idx_x} de {total_pares} XML(s)...</span></div>',
                            unsafe_allow_html=True,
                        )

                    p = parsear_xml_nfe(raw_x, regras, tabela_class_trib=tabela_class_trib)
                    if p and p.get("chave_acesso"):
                        val_cli = identificar_e_validar_xml_por_cadastro(
                            doc_parseado=p,
                            session_factory=SessionLocal,
                            empresa_model=EmpresaCadastro,
                            licenca_model=LicencaPassaporte,
                            fatura_model=MensalidadeFatura,
                            escritorio_id=escritorio_id,
                            somente_digitos_fn=somente_digitos,
                            formatar_doc_fn=formatar_cnpj_cpf,
                            verificar_passaporte_fn=verificar_passaporte_cliente,
                            exigir_cadastro_cliente=(usuario_papel != "CLIENTE"),
                            doc_cliente_restrito=cliente_doc_restrito,
                            mapa_cadastros_precarregado=mapa_cad_lote,
                        )
                        if not val_cli.get("permitido", True):
                            bloqueados_licenca.append(f"{nome_a}: {val_cli.get('motivo', 'Bloqueado')}")
                            continue
                        docs_ok.append(p)
                    else:
                        falhas_xml.append(nome_a)

                if bloqueados_licenca:
                    st.warning("XMLs bloqueados por validação de cliente/passaporte:\n- " + "\n- ".join(bloqueados_licenca[:10]))

                if docs_ok:
                    indicador_proc.markdown(
                        f'<div class="gdf-proc-inline"><span class="gdf-spinner-ico"></span>'
                        f'<span>Salvando {len(docs_ok)} documento(s) no banco...</span></div>',
                        unsafe_allow_html=True,
                    )
                    _doc_ctx_persist = cliente_doc_restrito
                    res = persistir_lote_e_documentos(
                        session_factory=SessionLocal,
                        lote_model=LoteImportacao,
                        documento_model=DocumentoFiscal,
                        item_model=ItemFiscal,
                        escritorio_id=escritorio_id,
                        usuario_id=usuario_id,
                        nome_lote=", ".join(getattr(u, "name", "upload") for u in uploads)[:220],
                        docs_parseados=docs_ok,
                        doc_cliente_contexto=_doc_ctx_persist,
                    )
                    try:
                        auditar_lote_ou_escritorio(
                            session_factory=SessionLocal,
                            documento_model=DocumentoFiscal,
                            item_model=ItemFiscal,
                            regra_model=RegraTributaria,
                            escritorio_id=escritorio_id,
                            usuario_id=usuario_id,
                            lote_id=res.get("lote_id"),
                            doc_cliente_restrito=cliente_doc_restrito,
                            verificar_passaporte_fn=verificar_passaporte_cliente,
                            licenca_model=LicencaPassaporte,
                            fatura_model=MensalidadeFatura,
                            formatar_doc_fn=formatar_cnpj_cpf,
                            tabela_class_trib=tabela_class_trib,
                        )
                    except Exception:
                        pass
                    _registrar_log_auditoria(
                        escritorio_id,
                        usuario_id,
                        usuario_nome,
                        "IMPORTAR_XML",
                        f"Lote #{res.get('lote_id')} | Inseridos: {res.get('inseridos')} | Atualizados: {res.get('atualizados')} | Ignorados: {res.get('ignorados')}",
                        doc_cliente=cliente_doc_restrito or (somente_digitos(docs_ok[0].get("cnpj_emitente")) if docs_ok else ""),
                    )
                    msg_res = f"Concluído! Inseridos: {res['inseridos']} | Atualizados: {res['atualizados']}"
                    if res.get("ignorados"):
                        msg_res += f" | Ignorados (outro CNPJ/CPF): {res['ignorados']}"
                    if res.get("lote_reaproveitado"):
                        msg_res += f" | Lote #{res['lote_id']} reaproveitado (sem duplicar lote)"
                    indicador_proc.markdown(
                        '<div class="gdf-proc-inline gdf-proc-done"><span>✅ Concluído</span></div>',
                        unsafe_allow_html=True,
                    )
                    st.success(msg_res)
                    if falhas_xml:
                        st.warning(f"Arquivos ignorados por não serem XML NF-e/NFC-e válidos: {len(falhas_xml)}")
                    st.rerun()
                else:
                    indicador_proc.markdown(
                        '<div class="gdf-proc-inline gdf-proc-warn"><span>⚠️ Nenhum XML válido</span></div>',
                        unsafe_allow_html=True,
                    )
                    st.error("Nenhum XML válido encontrado nos arquivos enviados.")

        st.divider()
        st.markdown("#### Importar SPED EFD-Contribuições (.txt)")
        sped_up = st.file_uploader("Selecione o arquivo SPED EFD-Contribuições (.txt)", type=["txt"], key="sped_txt_up")
        if sped_up and st.button("📥 Processar SPED e Atualizar Controle de Crédito", type="primary"):
            dados_sp = parsear_sped_efd_contribuicoes(sped_up.getvalue())
            st.json(dados_sp)
            if dados_sp.get("cnpj") and dados_sp.get("competencia"):
                cnpj_sp_limpo = somente_digitos(dados_sp["cnpj"])
                if usuario_papel == "CLIENTE" and cliente_doc_restrito and cnpj_sp_limpo != cliente_doc_restrito:
                    st.error(
                        f"Este arquivo SPED pertence ao CNPJ {formatar_cnpj_cpf(cnpj_sp_limpo)}, "
                        f"mas sua sessão está restrita ao cliente {formatar_cnpj_cpf(cliente_doc_restrito)}."
                    )
                else:
                    db_sp = SessionLocal()
                    try:
                        _dup_sp = verificar_duplicidade_sped_ou_1100(
                            session_factory=SessionLocal,
                            escritorio_id=escritorio_id,
                            cnpj=cnpj_sp_limpo,
                            competencia=dados_sp["competencia"],
                            modelo_controle=ControleCreditoMensal,
                            somente_digitos_fn=somente_digitos,
                        )
                        if _dup_sp.get("duplicado"):
                            st.info(_dup_sp["resumo"])
                        existe_sp = (
                            db_sp.query(ControleCreditoMensal)
                            .filter(
                                ControleCreditoMensal.escritorio_id == escritorio_id,
                                ControleCreditoMensal.competencia == dados_sp["competencia"],
                                ControleCreditoMensal.cnpj == cnpj_sp_limpo,
                            )
                            .first()
                        )
                        if existe_sp:
                            existe_sp.nome_empresa = dados_sp.get("nome_empresa") or existe_sp.nome_empresa
                            existe_sp.credito_pis_sped = float(dados_sp["credito_pis_sped"])
                            existe_sp.credito_cofins_sped = float(dados_sp["credito_cofins_sped"])
                            existe_sp.observacao = f"Importado de {sped_up.name}"
                            existe_sp.atualizado_em = _utcnow()
                        else:
                            db_sp.add(
                                ControleCreditoMensal(
                                    escritorio_id=escritorio_id,
                                    usuario_id=usuario_id,
                                    competencia=dados_sp["competencia"],
                                    cnpj=cnpj_sp_limpo,
                                    nome_empresa=dados_sp.get("nome_empresa", ""),
                                    credito_pis_sped=float(dados_sp["credito_pis_sped"]),
                                    credito_cofins_sped=float(dados_sp["credito_cofins_sped"]),
                                    credito_utilizado_compensado=0.0,
                                    observacao=f"Importado de {sped_up.name}",
                                )
                            )
                        db_sp.commit()
                    finally:
                        db_sp.close()
                    _registrar_log_auditoria(
                        escritorio_id,
                        usuario_id,
                        usuario_nome,
                        "IMPORTAR_SPED",
                        f"Arquivo {sped_up.name} | CNPJ {formatar_cnpj_cpf(cnpj_sp_limpo)} | Comp. {dados_sp['competencia']}",
                        doc_cliente=cnpj_sp_limpo,
                    )
                    st.success("Controle mensal atualizado com os créditos do SPED.")
                    st.rerun()

    def _render_regras_tributarias() -> None:
        st.markdown('<div class="section-title">Regras Tributárias Configuráveis</div>', unsafe_allow_html=True)
        if regras:
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "ID": r.id,
                            "Prioridade": r.prioridade,
                            "Nome": r.nome_regra,
                            "Ativa": r.ativa,
                            "CRT": r.crt_emitente,
                            "CNPJ": formatar_cnpj_cpf(r.cnpj_emitente),
                            "CFOP": r.cfop,
                            "NCM Prefixo": r.ncm_prefixo,
                            "IBS UF %": r.aliq_ibs_uf_esperada,
                            "IBS Mun %": r.aliq_ibs_mun_esperada,
                            "CBS %": r.aliq_cbs_esperada,
                            "PIS %": r.aliq_pis_esperada,
                            "COFINS %": r.aliq_cofins_esperada,
                        }
                        for r in regras
                    ]
                ),
                use_container_width=True,
                hide_index=True,
            )

        pode_gerenciar_regras = usuario_papel == "ADMIN" or (
            usuario_papel == "CLIENTE"
            and _checar_permissao_segura(
                chave_permissao="gerenciar_regras",
                usuario_papel=usuario_papel,
                papel_empresa=str(st.session_state.get("cliente_papel_empresa") or ""),
                permissoes_func=st.session_state.get("cliente_permissoes_func"),
                eh_gestor_empresa=_eh_gestor_empresa,
            )
        )

        if pode_gerenciar_regras:
            cnpj_regra_padrao = formatar_cnpj_cpf(cliente_doc_restrito) if cliente_doc_restrito else ""
            with st.form("form_nova_regra_v412"):
                st.markdown("#### Nova Regra Tributária")
                r1, r2, r3 = st.columns(3)
                nome_r = r1.text_input("Nome da Regra *")
                prio_r = r2.number_input("Prioridade", min_value=1, max_value=9999, value=50)
                crt_r = r3.text_input("CRT Emitente (ex.: 1, 3)", value="")
                r4, r5, r6 = st.columns(3)
                cnpj_r = r4.text_input("CNPJ Emitente (opcional)", value=cnpj_regra_padrao)
                cfop_r = r5.text_input("CFOP (opcional)", value="")
                ncm_r = r6.text_input("Prefixo NCM (opcional)", value="")
                a1, a2, a3, a4, a5 = st.columns(5)
                ibs_uf_r = a1.number_input("IBS UF %", min_value=0.0, max_value=100.0, value=0.0, step=0.05, format="%.2f")
                ibs_mun_r = a2.number_input("IBS Mun %", min_value=0.0, max_value=100.0, value=0.0, step=0.05, format="%.2f")
                cbs_r = a3.number_input("CBS %", min_value=0.0, max_value=100.0, value=0.0, step=0.05, format="%.2f")
                pis_r = a4.number_input("PIS %", min_value=0.0, max_value=100.0, value=0.0, step=0.05, format="%.2f")
                cof_r = a5.number_input("COFINS %", min_value=0.0, max_value=100.0, value=0.0, step=0.05, format="%.2f")
                obs_r = st.text_input("Observação", value="")
                if st.form_submit_button("Salvar Regra", type="primary"):
                    if nome_r.strip():
                        cnpj_r_limpo = somente_digitos(cnpj_r)
                        db_r = SessionLocal()
                        try:
                            db_r.add(
                                RegraTributaria(
                                    escritorio_id=escritorio_id,
                                    usuario_id=usuario_id,
                                    nome_regra=nome_r.strip(),
                                    ativa=True,
                                    prioridade=int(prio_r),
                                    crt_emitente=crt_r.strip(),
                                    cnpj_emitente=cnpj_r_limpo,
                                    cfop=somente_digitos(cfop_r),
                                    ncm_prefixo=somente_digitos(ncm_r),
                                    aliq_ibs_uf_esperada=float(ibs_uf_r),
                                    aliq_ibs_mun_esperada=float(ibs_mun_r),
                                    aliq_cbs_esperada=float(cbs_r),
                                    aliq_pis_esperada=float(pis_r),
                                    aliq_cofins_esperada=float(cof_r),
                                    observacao=obs_r.strip(),
                                )
                            )
                            db_r.commit()
                        finally:
                            db_r.close()
                        _registrar_log_auditoria(
                            escritorio_id,
                            usuario_id,
                            usuario_nome,
                            "CRIAR_REGRA",
                            f"Regra '{nome_r.strip()}' | Prioridade {int(prio_r)}",
                            doc_cliente=cliente_doc_restrito or cnpj_r_limpo,
                        )
                        st.success("Regra salva.")
                        st.rerun()
                    else:
                        st.warning("Informe o nome da regra.")

            if regras:
                st.divider()
                st.markdown("#### Ativar / Desativar ou Excluir Regra Existente")
                mapa_regras_adm = {
                    f"#{r.id} — {r.nome_regra} [{'ATIVA' if r.ativa else 'INATIVA'}] (Prio {r.prioridade})": r
                    for r in regras
                }
                reg_sel_lbl = st.selectbox("Selecionar Regra", list(mapa_regras_adm.keys()), key="sel_regra_adm_v412")
                reg_sel_obj = mapa_regras_adm[reg_sel_lbl]
                ra1, ra2 = st.columns(2)
                with ra1:
                    if st.button("🔄 Alternar Ativa / Inativa", use_container_width=True, key="btn_toggle_regra_v412"):
                        db_tr = SessionLocal()
                        try:
                            obj_tr = db_tr.query(RegraTributaria).filter(
                                RegraTributaria.id == reg_sel_obj.id,
                                RegraTributaria.escritorio_id == escritorio_id,
                            ).first()
                            if obj_tr:
                                obj_tr.ativa = not bool(obj_tr.ativa)
                                db_tr.commit()
                        finally:
                            db_tr.close()
                        _registrar_log_auditoria(
                            escritorio_id,
                            usuario_id,
                            usuario_nome,
                            "ALTERAR_REGRA",
                            f"Regra #{reg_sel_obj.id} ({reg_sel_obj.nome_regra}) status alterado",
                            doc_cliente=cliente_doc_restrito or somente_digitos(reg_sel_obj.cnpj_emitente),
                        )
                        st.rerun()
                with ra2:
                    if st.button("🗑️ Excluir Regra", use_container_width=True, key="btn_del_regra_v412"):
                        db_dr = SessionLocal()
                        try:
                            db_dr.query(RegraTributaria).filter(
                                RegraTributaria.id == reg_sel_obj.id,
                                RegraTributaria.escritorio_id == escritorio_id,
                            ).delete(synchronize_session=False)
                            db_dr.commit()
                        finally:
                            db_dr.close()
                        _registrar_log_auditoria(
                            escritorio_id,
                            usuario_id,
                            usuario_nome,
                            "EXCLUIR_REGRA",
                            f"Regra #{reg_sel_obj.id} ({reg_sel_obj.nome_regra}) excluída",
                            doc_cliente=cliente_doc_restrito or somente_digitos(reg_sel_obj.cnpj_emitente),
                        )
                        st.rerun()

            if usuario_papel == "ADMIN":
                st.divider()
                renderizar_painel_ibscbs_48h(
                    session_factory=SessionLocal,
                    fonte_model=FonteAtualizacaoTributaria,
                    escritorio_id=escritorio_id,
                    usuario_id=usuario_id,
                    registrar_log_fn=_registrar_log_auditoria,
                    usuario_nome=usuario_nome,
                )

    def _render_lotes_exportacao() -> None:
        st.markdown('<div class="section-title">Lotes Importados e Exportação</div>', unsafe_allow_html=True)
        if lotes:
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "Lote": l.id,
                            "Arquivo": l.nome_arquivo,
                            "Competência": l.competencia_alvo or "",
                            "Documentos": l.total_documentos,
                            "Itens": l.total_itens,
                            "Divergências": l.total_divergencias,
                            "Valor Total": l.valor_total_nf,
                            "Status": l.status,
                            "Data": l.criado_em.strftime("%d/%m/%Y %H:%M") if l.criado_em else "",
                        }
                        for l in lotes
                    ]
                ),
                use_container_width=True,
                hide_index=True,
            )
            pode_excluir_lote = (
                usuario_papel == "ADMIN"
                or (
                    usuario_papel == "CLIENTE"
                    and _checar_permissao_segura(
                        chave_permissao="excluir_lote",
                        usuario_papel=usuario_papel,
                        papel_empresa=str(st.session_state.get("cliente_papel_empresa") or ""),
                        permissoes_func=st.session_state.get("cliente_permissoes_func"),
                        eh_gestor_empresa=_eh_gestor_empresa,
                    )
                )
            )
            if pode_excluir_lote:
                mapa_lotes = {f"Lote #{l.id} — {l.nome_arquivo} ({l.total_documentos} doc(s))": l.id for l in lotes}
                lote_del_lbl = st.selectbox("Selecionar Lote para Excluir", list(mapa_lotes.keys()))
                senha_gestor_lote = st.text_input(
                    "Senha do Gestor / Admin (para excluir lote)",
                    type="password",
                    value="",
                    key="pwd_gestor_excluir_lote",
                )
                if st.button("🗑️ Excluir Lote Selecionado"):
                    if not _validar_senha_gestor_escritorio(escritorio_id, senha_gestor_lote):
                        st.error("Senha do gestor/admin inválida para excluir o lote.")
                    else:
                        lid_sel = mapa_lotes[lote_del_lbl]
                        excluir_lote_escritorio(
                            session_factory=SessionLocal,
                            lote_model=LoteImportacao,
                            documento_model=DocumentoFiscal,
                            item_model=ItemFiscal,
                            escritorio_id=escritorio_id,
                            lote_id=lid_sel,
                        )
                        _registrar_log_auditoria(
                            escritorio_id,
                            usuario_id,
                            usuario_nome,
                            "EXCLUIR_LOTE",
                            f"Lote #{lid_sel} ({lote_del_lbl}) excluído",
                            doc_cliente=cliente_doc_restrito,
                        )
                        st.success("Lote excluído.")
                        st.rerun()

                st.divider()
                st.markdown("#### Excluir Todos os Lotes de Uma Vez")
                confirmar_todos_lotes = st.checkbox(
                    f"Confirmo a exclusão definitiva de TODOS os {len(lotes)} lote(s) deste recorte e seus documentos/itens vinculados.",
                    value=False,
                    key="chk_confirmar_excluir_todos_lotes",
                )
                senha_gestor_todos_lotes = st.text_input(
                    "Senha do Gestor / Admin (para excluir todos os lotes)",
                    type="password",
                    value="",
                    key="pwd_gestor_excluir_todos_lotes",
                )
                if st.button(
                    "🔥 Excluir Todos os Lotes",
                    type="primary",
                    disabled=not confirmar_todos_lotes,
                    key="btn_excluir_todos_lotes_app",
                ):
                    if not _validar_senha_gestor_escritorio(escritorio_id, senha_gestor_todos_lotes):
                        st.error("Senha do gestor/admin inválida para excluir todos os lotes.")
                    else:
                        qtd_lotes_rem = 0
                        db_del_all = SessionLocal()
                        try:
                            lote_ids_all = [l.id for l in lotes if getattr(l, "id", None) is not None]
                            if cliente_doc_restrito:
                                docs_alvo_all = (
                                    db_del_all.query(DocumentoFiscal)
                                    .filter(
                                        DocumentoFiscal.escritorio_id == escritorio_id,
                                        or_(
                                            DocumentoFiscal.cnpj_emitente == cliente_doc_restrito,
                                            DocumentoFiscal.cnpj_destinatario == cliente_doc_restrito,
                                        ),
                                    )
                                    .all()
                                )
                                doc_ids_all = [d.id for d in docs_alvo_all]
                                if doc_ids_all:
                                    db_del_all.query(ItemFiscal).filter(
                                        ItemFiscal.escritorio_id == escritorio_id,
                                        ItemFiscal.documento_id.in_(doc_ids_all),
                                    ).delete(synchronize_session=False)
                                    db_del_all.query(DocumentoFiscal).filter(
                                        DocumentoFiscal.escritorio_id == escritorio_id,
                                        DocumentoFiscal.id.in_(doc_ids_all),
                                    ).delete(synchronize_session=False)
                                for lid_a in lote_ids_all:
                                    rest_a = (
                                        db_del_all.query(DocumentoFiscal)
                                        .filter(
                                            DocumentoFiscal.escritorio_id == escritorio_id,
                                            DocumentoFiscal.lote_id == lid_a,
                                        )
                                        .count()
                                    )
                                    if rest_a == 0:
                                        qtd_lotes_rem += (
                                            db_del_all.query(LoteImportacao)
                                            .filter(
                                                LoteImportacao.escritorio_id == escritorio_id,
                                                LoteImportacao.id == lid_a,
                                            )
                                            .delete(synchronize_session=False)
                                        )
                            else:
                                doc_ids_all = (
                                    [
                                        r[0]
                                        for r in db_del_all.query(DocumentoFiscal.id)
                                        .filter(
                                            DocumentoFiscal.escritorio_id == escritorio_id,
                                            DocumentoFiscal.lote_id.in_(lote_ids_all),
                                        )
                                        .all()
                                    ]
                                    if lote_ids_all
                                    else []
                                )
                                if doc_ids_all:
                                    db_del_all.query(ItemFiscal).filter(
                                        ItemFiscal.escritorio_id == escritorio_id,
                                        ItemFiscal.documento_id.in_(doc_ids_all),
                                    ).delete(synchronize_session=False)
                                if lote_ids_all:
                                    db_del_all.query(DocumentoFiscal).filter(
                                        DocumentoFiscal.escritorio_id == escritorio_id,
                                        DocumentoFiscal.lote_id.in_(lote_ids_all),
                                    ).delete(synchronize_session=False)
                                    qtd_lotes_rem = (
                                        db_del_all.query(LoteImportacao)
                                        .filter(
                                            LoteImportacao.escritorio_id == escritorio_id,
                                            LoteImportacao.id.in_(lote_ids_all),
                                        )
                                        .delete(synchronize_session=False)
                                    )
                            db_del_all.commit()
                        except Exception as exc_all:
                            db_del_all.rollback()
                            st.error(f"Erro ao excluir todos os lotes: {exc_all}")
                            qtd_lotes_rem = -1
                        finally:
                            db_del_all.close()

                        if qtd_lotes_rem >= 0:
                            _registrar_log_auditoria(
                                escritorio_id,
                                usuario_id,
                                usuario_nome,
                                "EXCLUIR_TODOS_LOTES",
                                f"Excluídos {qtd_lotes_rem} lote(s) de uma vez",
                                doc_cliente=cliente_doc_restrito,
                            )
                            st.cache_data.clear()
                            st.success(f"{qtd_lotes_rem} lote(s) removido(s) com sucesso.")
                            st.rerun()

        df_docs_exp = pd.DataFrame(
            [
                {
                    "NF": d.numero_nf,
                    "Competência": d.competencia,
                    "CNPJ": d.cnpj_emitente,
                    "Destinatário": getattr(d, "cnpj_destinatario", ""),
                    "Emitente": d.nome_emitente,
                    "Valor NF": d.valor_total_nf,
                    "IBS+CBS XML": round(float(to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)), 2),
                    "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                    "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                    "Status": d.status_auditoria,
                    "Resumo": d.resumo_auditoria,
                }
                for d in docs_f
            ]
        )
        df_itens_exp = pd.DataFrame(
            [
                {
                    "Documento ID": it.documento_id,
                    "Item": it.n_item,
                    "Produto": it.descricao,
                    "NCM": it.ncm,
                    "CFOP": it.cfop,
                    "Valor Bruto": it.valor_bruto,
                    "PIS XML": it.valor_pis_xml,
                    "PIS Esp.": it.valor_pis_esperado,
                    "COFINS XML": it.valor_cofins_xml,
                    "COFINS Esp.": it.valor_cofins_esperado,
                    "IBS_UF XML": it.valor_ibs_uf_xml,
                    "IBS_UF Esp.": it.valor_ibs_uf_esperado,
                    "CBS XML": it.valor_cbs_xml,
                    "CBS Esp.": it.valor_cbs_esperado,
                    "Status": it.status_item,
                    "Detalhe": it.detalhe_divergencia,
                }
                for it in itens_f
            ]
        )
        nome_exp = f"auditoria_gadfiscal_{comp_sel}_{cnpj_sel}.xlsx" if OPENPYXL_AVAILABLE else f"auditoria_gadfiscal_{comp_sel}_{cnpj_sel}.csv"
        st.download_button(
            "⬇️ Baixar Relatório Consolidado",
            data=_exportar_xlsx({"Documentos": df_docs_exp, "Itens": df_itens_exp}),
            file_name=nome_exp,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if OPENPYXL_AVAILABLE else "text/csv",
            type="primary",
        )

    def _render_cadastro_clientes() -> None:
        kwargs_cadastro: Dict[str, Any] = {
            "session_factory": SessionLocal,
            "empresa_model": EmpresaCadastro,
            "documento_model": DocumentoFiscal,
            "item_model": ItemFiscal,
            "lote_model": LoteImportacao,
            "licenca_model": LicencaPassaporte,
            "fatura_model": MensalidadeFatura,
            "usuario_id": usuario_id,
            "usuario_papel": usuario_papel,
            "escritorio_id": escritorio_id,
            "cliente_doc_restrito": cliente_doc_restrito,
            "somente_digitos_fn": somente_digitos,
            "formatar_doc_fn": formatar_cnpj_cpf,
            "fmt_brl_fn": fmt_brl,
            "verificar_passaporte_fn": verificar_passaporte_cliente,
            "hash_credencial_fn": hash_credencial_passaporte,
            "registrar_log_fn": _registrar_log_auditoria,
            "usuario_nome": usuario_nome,
        }
        _chamar_com_assinatura(
            renderizar_cadastro_clientes_e_passaporte,
            kwargs_cadastro,
            "Erro de tipo ao renderizar Cadastro de Clientes",
        )

        if usuario_papel != "CLIENTE":
            st.divider()
            st.markdown("#### Editar ou Excluir Cliente Cadastrado")
            if empresas_cad:
                mapa_emp = {
                    f"#{e.id} — {formatar_cnpj_cpf(e.cnpj)} | {e.razao_social}": e
                    for e in empresas_cad
                }
                emp_sel_lbl = st.selectbox(
                    "Selecione o cliente",
                    list(mapa_emp.keys()),
                    key="sel_cliente_editar_excluir_app3",
                )
                emp_obj = mapa_emp[emp_sel_lbl]

                with st.form(f"form_editar_cliente_{emp_obj.id}"):
                    ec1, ec2, ec3 = st.columns(3)
                    novo_cnpj_e = ec1.text_input("CNPJ / CPF", value=formatar_cnpj_cpf(emp_obj.cnpj))
                    nova_razao_e = ec2.text_input("Razão Social / Nome", value=emp_obj.razao_social or "")
                    novo_regime_e = ec3.text_input("Regime", value=emp_obj.regime or "")
                    nova_obs_e = st.text_input("Observação", value=emp_obj.observacao or "")

                    col_btn_alt, col_btn_del = st.columns(2)
                    salvar_alt = col_btn_alt.form_submit_button("💾 Salvar Alterações do Cliente", type="primary")
                    excluir_cli = col_btn_del.form_submit_button("🗑️ Excluir Cliente")

                    if salvar_alt:
                        cnpj_limpo_e = somente_digitos(novo_cnpj_e)
                        if not cnpj_limpo_e or not nova_razao_e.strip():
                            st.warning("Informe CNPJ/CPF e Razão Social / Nome.")
                        else:
                            db_ec = SessionLocal()
                            try:
                                alvo_ec = (
                                    db_ec.query(EmpresaCadastro)
                                    .filter(
                                        EmpresaCadastro.id == emp_obj.id,
                                        EmpresaCadastro.escritorio_id == escritorio_id,
                                    )
                                    .first()
                                )
                                if alvo_ec:
                                    alvo_ec.cnpj = cnpj_limpo_e
                                    alvo_ec.razao_social = nova_razao_e.strip()
                                    alvo_ec.regime = novo_regime_e.strip()
                                    alvo_ec.observacao = nova_obs_e.strip()
                                    db_ec.commit()
                            finally:
                                db_ec.close()
                            _registrar_log_auditoria(
                                escritorio_id,
                                usuario_id,
                                usuario_nome,
                                "EDITAR_CLIENTE",
                                f"Cliente #{emp_obj.id} ({formatar_cnpj_cpf(cnpj_limpo_e)}) atualizado",
                                doc_cliente=cnpj_limpo_e,
                            )
                            st.success("Cliente atualizado com sucesso.")
                            st.rerun()

                    if excluir_cli:
                        doc_cli_exc = somente_digitos(emp_obj.cnpj)
                        db_dc = SessionLocal()
                        try:
                            qtd_docs_exc, qtd_lotes_exc = _purgar_documentos_e_lotes_cliente(
                                db_sess=db_dc,
                                esc_id=escritorio_id,
                                doc_cliente=doc_cli_exc,
                            )
                            db_dc.query(EmpresaCadastro).filter(
                                EmpresaCadastro.id == emp_obj.id,
                                EmpresaCadastro.escritorio_id == escritorio_id,
                            ).delete(synchronize_session=False)
                            db_dc.commit()
                        except Exception as exc_dc:
                            db_dc.rollback()
                            st.error(f"Erro ao excluir cliente e vínculos: {exc_dc}")
                            qtd_docs_exc, qtd_lotes_exc = -1, -1
                        finally:
                            db_dc.close()
                        if qtd_docs_exc >= 0:
                            _registrar_log_auditoria(
                                escritorio_id,
                                usuario_id,
                                usuario_nome,
                                "EXCLUIR_CLIENTE",
                                (
                                    f"Cliente #{emp_obj.id} ({formatar_cnpj_cpf(doc_cli_exc)}) excluído | "
                                    f"Docs removidos: {qtd_docs_exc} | Lotes removidos: {qtd_lotes_exc}"
                                ),
                                doc_cliente=doc_cli_exc,
                            )
                            st.cache_data.clear()
                            st.success(
                                f"Cliente excluído com sucesso ({qtd_docs_exc} documento(s) e {qtd_lotes_exc} lote(s) removidos da base)."
                            )
                            st.rerun()
            else:
                st.info("Nenhum cliente cadastrado para este escritório.")

    def _render_usuarios_empresa() -> None:
        _doc_emp_aba = somente_digitos(cliente_doc_restrito or cnpj_sel)
        if not _doc_emp_aba:
            st.warning("Selecione um CNPJ/CPF específico no filtro lateral para gerenciar os usuários da empresa.")
            return
        _lim_emp_aba = obter_limite_usuarios_cnpj(
            session_factory=SessionLocal,
            licenca_model=LicencaPassaporte,
            doc_cliente=_doc_emp_aba,
            escritorio_id=escritorio_id,
            somente_digitos_fn=somente_digitos,
        )
        sincronizar_gestor_inicial_cnpj(
            session_factory=SessionLocal,
            usuario_cliente_model=UsuarioCliente,
            escritorio_id=escritorio_id,
            doc_cliente=_doc_emp_aba,
            nome_cliente=usuario_nome,
            somente_digitos_fn=somente_digitos,
            limite_usuarios=_lim_emp_aba,
        )
        kwargs_usuarios_emp: Dict[str, Any] = {
            "session_factory": SessionLocal,
            "usuario_cliente_model": UsuarioCliente,
            "escritorio_id": escritorio_id,
            "doc_cliente": _doc_emp_aba,
            "nome_empresa": usuario_nome,
            "licenca_model": LicencaPassaporte,
            "limite_usuarios": _lim_emp_aba,
            "somente_digitos_fn": somente_digitos,
            "formatar_doc_fn": formatar_cnpj_cpf,
            "registrar_log_fn": _registrar_log_auditoria,
            "ator_nome": usuario_nome,
            "ator_id": usuario_id,
        }
        _chamar_com_assinatura(
            renderizar_aba_usuarios_empresa,
            kwargs_usuarios_emp,
            "Erro de tipo ao renderizar Usuários da Empresa",
        )

        st.divider()

        kwargs_aud_emp: Dict[str, Any] = {
            "session_factory": SessionLocal,
            "empresa_model": EmpresaCadastro,
            "usuario_cliente_model": UsuarioCliente,
            "licenca_model": LicencaPassaporte,
            "log_model": LogAuditoria,
            "log_auditoria_model": LogAuditoria,
            "escritorio_id": escritorio_id,
            "doc_cliente": _doc_emp_aba,
            "is_super_admin": is_super_admin,
            "somente_digitos_fn": somente_digitos,
            "formatar_doc_fn": formatar_cnpj_cpf,
            "exportar_xlsx_fn": _exportar_xlsx,
            "openpyxl_disponivel": OPENPYXL_AVAILABLE,
        }
        _chamar_com_assinatura(
            renderizar_painel_auditoria_por_empresa,
            kwargs_aud_emp,
            "Erro de tipo ao renderizar auditoria por empresa",
        )

    def _render_equipe_escritorio() -> None:
        renderizar_aba_escritorios_e_equipe(
            session_factory=SessionLocal,
            escritorio_model=EscritorioContabilidade,
            usuario_model=Usuario,
            regra_model=RegraTributaria,
            usuario_id_logado=usuario_id,
            usuario_papel_logado=usuario_papel,
            escritorio_id_logado=escritorio_id,
            hash_senha_fn=_hash_senha,
            somente_digitos_fn=somente_digitos,
            formatar_doc_fn=formatar_cnpj_cpf,
            utc_now_fn=_utcnow,
        )

    def _render_passaportes_mensalidades() -> None:
        renderizar_aba_passaportes_mensalidades(
            session_factory=SessionLocal,
            licenca_model=LicencaPassaporte,
            fatura_model=MensalidadeFatura,
            usuario_id=usuario_id,
            somente_digitos_fn=somente_digitos,
            formatar_doc_fn=formatar_cnpj_cpf,
            fmt_brl_fn=fmt_brl,
        )

    _render_aba("📊 Visão Geral", _render_visao_geral)
    _render_aba("🧾 Auditoria de Itens", _render_auditoria_itens)
    _render_aba("⚠️ Divergências e Checklist", _render_divergencias_checklist)
    _render_aba("💳 Cruzamento XML × SPED", _render_cruzamento_xml_sped)
    _render_aba("📣 Cobrança e Causa Raiz", _render_cobranca_causa_raiz)
    _render_aba("📂 Importar XMLs / SPED", _render_importar_xmls_sped)
    _render_aba("📌 Regras Tributárias", _render_regras_tributarias)
    _render_aba("📦 Lotes e Exportação", _render_lotes_exportacao)
    _render_aba("👥 Cadastro de Clientes", _render_cadastro_clientes)
    if mostrar_aba_usuarios_cli:
        _render_aba("👤 Usuários da Empresa", _render_usuarios_empresa)
    if usuario_papel == "ADMIN":
        _render_aba(nome_aba_equipe_admin, _render_equipe_escritorio)
        _render_aba(nome_aba_passaportes_admin, _render_passaportes_mensalidades)


if __name__ == "__main__":
    main()
