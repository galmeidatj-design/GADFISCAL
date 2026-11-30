import io
import os
import re
import zipfile
import hashlib
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Optional, Dict, Any, List, Tuple
import xml.etree.ElementTree as ET

import pandas as pd
import streamlit as st
from sqlalchemy import (
    create_engine,
    Column,
    Integer,
    String,
    Float,
    DateTime,
    Boolean,
    Text,
    ForeignKey,
    text,
)
from sqlalchemy.orm import declarative_base, sessionmaker, relationship

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

# ==============================================================================
# CONFIGURAÇÃO DA PÁGINA E IDENTIDADE VISUAL DO GADFISCAL (LAYOUT BASE v5.3)
# ==============================================================================
st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal IBS / CBS / PIS / COFINS",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

FINALIDADE_MAP = {
    "1": "1 - NF-e normal",
    "2": "2 - NF-e complementar",
    "3": "3 - NF-e de ajuste",
    "4": "4 - Devolução de mercadoria",
}

REGIME_MAP = {
    "1": "1 - Simples Nacional",
    "2": "2 - Simples Nacional (excesso sublimite)",
    "3": "3 - Regime Normal",
}

CSS_GADFISCAL = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    .main .block-container {
        padding-top: 1.1rem;
        padding-bottom: 2.5rem;
        max-width: 1440px;
    }

    /* Banner superior executivo */
    .gadfiscal-banner {
        background: linear-gradient(135deg, #0f172a 0%, #1e293b 55%, #0f766e 100%);
        color: #f8fafc;
        padding: 1.35rem 1.75rem;
        border-radius: 14px;
        margin-bottom: 1.15rem;
        box-shadow: 0 10px 25px -5px rgba(15, 23, 42, 0.22);
        border: 1px solid rgba(255, 255, 255, 0.08);
    }
    .gadfiscal-banner-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 0.75rem;
    }
    .gadfiscal-title {
        font-size: 1.55rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        margin: 0;
        color: #ffffff;
    }
    .gadfiscal-subtitle {
        font-size: 0.9rem;
        color: #cbd5e1;
        margin: 0.25rem 0 0 0;
    }
    .gadfiscal-badge {
        display: inline-flex;
        align-items: center;
        gap: 0.4rem;
        background: rgba(255, 255, 255, 0.12);
        border: 1px solid rgba(255, 255, 255, 0.18);
        color: #f8fafc;
        padding: 0.35rem 0.75rem;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 600;
    }

    /* Cards KPI */
    .kpi-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 0.95rem 1.1rem;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
        transition: transform 0.12s ease, box-shadow 0.12s ease;
        height: 100%;
    }
    .kpi-card:hover {
        transform: translateY(-1px);
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.08);
    }
    .kpi-label {
        font-size: 0.74rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        color: #64748b;
        margin-bottom: 0.3rem;
    }
    .kpi-value {
        font-size: 1.35rem;
        font-weight: 800;
        color: #0f172a;
        line-height: 1.2;
    }
    .kpi-sub {
        font-size: 0.76rem;
        color: #475569;
        margin-top: 0.28rem;
    }
    .kpi-accent-teal { border-left: 4px solid #0d9488; }
    .kpi-accent-blue { border-left: 4px solid #2563eb; }
    .kpi-accent-amber { border-left: 4px solid #d97706; }
    .kpi-accent-red { border-left: 4px solid #dc2626; }
    .kpi-accent-green { border-left: 4px solid #16a34a; }
    .kpi-accent-slate { border-left: 4px solid #475569; }

    /* Pills de status */
    .pill {
        display: inline-block;
        padding: 0.2rem 0.6rem;
        border-radius: 999px;
        font-size: 0.75rem;
        font-weight: 700;
    }
    .pill-ok { background: #dcfce7; color: #166534; }
    .pill-warn { background: #fef3c7; color: #92400e; }
    .pill-err { background: #fee2e2; color: #991b1b; }
    .pill-info { background: #dbeafe; color: #1e40af; }

    /* Caixas informativas */
    .section-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 1.1rem 1.25rem;
        margin-bottom: 1rem;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
    }
    .section-title {
        font-size: 1rem;
        font-weight: 700;
        color: #0f172a;
        margin: 0 0 0.5rem 0;
    }

    /* Ajustes de abas e botões */
    .stTabs [data-baseweb="tab-list"] {
        gap: 0.35rem;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px 8px 0 0;
        padding: 0.55rem 0.95rem;
        font-weight: 600;
    }
    div[data-testid="stMetricValue"] {
        font-size: 1.25rem;
        font-weight: 700;
    }

    /* Cards de Motivos de Divergência por Campo */
    .div-motivos-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
        gap: 0.85rem;
        margin-top: 0.45rem;
    }
    .div-motivo-card {
        background: #fff5f5;
        border: 1px solid #fecaca;
        border-radius: 10px;
        padding: 0.8rem 0.95rem;
        box-shadow: 0 1px 2px rgba(153, 27, 27, 0.05);
    }
    .div-motivo-titulo {
        font-size: 0.74rem;
        font-weight: 800;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        color: #991b1b;
        margin-bottom: 0.4rem;
    }
    .div-motivo-texto {
        font-size: 0.8rem;
        line-height: 1.42;
        color: #334155;
        white-space: pre-line;
        word-break: break-word;
    }

</style>
"""
st.markdown(CSS_GADFISCAL, unsafe_allow_html=True)

# ==============================================================================
# ESTRUTURAS DE DADOS DA AUDITORIA FISCAL (ATUALIZAÇÕES PRESERVADAS)
# ==============================================================================
class StatusTagXML:
    AUSENTE = "AUSENTE"
    ZERADA = "ZERADA"
    PREENCHIDA = "PREENCHIDA"


class StatusComparacao:
    CONFORME = "CONFORME"
    DIVERGENTE = "DIVERGENTE"
    PREENCHIDA_SEM_PREVISAO = "PREENCHIDA_SEM_PREVISAO"
    NAO_APLICAVEL_SEM_PREVISAO = "NAO_APLICAVEL_SEM_PREVISAO"


@dataclass
class CampoTributoAuditado:
    nome: str
    status_xml: str = StatusTagXML.AUSENTE
    valor_xml: Optional[Decimal] = None
    valor_esperado: Optional[Decimal] = None
    diferenca: Optional[Decimal] = None
    status_comparacao: str = StatusComparacao.NAO_APLICAVEL_SEM_PREVISAO
    motivo: str = ""
    cst: str = ""
    c_class_trib: str = ""
    aliq_informada: Optional[Decimal] = None
    aliq_esperada: Optional[Decimal] = None


@dataclass
class RegistroAuditoriaIBSCBS:
    chave_nfe: str = ""
    numero_nfe: str = ""
    serie_nfe: str = ""
    data_emissao: Optional[datetime] = None
    data_emissao_str: str = ""
    cnpj_emitente: str = ""
    nome_emitente: str = ""
    uf_emitente: str = ""
    crt_emitente: str = ""
    cnpj_destinatario: str = ""
    nome_destinatario: str = ""
    uf_destinatario: str = ""
    fin_nfe: str = ""
    tp_nf: str = ""
    n_item: str = ""
    c_prod: str = ""
    x_prod: str = ""
    ncm: str = ""
    cfop: str = ""
    u_com: str = ""
    q_com: Decimal = Decimal("0")
    v_un_com: Decimal = Decimal("0")
    v_prod: Decimal = Decimal("0")
    v_frete: Decimal = Decimal("0")
    v_seg: Decimal = Decimal("0")
    v_desc: Decimal = Decimal("0")
    v_outro: Decimal = Decimal("0")
    v_ipi: Decimal = Decimal("0")
    v_icms_st: Decimal = Decimal("0")
    v_pis_xml: Optional[Decimal] = None
    v_cofins_xml: Optional[Decimal] = None
    base_calculo_esperada: Decimal = Decimal("0")
    possui_bloco_ibscbs: bool = False
    possui_g_ibscbs: bool = False
    possui_g_cbs: bool = False
    possui_g_ibs_uf: bool = False
    possui_g_ibs_mun: bool = False
    cst_ibscbs: str = ""
    c_class_trib: str = ""
    v_bc_ibscbs_xml: Optional[Decimal] = None
    v_ibs_total_xml: Optional[Decimal] = None
    v_cbs_xml: Optional[Decimal] = None
    ibs_uf: CampoTributoAuditado = field(default_factory=lambda: CampoTributoAuditado("IBS_UF"))
    ibs_mun: CampoTributoAuditado = field(default_factory=lambda: CampoTributoAuditado("IBS_MUN"))
    cbs: CampoTributoAuditado = field(default_factory=lambda: CampoTributoAuditado("CBS"))
    status_geral: str = StatusComparacao.NAO_APLICAVEL_SEM_PREVISAO
    resumo_divergencias: List[str] = field(default_factory=list)
    alertas_xml: List[str] = field(default_factory=list)

# ==============================================================================
# CONEXÃO COM BANCO DE DADOS E ISOLAMENTO MULTI-USUÁRIO
# ==============================================================================
def _resolver_database_url() -> str:
    env_url = os.getenv("DATABASE_URL", "").strip()
    if env_url:
        return env_url
    try:
        if "connections" in st.secrets and "postgres" in st.secrets["connections"]:
            secret_url = str(st.secrets["connections"]["postgres"].get("url", "")).strip()
            if secret_url:
                return secret_url
        if "DATABASE_URL" in st.secrets:
            secret_url = str(st.secrets["DATABASE_URL"]).strip()
            if secret_url:
                return secret_url
    except Exception:
        pass
    return "sqlite:///gadfiscal_v5_4.db"


DATABASE_URL = _resolver_database_url()


def _normalizar_db_url(url: str) -> str:
    if url.startswith("postgres://"):
        url = url.replace("postgres://", "postgresql+psycopg2://", 1)
    elif url.startswith("postgresql://") and "+psycopg2" not in url and "+psycopg" not in url:
        url = url.replace("postgresql://", "postgresql+psycopg2://", 1)
    return url


engine = create_engine(
    _normalizar_db_url(DATABASE_URL),
    pool_pre_ping=True,
    pool_recycle=300,
    future=True,
)
SessionLocal = sessionmaker(bind=engine, autoflush=False, autocommit=False, expire_on_commit=False)
Base = declarative_base()


class Usuario(Base):
    __tablename__ = "usuarios"

    id = Column(Integer, primary_key=True, index=True)
    nome = Column(String(120), nullable=False)
    email = Column(String(180), unique=True, nullable=False, index=True)
    senha_hash = Column(String(256), nullable=False)
    papel = Column(String(30), default="AUDITOR", nullable=False)
    ativo = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=datetime.utcnow)

    lotes = relationship("LoteImportacao", back_populates="usuario", cascade="all, delete-orphan")
    documentos = relationship("DocumentoFiscal", back_populates="usuario", cascade="all, delete-orphan")
    regras = relationship("RegraTributaria", back_populates="usuario", cascade="all, delete-orphan")


class LoteImportacao(Base):
    __tablename__ = "lotes_importacao"

    id = Column(Integer, primary_key=True, index=True)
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
    observacoes = Column(Text, default="")
    criado_em = Column(DateTime, default=datetime.utcnow)

    usuario = relationship("Usuario", back_populates="lotes")
    documentos = relationship("DocumentoFiscal", back_populates="lote", cascade="all, delete-orphan")


class DocumentoFiscal(Base):
    __tablename__ = "documentos_fiscais"

    id = Column(Integer, primary_key=True, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    lote_id = Column(Integer, ForeignKey("lotes_importacao.id"), nullable=True, index=True)
    chave_acesso = Column(String(64), nullable=False, index=True)
    numero_nf = Column(String(30), default="")
    serie_nf = Column(String(20), default="")
    tipo_documento = Column(String(20), default="NFE")
    modelo_nf = Column(String(10), default="55")
    natureza_operacao = Column(String(255), default="")
    finalidade_emissao = Column(String(10), default="1")
    tipo_operacao = Column(String(5), default="1")
    data_emissao = Column(DateTime, nullable=True, index=True)
    competencia = Column(String(7), default="", index=True)
    cnpj_emitente = Column(String(20), default="", index=True)
    nome_emitente = Column(String(255), default="")
    uf_emitente = Column(String(5), default="")
    crt_emitente = Column(String(5), default="")
    cnpj_destinatario = Column(String(20), default="", index=True)
    nome_destinatario = Column(String(255), default="")
    uf_destinatario = Column(String(5), default="")
    valor_produtos = Column(Float, default=0.0)
    valor_frete = Column(Float, default=0.0)
    valor_seguro = Column(Float, default=0.0)
    valor_desconto = Column(Float, default=0.0)
    valor_outras_despesas = Column(Float, default=0.0)
    valor_ipi = Column(Float, default=0.0)
    valor_icms = Column(Float, default=0.0)
    valor_icms_st = Column(Float, default=0.0)
    valor_pis = Column(Float, default=0.0)
    valor_cofins = Column(Float, default=0.0)
    valor_bc_ibscbs = Column(Float, default=0.0)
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
    criado_em = Column(DateTime, default=datetime.utcnow)

    usuario = relationship("Usuario", back_populates="documentos")
    lote = relationship("LoteImportacao", back_populates="documentos")
    itens = relationship("ItemFiscal", back_populates="documento", cascade="all, delete-orphan")


class ItemFiscal(Base):
    __tablename__ = "itens_fiscais"

    id = Column(Integer, primary_key=True, index=True)
    documento_id = Column(Integer, ForeignKey("documentos_fiscais.id"), nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    n_item = Column(String(10), default="1")
    codigo_produto = Column(String(60), default="")
    descricao = Column(String(255), default="")
    ncm = Column(String(12), default="", index=True)
    cest = Column(String(12), default="")
    cfop = Column(String(8), default="", index=True)
    unidade = Column(String(12), default="")
    quantidade = Column(Float, default=0.0)
    valor_unitario = Column(Float, default=0.0)
    valor_bruto = Column(Float, default=0.0)
    valor_desconto = Column(Float, default=0.0)
    valor_frete = Column(Float, default=0.0)
    valor_seguro = Column(Float, default=0.0)
    valor_outras = Column(Float, default=0.0)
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
    possui_bloco_ibscbs = Column(Boolean, default=False)
    status_ibs_uf = Column(String(20), default="AUSENTE")
    aliq_ibs_uf_xml = Column(Float, default=0.0)
    valor_ibs_uf_xml = Column(Float, default=0.0)
    valor_ibs_uf_esperado = Column(Float, default=0.0)
    status_ibs_mun = Column(String(20), default="AUSENTE")
    aliq_ibs_mun_xml = Column(Float, default=0.0)
    valor_ibs_mun_xml = Column(Float, default=0.0)
    valor_ibs_mun_esperado = Column(Float, default=0.0)
    status_cbs = Column(String(20), default="AUSENTE")
    aliq_cbs_xml = Column(Float, default=0.0)
    valor_cbs_xml = Column(Float, default=0.0)
    valor_cbs_esperado = Column(Float, default=0.0)
    status_item = Column(String(40), default="CONFORME")
    detalhe_divergencia = Column(Text, default="")

    documento = relationship("DocumentoFiscal", back_populates="itens")
    usuario = relationship("Usuario")


class RegraTributaria(Base):
    __tablename__ = "regras_tributarias"

    id = Column(Integer, primary_key=True, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    nome_regra = Column(String(120), nullable=False)
    ativa = Column(Boolean, default=True)
    prioridade = Column(Integer, default=100)
    ncm_prefixo = Column(String(12), default="")
    cfop = Column(String(8), default="")
    uf_origem = Column(String(5), default="")
    uf_destino = Column(String(5), default="")
    cst_ibscbs = Column(String(10), default="")
    c_class_trib = Column(String(20), default="")
    aliq_ibs_uf_esperada = Column(Float, default=0.0)
    aliq_ibs_mun_esperada = Column(Float, default=0.0)
    aliq_cbs_esperada = Column(Float, default=0.0)
    aliq_pis_esperada = Column(Float, default=0.0)
    aliq_cofins_esperada = Column(Float, default=0.0)
    incluir_frete_bc = Column(Boolean, default=True)
    incluir_seguro_bc = Column(Boolean, default=True)
    incluir_outras_bc = Column(Boolean, default=True)
    abater_desconto_bc = Column(Boolean, default=True)
    observacao = Column(Text, default="")
    criado_em = Column(DateTime, default=datetime.utcnow)

    usuario = relationship("Usuario", back_populates="regras")


def _garantir_colunas_schema() -> None:
    try:
        with engine.begin() as conn:
            dialect = engine.dialect.name
            if dialect == "postgresql":
                conn.execute(text("ALTER TABLE documentos_fiscais ADD COLUMN IF NOT EXISTS xml_raw TEXT"))
                conn.execute(text("ALTER TABLE lotes_importacao ADD COLUMN IF NOT EXISTS competencia_alvo VARCHAR(7)"))
                conn.execute(text("ALTER TABLE lotes_importacao ADD COLUMN IF NOT EXISTS total_arquivos_xml INTEGER DEFAULT 0"))
            elif dialect == "sqlite":
                cols_doc = [row[1] for row in conn.execute(text("PRAGMA table_info(documentos_fiscais)"))]
                if "xml_raw" not in cols_doc:
                    conn.execute(text("ALTER TABLE documentos_fiscais ADD COLUMN xml_raw TEXT"))
                cols_lote = [row[1] for row in conn.execute(text("PRAGMA table_info(lotes_importacao)"))]
                if "competencia_alvo" not in cols_lote:
                    conn.execute(text("ALTER TABLE lotes_importacao ADD COLUMN competencia_alvo VARCHAR(7)"))
                if "total_arquivos_xml" not in cols_lote:
                    conn.execute(text("ALTER TABLE lotes_importacao ADD COLUMN total_arquivos_xml INTEGER DEFAULT 0"))
    except Exception:
        pass


def _hash_senha(senha: str) -> str:
    salt = os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_salt_v5_4")
    return hashlib.sha256(f"{salt}:{senha}".encode("utf-8")).hexdigest()


def _seed_dados_iniciais() -> None:
    Base.metadata.create_all(bind=engine)
    _garantir_colunas_schema()

    db = SessionLocal()
    try:
        admin_email = "admin@gadfiscal.local"
        admin = db.query(Usuario).filter(Usuario.email == admin_email).first()
        if not admin:
            admin = Usuario(
                nome="Administrador Fiscal",
                email=admin_email,
                senha_hash=_hash_senha("admin123"),
                papel="ADMIN",
                ativo=True,
            )
            db.add(admin)
            db.commit()
            db.refresh(admin)

        regras_existentes = db.query(RegraTributaria).filter(RegraTributaria.usuario_id == admin.id).count()
        if regras_existentes == 0:
            regras_padrao = [
                RegraTributaria(
                    usuario_id=admin.id,
                    nome_regra="Padrão Operações Tributadas (IBS/CBS Teste 0,10% / 0,90%)",
                    ativa=True,
                    prioridade=10,
                    ncm_prefixo="",
                    cfop="",
                    uf_origem="",
                    uf_destino="",
                    cst_ibscbs="",
                    c_class_trib="",
                    aliq_ibs_uf_esperada=0.10,
                    aliq_ibs_mun_esperada=0.00,
                    aliq_cbs_esperada=0.90,
                    aliq_pis_esperada=1.65,
                    aliq_cofins_esperada=7.60,
                    incluir_frete_bc=True,
                    incluir_seguro_bc=True,
                    incluir_outras_bc=True,
                    abater_desconto_bc=True,
                    observacao="Regra base configurável por usuário para conferência de alíquotas e bases.",
                ),
                RegraTributaria(
                    usuario_id=admin.id,
                    nome_regra="Devoluções de Mercadoria (CFOP 5202)",
                    ativa=True,
                    prioridade=5,
                    ncm_prefixo="",
                    cfop="5202",
                    uf_origem="",
                    uf_destino="",
                    cst_ibscbs="",
                    c_class_trib="",
                    aliq_ibs_uf_esperada=0.10,
                    aliq_ibs_mun_esperada=0.00,
                    aliq_cbs_esperada=0.90,
                    aliq_pis_esperada=0.0,
                    aliq_cofins_esperada=0.0,
                    incluir_frete_bc=True,
                    incluir_seguro_bc=True,
                    incluir_outras_bc=True,
                    abater_desconto_bc=True,
                    observacao="Exemplo de regra específica por CFOP.",
                ),
            ]
            db.add_all(regras_padrao)
            db.commit()
    finally:
        db.close()


_seed_dados_iniciais()

# ==============================================================================
# UTILITÁRIOS DE FORMATAÇÃO, CONVERSÃO DECIMAL E PARSING XML
# ==============================================================================
TOLERANCIA_DECIMAL = Decimal("0.02")
ZERO = Decimal("0.00")
CEM = Decimal("100")


def to_decimal(val: Any, default: Decimal = Decimal("0")) -> Decimal:
    if val is None:
        return default
    if isinstance(val, Decimal):
        return val if val.is_finite() else default
    if isinstance(val, (int, float)):
        try:
            d = Decimal(str(val))
            return d if d.is_finite() else default
        except InvalidOperation:
            return default
    s = str(val).strip()
    if not s:
        return default
    s = s.replace("R$", "").replace(" ", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        d = Decimal(s)
        return d if d.is_finite() else default
    except InvalidOperation:
        return default


def q2(val: Optional[Decimal]) -> Decimal:
    if val is None:
        return ZERO
    return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def fmt_brl(val: Any) -> str:
    d = q2(to_decimal(val, ZERO))
    sinal = "-" if d < 0 else ""
    abs_d = abs(d)
    inteiro, frac = f"{abs_d:.2f}".split(".")
    inteiro_fmt = re.sub(r"\B(?=(\d{3})+(?!\d))", ".", inteiro)
    return f"{sinal}R$ {inteiro_fmt},{frac}"


def somente_digitos(s: Any) -> str:
    return re.sub(r"\D", "", str(s or ""))


def formatar_cnpj_cpf(doc: Any) -> str:
    d = somente_digitos(doc)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return str(doc or "").strip()


def formatar_chave_acesso(chave: Any) -> str:
    c = somente_digitos(chave)
    if len(c) == 44:
        return " ".join(c[i : i + 4] for i in range(0, 44, 4))
    return str(chave or "").strip()


def parse_dh_emi(dh_str: str) -> Tuple[Optional[datetime], str, str]:
    raw = (dh_str or "").strip()
    if not raw:
        return None, "", ""
    try:
        dt = datetime.fromisoformat(raw)
        if dt.tzinfo is not None:
            dt = dt.astimezone().replace(tzinfo=None)
        return dt, dt.strftime("%d/%m/%Y %H:%M"), dt.strftime("%Y-%m")
    except Exception:
        pass
    m = re.match(r"^(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2}(?::\d{2})?))?", raw)
    if m:
        data_parte = m.group(1)
        hora_parte = m.group(2) or "00:00:00"
        try:
            dt = datetime.fromisoformat(f"{data_parte}T{hora_parte[:8]}")
            return dt, dt.strftime("%d/%m/%Y %H:%M"), dt.strftime("%Y-%m")
        except Exception:
            pass
    if len(raw) >= 10 and raw[4] == "-" and raw[7] == "-":
        comp = raw[:7]
        partes = raw[:10].split("-")
        return None, f"{partes[2]}/{partes[1]}/{partes[0]}", comp
    return None, raw, ""


def _local_name(tag: str) -> str:
    return tag.split("}", 1)[1] if "}" in tag else tag


def _find_child(elem: Optional[ET.Element], local_tag: str) -> Optional[ET.Element]:
    if elem is None:
        return None
    for child in elem:
        if _local_name(child.tag) == local_tag:
            return child
    return None


def _find_children(elem: Optional[ET.Element], local_tag: str) -> List[ET.Element]:
    if elem is None:
        return []
    return [child for child in elem if _local_name(child.tag) == local_tag]


def _find_descendant(elem: Optional[ET.Element], local_tag: str) -> Optional[ET.Element]:
    if elem is None:
        return None
    if _local_name(elem.tag) == local_tag:
        return elem
    for child in elem:
        found = _find_descendant(child, local_tag)
        if found is not None:
            return found
    return None


def _text_of(elem: Optional[ET.Element], local_tag: str) -> str:
    found = _find_child(elem, local_tag)
    if found is not None and found.text is not None:
        return found.text.strip()
    return ""


def _decimal_of(elem: Optional[ET.Element], local_tag: str) -> Optional[Decimal]:
    found = _find_child(elem, local_tag)
    if found is None or found.text is None or found.text.strip() == "":
        return None
    return to_decimal(found.text.strip(), ZERO)

# ==============================================================================
# MOTOR DE REGRAS E AVALIAÇÃO TRIBUTÁRIA (IBS / CBS / PIS / COFINS)
# ==============================================================================
def selecionar_regra_para_item(
    regras: List[RegraTributaria],
    ncm: str,
    cfop: str,
    uf_orig: str,
    uf_dest: str,
    cst_ibs: str = "",
    c_class_trib: str = "",
) -> Optional[RegraTributaria]:
    ncm_limpo = somente_digitos(ncm)
    cfop_limpo = somente_digitos(cfop)
    uf_orig_l = (uf_orig or "").strip().upper()
    uf_dest_l = (uf_dest or "").strip().upper()
    cst_l = (cst_ibs or "").strip()
    cclass_l = (c_class_trib or "").strip()

    ativas = [r for r in regras if r.ativa]
    ativas.sort(key=lambda r: (r.prioridade or 100, r.id or 0))

    for regra in ativas:
        r_ncm = somente_digitos(regra.ncm_prefixo)
        r_cfop = somente_digitos(regra.cfop)
        r_uf_o = (regra.uf_origem or "").strip().upper()
        r_uf_d = (regra.uf_destino or "").strip().upper()
        r_cst = (regra.cst_ibscbs or "").strip()
        r_cclass = (regra.c_class_trib or "").strip()

        if r_ncm and not ncm_limpo.startswith(r_ncm):
            continue
        if r_cfop and cfop_limpo != r_cfop:
            continue
        if r_uf_o and uf_orig_l != r_uf_o:
            continue
        if r_uf_d and uf_dest_l != r_uf_d:
            continue
        if r_cst and cst_l != r_cst:
            continue
        if r_cclass and cclass_l != r_cclass:
            continue
        return regra

    return ativas[0] if ativas else None


def avaliar_componente_tributo(
    nome_tributo: str,
    valor_xml: Optional[Decimal],
    valor_esperado: Optional[Decimal],
    aliq_informada: Optional[Decimal] = None,
    aliq_esperada: Optional[Decimal] = None,
    cst: str = "",
    c_class_trib: str = "",
    tolerancia: Decimal = TOLERANCIA_DECIMAL,
) -> CampoTributoAuditado:
    campo = CampoTributoAuditado(
        nome=nome_tributo,
        valor_xml=valor_xml,
        valor_esperado=valor_esperado,
        aliq_informada=aliq_informada,
        aliq_esperada=aliq_esperada,
        cst=cst,
        c_class_trib=c_class_trib,
    )

    if valor_xml is None:
        campo.status_xml = StatusTagXML.AUSENTE
    elif valor_xml == ZERO:
        campo.status_xml = StatusTagXML.ZERADA
    else:
        campo.status_xml = StatusTagXML.PREENCHIDA

    possui_previsao = valor_esperado is not None and valor_esperado > ZERO

    if not possui_previsao:
        if campo.status_xml == StatusTagXML.PREENCHIDA:
            campo.status_comparacao = StatusComparacao.PREENCHIDA_SEM_PREVISAO
            campo.diferenca = q2(valor_xml)
            campo.motivo = (
                f"{nome_tributo} preenchido no XML ({fmt_brl(valor_xml)}) sem previsão/alíquota esperada na regra."
            )
        else:
            campo.status_comparacao = StatusComparacao.NAO_APLICAVEL_SEM_PREVISAO
            campo.diferenca = ZERO
            campo.motivo = f"{nome_tributo} sem previsão tributária na regra aplicada."
        return campo

    v_xml_calc = valor_xml if valor_xml is not None else ZERO
    v_esp_calc = valor_esperado if valor_esperado is not None else ZERO
    diff = q2(v_xml_calc - v_esp_calc)
    campo.diferenca = diff

    if abs(diff) <= tolerancia:
        campo.status_comparacao = StatusComparacao.CONFORME
        if campo.status_xml == StatusTagXML.AUSENTE:
            campo.motivo = f"{nome_tributo} tag ausente no XML, porém valor esperado é {fmt_brl(v_esp_calc)}."
        elif campo.status_xml == StatusTagXML.ZERADA:
            campo.motivo = f"{nome_tributo} zerado no XML, porém valor esperado é {fmt_brl(v_esp_calc)}."
        else:
            campo.motivo = f"{nome_tributo} conforme (XML: {fmt_brl(v_xml_calc)} | Esperado: {fmt_brl(v_esp_calc)})."
    else:
        campo.status_comparacao = StatusComparacao.DIVERGENTE
        if campo.status_xml == StatusTagXML.AUSENTE:
            campo.motivo = (
                f"{nome_tributo} ausente no XML; esperado {fmt_brl(v_esp_calc)} (dif. {fmt_brl(diff)})."
            )
        elif campo.status_xml == StatusTagXML.ZERADA:
            campo.motivo = (
                f"{nome_tributo} zerado no XML; esperado {fmt_brl(v_esp_calc)} (dif. {fmt_brl(diff)})."
            )
        else:
            campo.motivo = (
                f"{nome_tributo} divergente: XML {fmt_brl(v_xml_calc)} vs Esperado {fmt_brl(v_esp_calc)} "
                f"(dif. {fmt_brl(diff)})."
            )

    return campo


def calcular_base_esperada_item(
    v_prod: Decimal,
    v_frete: Decimal,
    v_seg: Decimal,
    v_outro: Decimal,
    v_desc: Decimal,
    regra: Optional[RegraTributaria],
) -> Decimal:
    inc_frete = regra.incluir_frete_bc if regra is not None else True
    inc_seg = regra.incluir_seguro_bc if regra is not None else True
    inc_outro = regra.incluir_outras_bc if regra is not None else True
    ab_desc = regra.abater_desconto_bc if regra is not None else True

    bc = v_prod
    if inc_frete:
        bc += v_frete
    if inc_seg:
        bc += v_seg
    if inc_outro:
        bc += v_outro
    if ab_desc:
        bc -= v_desc

    return q2(bc if bc > ZERO else ZERO)

# ==============================================================================
# PARSER XML DE NF-e / NFC-e (INCLUINDO BLOCO IBS/CBS E VALIDAÇÃO DE COMPETÊNCIA)
# ==============================================================================
def _parsear_xml_nfe_bytes(xml_bytes: bytes, regras: List[RegraTributaria]) -> Optional[Dict[str, Any]]:
    try:
        texto_xml = xml_bytes.decode("utf-8-sig", errors="replace")
    except Exception:
        texto_xml = xml_bytes.decode("latin-1", errors="replace")

    texto_limpo = texto_xml.strip()
    if not texto_limpo:
        return None

    try:
        root = ET.fromstring(texto_limpo.encode("utf-8"))
    except ET.ParseError:
        return None

    inf_nfe = _find_descendant(root, "infNFe")
    if inf_nfe is None:
        return None

    chave_raw = inf_nfe.attrib.get("Id", "")
    chave_nfe = somente_digitos(chave_raw)
    if not chave_nfe:
        prot_nfe = _find_descendant(root, "protNFe")
        inf_prot = _find_child(prot_nfe, "infProt")
        chave_nfe = somente_digitos(_text_of(inf_prot, "chNFe"))

    ide = _find_child(inf_nfe, "ide")
    emit = _find_child(inf_nfe, "emit")
    dest = _find_child(inf_nfe, "dest")
    total = _find_child(inf_nfe, "total")
    icms_tot = _find_child(total, "ICMSTot")
    ibscbs_tot = _find_descendant(total, "IBSCBSTot") or _find_descendant(total, "gIBSCBSTot")

    modelo_nf = _text_of(ide, "mod") or "55"
    tipo_doc = "NFCE" if modelo_nf == "65" else "NFE"
    numero_nf = _text_of(ide, "nNF")
    serie_nf = _text_of(ide, "serie")
    nat_op = _text_of(ide, "natOp")
    fin_nfe = _text_of(ide, "finNFe") or "1"
    tp_nf = _text_of(ide, "tpNF") or "1"
    dh_emi_str = _text_of(ide, "dhEmi") or _text_of(ide, "dEmi")
    dt_emissao, data_emi_fmt, competencia = parse_dh_emi(dh_emi_str)

    cnpj_emit = somente_digitos(_text_of(emit, "CNPJ")) or somente_digitos(_text_of(emit, "CPF"))
    nome_emit = _text_of(emit, "xNome")
    ender_emit = _find_child(emit, "enderEmit")
    uf_emit = _text_of(ender_emit, "UF")
    crt_emit = _text_of(emit, "CRT")

    cnpj_dest = somente_digitos(_text_of(dest, "CNPJ")) or somente_digitos(_text_of(dest, "CPF"))
    nome_dest = _text_of(dest, "xNome")
    ender_dest = _find_child(dest, "enderDest")
    uf_dest = _text_of(ender_dest, "UF")

    v_prod_tot = _decimal_of(icms_tot, "vProd") or ZERO
    v_frete_tot = _decimal_of(icms_tot, "vFrete") or ZERO
    v_seg_tot = _decimal_of(icms_tot, "vSeg") or ZERO
    v_desc_tot = _decimal_of(icms_tot, "vDesc") or ZERO
    v_outro_tot = _decimal_of(icms_tot, "vOutro") or ZERO
    v_ipi_tot = _decimal_of(icms_tot, "vIPI") or ZERO
    v_icms_tot = _decimal_of(icms_tot, "vICMS") or ZERO
    v_icms_st_tot = _decimal_of(icms_tot, "vST") or ZERO
    v_pis_tot = _decimal_of(icms_tot, "vPIS") or ZERO
    v_cofins_tot = _decimal_of(icms_tot, "vCOFINS") or ZERO
    v_nf_tot = _decimal_of(icms_tot, "vNF") or ZERO

    v_bc_ibscbs_tot = ZERO
    v_ibs_uf_tot = ZERO
    v_ibs_mun_tot = ZERO
    v_cbs_tot = ZERO
    if ibscbs_tot is not None:
        v_bc_ibscbs_tot = (
            _decimal_of(ibscbs_tot, "vBCIBSCBS")
            or _decimal_of(ibscbs_tot, "vBC")
            or ZERO
        )
        g_ibs = _find_descendant(ibscbs_tot, "gIBS")
        g_ibs_uf = _find_descendant(ibscbs_tot, "gIBSUF")
        g_ibs_mun = _find_descendant(ibscbs_tot, "gIBSMun")
        g_cbs = _find_descendant(ibscbs_tot, "gCBS")

        v_ibs_uf_tot = _decimal_of(g_ibs_uf, "vIBSUF") or _decimal_of(g_ibs, "vIBSUF") or ZERO
        v_ibs_mun_tot = _decimal_of(g_ibs_mun, "vIBSMun") or _decimal_of(g_ibs, "vIBSMun") or ZERO
        v_cbs_tot = _decimal_of(g_cbs, "vCBS") or _decimal_of(ibscbs_tot, "vCBS") or ZERO

    dets = _find_children(inf_nfe, "det")
    itens_auditados: List[Dict[str, Any]] = []
    doc_divergencias: List[str] = []
    doc_bc_esperada_total = ZERO
    doc_ibs_cbs_esperado_total = ZERO
    doc_ibs_cbs_xml_total = ZERO

    for idx, det in enumerate(dets, start=1):
        n_item = det.attrib.get("nItem") or str(idx)
        prod = _find_child(det, "prod")
        imposto = _find_child(det, "imposto")

        c_prod = _text_of(prod, "cProd")
        x_prod = _text_of(prod, "xProd")
        ncm = somente_digitos(_text_of(prod, "NCM"))
        cest = somente_digitos(_text_of(prod, "CEST"))
        cfop = somente_digitos(_text_of(prod, "CFOP"))
        u_com = _text_of(prod, "uCom")
        q_com = _decimal_of(prod, "qCom") or ZERO
        v_un_com = _decimal_of(prod, "vUnCom") or ZERO
        v_prod = _decimal_of(prod, "vProd") or ZERO
        v_frete = _decimal_of(prod, "vFrete") or ZERO
        v_seg = _decimal_of(prod, "vSeg") or ZERO
        v_desc = _decimal_of(prod, "vDesc") or ZERO
        v_outro = _decimal_of(prod, "vOutro") or ZERO

        pis_elem = _find_child(imposto, "PIS")
        pis_sub = pis_elem[0] if (pis_elem is not None and len(pis_elem) > 0) else None
        cst_pis = _text_of(pis_sub, "CST")
        aliq_pis_xml = _decimal_of(pis_sub, "pPIS") or ZERO
        v_pis_xml = _decimal_of(pis_sub, "vPIS")

        cofins_elem = _find_child(imposto, "COFINS")
        cofins_sub = cofins_elem[0] if (cofins_elem is not None and len(cofins_elem) > 0) else None
        cst_cofins = _text_of(cofins_sub, "CST")
        aliq_cofins_xml = _decimal_of(cofins_sub, "pCOFINS") or ZERO
        v_cofins_xml = _decimal_of(cofins_sub, "vCOFINS")

        ibscbs_elem = (
            _find_child(imposto, "IBSCBS")
            or _find_descendant(imposto, "IBSCBS")
            or _find_descendant(imposto, "gIBSCBS")
        )
        possui_bloco_ibscbs = ibscbs_elem is not None
        cst_ibscbs = _text_of(ibscbs_elem, "CST") or _text_of(ibscbs_elem, "cSitTrib")
        c_class_trib = _text_of(ibscbs_elem, "cClassTrib")

        g_ibscbs = _find_descendant(ibscbs_elem, "gIBSCBS") or ibscbs_elem
        g_ibs_uf = _find_descendant(g_ibscbs, "gIBSUF")
        g_ibs_mun = _find_descendant(g_ibscbs, "gIBSMun")
        g_cbs = _find_descendant(g_ibscbs, "gCBS")

        aliq_ibs_uf_xml = _decimal_of(g_ibs_uf, "pIBSUF") or _decimal_of(g_ibs_uf, "pIBS")
        v_ibs_uf_xml = _decimal_of(g_ibs_uf, "vIBSUF") or _decimal_of(g_ibs_uf, "vIBS")

        aliq_ibs_mun_xml = _decimal_of(g_ibs_mun, "pIBSMun") or _decimal_of(g_ibs_mun, "pIBS")
        v_ibs_mun_xml = _decimal_of(g_ibs_mun, "vIBSMun") or _decimal_of(g_ibs_mun, "vIBS")

        aliq_cbs_xml = _decimal_of(g_cbs, "pCBS")
        v_cbs_xml = _decimal_of(g_cbs, "vCBS")

        regra = selecionar_regra_para_item(
            regras=regras,
            ncm=ncm,
            cfop=cfop,
            uf_orig=uf_emit,
            uf_dest=uf_dest,
            cst_ibs=cst_ibscbs,
            c_class_trib=c_class_trib,
        )

        bc_esperada = calcular_base_esperada_item(
            v_prod=v_prod,
            v_frete=v_frete,
            v_seg=v_seg,
            v_outro=v_outro,
            v_desc=v_desc,
            regra=regra,
        )

        aliq_ibs_uf_esp = to_decimal(regra.aliq_ibs_uf_esperada if regra else 0, ZERO)
        aliq_ibs_mun_esp = to_decimal(regra.aliq_ibs_mun_esperada if regra else 0, ZERO)
        aliq_cbs_esp = to_decimal(regra.aliq_cbs_esperada if regra else 0, ZERO)
        aliq_pis_esp = to_decimal(regra.aliq_pis_esperada if regra else 0, ZERO)
        aliq_cofins_esp = to_decimal(regra.aliq_cofins_esperada if regra else 0, ZERO)

        v_ibs_uf_esp = q2((bc_esperada * aliq_ibs_uf_esp) / CEM) if aliq_ibs_uf_esp > ZERO else ZERO
        v_ibs_mun_esp = q2((bc_esperada * aliq_ibs_mun_esp) / CEM) if aliq_ibs_mun_esp > ZERO else ZERO
        v_cbs_esp = q2((bc_esperada * aliq_cbs_esp) / CEM) if aliq_cbs_esp > ZERO else ZERO
        v_pis_esp = q2((bc_esperada * aliq_pis_esp) / CEM) if aliq_pis_esp > ZERO else ZERO
        v_cofins_esp = q2((bc_esperada * aliq_cofins_esp) / CEM) if aliq_cofins_esp > ZERO else ZERO

        comp_ibs_uf = avaliar_componente_tributo(
            "IBS_UF", v_ibs_uf_xml, v_ibs_uf_esp, aliq_ibs_uf_xml, aliq_ibs_uf_esp, cst_ibscbs, c_class_trib
        )
        comp_ibs_mun = avaliar_componente_tributo(
            "IBS_MUN", v_ibs_mun_xml, v_ibs_mun_esp, aliq_ibs_mun_xml, aliq_ibs_mun_esp, cst_ibscbs, c_class_trib
        )
        comp_cbs = avaliar_componente_tributo(
            "CBS", v_cbs_xml, v_cbs_esp, aliq_cbs_xml, aliq_cbs_esp, cst_ibscbs, c_class_trib
        )

        pis_divergente = False
        cofins_divergente = False
        motivos_item: List[str] = []

        for comp in (comp_ibs_uf, comp_ibs_mun, comp_cbs):
            if comp.status_comparacao in (StatusComparacao.DIVERGENTE, StatusComparacao.PREENCHIDA_SEM_PREVISAO):
                motivos_item.append(comp.motivo)

        v_pis_xml_eff = v_pis_xml if v_pis_xml is not None else ZERO
        if v_pis_esp > ZERO and abs(q2(v_pis_xml_eff - v_pis_esp)) > TOLERANCIA_DECIMAL:
            pis_divergente = True
            motivos_item.append(
                f"PIS divergente: XML {fmt_brl(v_pis_xml_eff)} vs Esperado {fmt_brl(v_pis_esp)}."
            )
        elif v_pis_esp == ZERO and v_pis_xml is not None and v_pis_xml > ZERO:
            pis_divergente = True
            motivos_item.append(f"PIS preenchido sem previsão na regra ({fmt_brl(v_pis_xml)}).")

        v_cofins_xml_eff = v_cofins_xml if v_cofins_xml is not None else ZERO
        if v_cofins_esp > ZERO and abs(q2(v_cofins_xml_eff - v_cofins_esp)) > TOLERANCIA_DECIMAL:
            cofins_divergente = True
            motivos_item.append(
                f"COFINS divergente: XML {fmt_brl(v_cofins_xml_eff)} vs Esperado {fmt_brl(v_cofins_esp)}."
            )
        elif v_cofins_esp == ZERO and v_cofins_xml is not None and v_cofins_xml > ZERO:
            cofins_divergente = True
            motivos_item.append(f"COFINS preenchido sem previsão na regra ({fmt_brl(v_cofins_xml)}).")

        if any(
            c.status_comparacao == StatusComparacao.DIVERGENTE for c in (comp_ibs_uf, comp_ibs_mun, comp_cbs)
        ) or pis_divergente or cofins_divergente:
            status_item = StatusComparacao.DIVERGENTE
        elif any(
            c.status_comparacao == StatusComparacao.PREENCHIDA_SEM_PREVISAO
            for c in (comp_ibs_uf, comp_ibs_mun, comp_cbs)
        ):
            status_item = StatusComparacao.PREENCHIDA_SEM_PREVISAO
        elif any(
            c.status_comparacao == StatusComparacao.CONFORME for c in (comp_ibs_uf, comp_ibs_mun, comp_cbs)
        ):
            status_item = StatusComparacao.CONFORME
        else:
            status_item = StatusComparacao.NAO_APLICAVEL_SEM_PREVISAO

        if motivos_item:
            resumo_item = f"Item {n_item} ({c_prod or 's/cód'}): " + " | ".join(motivos_item)
            doc_divergencias.append(resumo_item)
        else:
            resumo_item = ""

        item_ibs_cbs_esp = q2(v_ibs_uf_esp + v_ibs_mun_esp + v_cbs_esp)
        item_ibs_cbs_xml = q2(
            (v_ibs_uf_xml or ZERO) + (v_ibs_mun_xml or ZERO) + (v_cbs_xml or ZERO)
        )

        doc_bc_esperada_total = q2(doc_bc_esperada_total + bc_esperada)
        doc_ibs_cbs_esperado_total = q2(doc_ibs_cbs_esperado_total + item_ibs_cbs_esp)
        doc_ibs_cbs_xml_total = q2(doc_ibs_cbs_xml_total + item_ibs_cbs_xml)

        itens_auditados.append(
            {
                "n_item": n_item,
                "codigo_produto": c_prod,
                "descricao": x_prod,
                "ncm": ncm,
                "cest": cest,
                "cfop": cfop,
                "unidade": u_com,
                "quantidade": float(q_com),
                "valor_unitario": float(v_un_com),
                "valor_bruto": float(v_prod),
                "valor_desconto": float(v_desc),
                "valor_frete": float(v_frete),
                "valor_seguro": float(v_seg),
                "valor_outras": float(v_outro),
                "base_calculo_esperada": float(bc_esperada),
                "cst_pis": cst_pis,
                "aliq_pis_xml": float(aliq_pis_xml),
                "valor_pis_xml": float(v_pis_xml_eff),
                "valor_pis_esperado": float(v_pis_esp),
                "cst_cofins": cst_cofins,
                "aliq_cofins_xml": float(aliq_cofins_xml),
                "valor_cofins_xml": float(v_cofins_xml_eff),
                "valor_cofins_esperado": float(v_cofins_esp),
                "cst_ibscbs": cst_ibscbs,
                "c_class_trib": c_class_trib,
                "possui_bloco_ibscbs": possui_bloco_ibscbs,
                "status_ibs_uf": comp_ibs_uf.status_xml,
                "aliq_ibs_uf_xml": float(aliq_ibs_uf_xml or ZERO),
                "valor_ibs_uf_xml": float(v_ibs_uf_xml or ZERO),
                "valor_ibs_uf_esperado": float(v_ibs_uf_esp),
                "status_ibs_mun": comp_ibs_mun.status_xml,
                "aliq_ibs_mun_xml": float(aliq_ibs_mun_xml or ZERO),
                "valor_ibs_mun_xml": float(v_ibs_mun_xml or ZERO),
                "valor_ibs_mun_esperado": float(v_ibs_mun_esp),
                "status_cbs": comp_cbs.status_xml,
                "aliq_cbs_xml": float(aliq_cbs_xml or ZERO),
                "valor_cbs_xml": float(v_cbs_xml or ZERO),
                "valor_cbs_esperado": float(v_cbs_esp),
                "status_item": status_item,
                "detalhe_divergencia": resumo_item,
            }
        )

    if not itens_auditados and ibscbs_tot is not None:
        doc_ibs_cbs_xml_total = q2(v_ibs_uf_tot + v_ibs_mun_tot + v_cbs_tot)

    if any(it["status_item"] == StatusComparacao.DIVERGENTE for it in itens_auditados):
        status_doc = StatusComparacao.DIVERGENTE
    elif any(it["status_item"] == StatusComparacao.PREENCHIDA_SEM_PREVISAO for it in itens_auditados):
        status_doc = StatusComparacao.PREENCHIDA_SEM_PREVISAO
    elif any(it["status_item"] == StatusComparacao.CONFORME for it in itens_auditados):
        status_doc = StatusComparacao.CONFORME
    else:
        status_doc = StatusComparacao.NAO_APLICAVEL_SEM_PREVISAO

    if not itens_auditados and status_doc == StatusComparacao.NAO_APLICAVEL_SEM_PREVISAO:
        status_doc = StatusComparacao.CONFORME

    if ibscbs_tot is not None:
        v_ibs_uf_doc = v_ibs_uf_tot
        v_ibs_mun_doc = v_ibs_mun_tot
        v_cbs_doc = v_cbs_tot
        v_bc_ibscbs_doc = v_bc_ibscbs_tot
    else:
        v_ibs_uf_doc = q2(sum(to_decimal(it["valor_ibs_uf_xml"], ZERO) for it in itens_auditados))
        v_ibs_mun_doc = q2(sum(to_decimal(it["valor_ibs_mun_xml"], ZERO) for it in itens_auditados))
        v_cbs_doc = q2(sum(to_decimal(it["valor_cbs_xml"], ZERO) for it in itens_auditados))
        v_bc_ibscbs_doc = q2(sum(to_decimal(it["base_calculo_esperada"], ZERO) for it in itens_auditados))

    ibs_cbs_xml_final = q2(v_ibs_uf_doc + v_ibs_mun_doc + v_cbs_doc)
    diff_ibs_cbs = q2(ibs_cbs_xml_final - doc_ibs_cbs_esperado_total)

    resumo_texto = (
        " | ".join(doc_divergencias[:6])
        + (f" (+{len(doc_divergencias) - 6} ocorrências)" if len(doc_divergencias) > 6 else "")
        if doc_divergencias
        else "Sem divergências críticas identificadas na regra ativa."
    )

    chave_final = chave_nfe or hashlib.sha256(xml_bytes).hexdigest()[:44]

    return {
        "chave_acesso": chave_final,
        "numero_nf": numero_nf,
        "serie_nf": serie_nf,
        "tipo_documento": tipo_doc,
        "modelo_nf": modelo_nf,
        "natureza_operacao": nat_op,
        "finalidade_emissao": fin_nfe,
        "tipo_operacao": tp_nf,
        "data_emissao": dt_emissao,
        "data_emissao_fmt": data_emi_fmt,
        "competencia": competencia,
        "cnpj_emitente": cnpj_emit,
        "nome_emitente": nome_emit,
        "uf_emitente": uf_emit,
        "crt_emitente": crt_emit,
        "cnpj_destinatario": cnpj_dest,
        "nome_destinatario": nome_dest,
        "uf_destinatario": uf_dest,
        "valor_produtos": float(q2(v_prod_tot)),
        "valor_frete": float(q2(v_frete_tot)),
        "valor_seguro": float(q2(v_seg_tot)),
        "valor_desconto": float(q2(v_desc_tot)),
        "valor_outras_despesas": float(q2(v_outro_tot)),
        "valor_ipi": float(q2(v_ipi_tot)),
        "valor_icms": float(q2(v_icms_tot)),
        "valor_icms_st": float(q2(v_icms_st_tot)),
        "valor_pis": float(q2(v_pis_tot)),
        "valor_cofins": float(q2(v_cofins_tot)),
        "valor_bc_ibscbs": float(q2(v_bc_ibscbs_doc)),
        "valor_ibs_uf": float(q2(v_ibs_uf_doc)),
        "valor_ibs_mun": float(q2(v_ibs_mun_doc)),
        "valor_cbs": float(q2(v_cbs_doc)),
        "valor_total_nf": float(q2(v_nf_tot)),
        "valor_ibs_cbs_esperado": float(doc_ibs_cbs_esperado_total),
        "diferenca_ibs_cbs": float(diff_ibs_cbs),
        "status_auditoria": status_doc,
        "qtd_divergencias": len(doc_divergencias),
        "resumo_auditoria": resumo_texto,
        "xml_raw": texto_limpo,
        "itens": itens_auditados,
    }


def extrair_xmls_de_uploads(uploaded_files: List[Any]) -> Tuple[List[Tuple[str, bytes]], List[str]]:
    xmls_extraidos: List[Tuple[str, bytes]] = []
    avisos: List[str] = []

    def _processar_zip_bytes(nome_origem: str, zbytes: bytes, profundidade: int = 0) -> None:
        if profundidade > 3:
            avisos.append(f"Limite de sub-ZIP atingido em '{nome_origem}'.")
            return
        try:
            with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    interno_nome = info.filename
                    baixo = interno_nome.lower()
                    conteudo = zf.read(info)
                    if baixo.endswith(".xml"):
                        xmls_extraidos.append((f"{nome_origem}::{interno_nome}", conteudo))
                    elif baixo.endswith(".zip"):
                        _processar_zip_bytes(f"{nome_origem}::{interno_nome}", conteudo, profundidade + 1)
        except zipfile.BadZipFile:
            avisos.append(f"Arquivo ZIP inválido ou corrompido: '{nome_origem}'.")

    for up in uploaded_files or []:
        nome = getattr(up, "name", "arquivo")
        dados = up.getvalue()
        baixo = nome.lower()
        if baixo.endswith(".xml"):
            xmls_extraidos.append((nome, dados))
        elif baixo.endswith(".zip"):
            _processar_zip_bytes(nome, dados, 0)
        else:
            avisos.append(f"Formato não suportado ignorado: '{nome}' (use .xml ou .zip).")

    return xmls_extraidos, avisos


def validar_competencia_lote(
    docs_parseados: List[Dict[str, Any]],
    competencia_alvo: Optional[str],
) -> Tuple[bool, List[str], Dict[str, int]]:
    contagem_comp: Dict[str, int] = {}
    for d in docs_parseados:
        comp = (d.get("competencia") or "").strip() or "SEM_DATA"
        contagem_comp[comp] = contagem_comp.get(comp, 0) + 1

    alertas: List[str] = []
    if not competencia_alvo or competencia_alvo == "TODAS":
        if len(contagem_comp) > 1:
            resumo_c = ", ".join(f"{k} ({v})" for k, v in sorted(contagem_comp.items()))
            alertas.append(f"Lote contém múltiplas competências: {resumo_c}.")
        return True, alertas, contagem_comp

    fora = [
        d for d in docs_parseados if (d.get("competencia") or "").strip() != competencia_alvo
    ]
    if fora:
        alertas.append(
            f"{len(fora)} NF-e(s) possuem competência diferente da competência selecionada ({competencia_alvo})."
        )
        return False, alertas, contagem_comp

    return True, alertas, contagem_comp

# ==============================================================================
# OPERAÇÕES DE BANCO DE DADOS (ESCOPO ISOLADO POR USUÁRIO)
# ==============================================================================
def autenticar_usuario(email: str, senha: str) -> Optional[Usuario]:
    email_norm = (email or "").strip().lower()
    if not email_norm or not senha:
        return None
    db = SessionLocal()
    try:
        user = db.query(Usuario).filter(Usuario.email == email_norm, Usuario.ativo == True).first()
        if user and user.senha_hash == _hash_senha(senha):
            return user
        return None
    finally:
        db.close()


def cadastrar_usuario(nome: str, email: str, senha: str) -> Tuple[bool, str]:
    nome_limpo = (nome or "").strip()
    email_limpo = (email or "").strip().lower()
    if len(nome_limpo) < 2:
        return False, "Informe seu nome completo."
    if "@" not in email_limpo or "." not in email_limpo.split("@")[-1]:
        return False, "Informe um e-mail válido."
    if len(senha or "") < 6:
        return False, "A senha deve ter pelo menos 6 caracteres."

    db = SessionLocal()
    try:
        existente = db.query(Usuario).filter(Usuario.email == email_limpo).first()
        if existente:
            return False, "Já existe uma conta cadastrada com este e-mail."
        novo = Usuario(
            nome=nome_limpo,
            email=email_limpo,
            senha_hash=_hash_senha(senha),
            papel="AUDITOR",
            ativo=True,
        )
        db.add(novo)
        db.commit()
        db.refresh(novo)

        regra_base = RegraTributaria(
            usuario_id=novo.id,
            nome_regra="Padrão Operações Tributadas (IBS/CBS Teste 0,10% / 0,90%)",
            ativa=True,
            prioridade=10,
            aliq_ibs_uf_esperada=0.10,
            aliq_ibs_mun_esperada=0.00,
            aliq_cbs_esperada=0.90,
            aliq_pis_esperada=1.65,
            aliq_cofins_esperada=7.60,
            incluir_frete_bc=True,
            incluir_seguro_bc=True,
            incluir_outras_bc=True,
            abater_desconto_bc=True,
            observacao="Regra inicial do usuário.",
        )
        db.add(regra_base)
        db.commit()
        return True, "Conta criada com sucesso! Faça login para acessar seus dados isolados."
    finally:
        db.close()


def obter_regras_usuario(usuario_id: int) -> List[RegraTributaria]:
    db = SessionLocal()
    try:
        return (
            db.query(RegraTributaria)
            .filter(RegraTributaria.usuario_id == usuario_id)
            .order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc())
            .all()
        )
    finally:
        db.close()


def salvar_regra_usuario(usuario_id: int, dados: Dict[str, Any], regra_id: Optional[int] = None) -> Tuple[bool, str]:
    db = SessionLocal()
    try:
        if regra_id:
            regra = (
                db.query(RegraTributaria)
                .filter(RegraTributaria.id == regra_id, RegraTributaria.usuario_id == usuario_id)
                .first()
            )
            if not regra:
                return False, "Regra não encontrada para este usuário."
        else:
            regra = RegraTributaria(usuario_id=usuario_id)
            db.add(regra)

        regra.nome_regra = (dados.get("nome_regra") or "Regra Personalizada").strip()
        regra.ativa = bool(dados.get("ativa", True))
        regra.prioridade = int(dados.get("prioridade", 10))
        regra.ncm_prefixo = somente_digitos(dados.get("ncm_prefixo", ""))
        regra.cfop = somente_digitos(dados.get("cfop", ""))
        regra.uf_origem = (dados.get("uf_origem") or "").strip().upper()[:2]
        regra.uf_destino = (dados.get("uf_destino") or "").strip().upper()[:2]
        regra.cst_ibscbs = (dados.get("cst_ibscbs") or "").strip()
        regra.c_class_trib = (dados.get("c_class_trib") or "").strip()
        regra.aliq_ibs_uf_esperada = float(to_decimal(dados.get("aliq_ibs_uf_esperada"), ZERO))
        regra.aliq_ibs_mun_esperada = float(to_decimal(dados.get("aliq_ibs_mun_esperada"), ZERO))
        regra.aliq_cbs_esperada = float(to_decimal(dados.get("aliq_cbs_esperada"), ZERO))
        regra.aliq_pis_esperada = float(to_decimal(dados.get("aliq_pis_esperada"), ZERO))
        regra.aliq_cofins_esperada = float(to_decimal(dados.get("aliq_cofins_esperada"), ZERO))
        regra.incluir_frete_bc = bool(dados.get("incluir_frete_bc", True))
        regra.incluir_seguro_bc = bool(dados.get("incluir_seguro_bc", True))
        regra.incluir_outras_bc = bool(dados.get("incluir_outras_bc", True))
        regra.abater_desconto_bc = bool(dados.get("abater_desconto_bc", True))
        regra.observacao = (dados.get("observacao") or "").strip()

        db.commit()
        return True, "Regra tributária salva com sucesso."
    finally:
        db.close()


def excluir_regra_usuario(usuario_id: int, regra_id: int) -> bool:
    db = SessionLocal()
    try:
        regra = (
            db.query(RegraTributaria)
            .filter(RegraTributaria.id == regra_id, RegraTributaria.usuario_id == usuario_id)
            .first()
        )
        if not regra:
            return False
        db.delete(regra)
        db.commit()
        return True
    finally:
        db.close()


def importar_lote_usuario(
    usuario_id: int,
    nome_lote: str,
    xmls_extraidos: List[Tuple[str, bytes]],
    competencia_alvo: Optional[str] = None,
    substituir_duplicadas: bool = True,
) -> Dict[str, Any]:
    db = SessionLocal()
    try:
        regras = (
            db.query(RegraTributaria)
            .filter(RegraTributaria.usuario_id == usuario_id)
            .order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc())
            .all()
        )

        docs_parseados: List[Dict[str, Any]] = []
        xmls_invalidos: List[str] = []

        for origem_nome, xbytes in xmls_extraidos:
            parsed = _parsear_xml_nfe_bytes(xbytes, regras)
            if parsed is None:
                xmls_invalidos.append(origem_nome)
            else:
                parsed["origem_arquivo"] = origem_nome
                docs_parseados.append(parsed)

        comp_ok, alertas_comp, contagem_comp = validar_competencia_lote(docs_parseados, competencia_alvo)

        hash_lote = hashlib.sha256(
            f"{usuario_id}:{nome_lote}:{len(xmls_extraidos)}:{datetime.utcnow().isoformat()}".encode("utf-8")
        ).hexdigest()

        lote = LoteImportacao(
            usuario_id=usuario_id,
            nome_arquivo=nome_lote,
            hash_lote=hash_lote,
            competencia_alvo=competencia_alvo if competencia_alvo and competencia_alvo != "TODAS" else None,
            total_arquivos_xml=len(xmls_extraidos),
            total_documentos=0,
            total_itens=0,
            total_divergencias=0,
            valor_total_nf=0.0,
            status="CONCLUIDO" if comp_ok else "ALERTA_COMPETENCIA",
            observacoes=" | ".join(alertas_comp + ([f"XMLs inválidos: {len(xmls_invalidos)}"] if xmls_invalidos else [])),
        )
        db.add(lote)
        db.flush()

        docs_salvos = 0
        itens_salvos = 0
        divergencias_salvas = 0
        valor_nf_salvo = ZERO

        for pdoc in docs_parseados:
            chave = pdoc["chave_acesso"]
            doc_existente = (
                db.query(DocumentoFiscal)
                .filter(DocumentoFiscal.usuario_id == usuario_id, DocumentoFiscal.chave_acesso == chave)
                .first()
            )
            if doc_existente:
                if substituir_duplicadas:
                    db.delete(doc_existente)
                    db.flush()
                else:
                    continue

            novo_doc = DocumentoFiscal(
                usuario_id=usuario_id,
                lote_id=lote.id,
                chave_acesso=chave,
                numero_nf=pdoc["numero_nf"],
                serie_nf=pdoc["serie_nf"],
                tipo_documento=pdoc["tipo_documento"],
                modelo_nf=pdoc["modelo_nf"],
                natureza_operacao=pdoc["natureza_operacao"],
                finalidade_emissao=pdoc["finalidade_emissao"],
                tipo_operacao=pdoc["tipo_operacao"],
                data_emissao=pdoc["data_emissao"],
                competencia=pdoc["competencia"],
                cnpj_emitente=pdoc["cnpj_emitente"],
                nome_emitente=pdoc["nome_emitente"],
                uf_emitente=pdoc["uf_emitente"],
                crt_emitente=pdoc["crt_emitente"],
                cnpj_destinatario=pdoc["cnpj_destinatario"],
                nome_destinatario=pdoc["nome_destinatario"],
                uf_destinatario=pdoc["uf_destinatario"],
                valor_produtos=pdoc["valor_produtos"],
                valor_frete=pdoc["valor_frete"],
                valor_seguro=pdoc["valor_seguro"],
                valor_desconto=pdoc["valor_desconto"],
                valor_outras_despesas=pdoc["valor_outras_despesas"],
                valor_ipi=pdoc["valor_ipi"],
                valor_icms=pdoc["valor_icms"],
                valor_icms_st=pdoc["valor_icms_st"],
                valor_pis=pdoc["valor_pis"],
                valor_cofins=pdoc["valor_cofins"],
                valor_bc_ibscbs=pdoc["valor_bc_ibscbs"],
                valor_ibs_uf=pdoc["valor_ibs_uf"],
                valor_ibs_mun=pdoc["valor_ibs_mun"],
                valor_cbs=pdoc["valor_cbs"],
                valor_total_nf=pdoc["valor_total_nf"],
                valor_ibs_cbs_esperado=pdoc["valor_ibs_cbs_esperado"],
                diferenca_ibs_cbs=pdoc["diferenca_ibs_cbs"],
                status_auditoria=pdoc["status_auditoria"],
                qtd_divergencias=pdoc["qtd_divergencias"],
                resumo_auditoria=pdoc["resumo_auditoria"],
                xml_raw=pdoc["xml_raw"],
            )
            db.add(novo_doc)
            db.flush()

            for it in pdoc["itens"]:
                novo_item = ItemFiscal(
                    documento_id=novo_doc.id,
                    usuario_id=usuario_id,
                    n_item=it["n_item"],
                    codigo_produto=it["codigo_produto"],
                    descricao=it["descricao"],
                    ncm=it["ncm"],
                    cest=it["cest"],
                    cfop=it["cfop"],
                    unidade=it["unidade"],
                    quantidade=it["quantidade"],
                    valor_unitario=it["valor_unitario"],
                    valor_bruto=it["valor_bruto"],
                    valor_desconto=it["valor_desconto"],
                    valor_frete=it["valor_frete"],
                    valor_seguro=it["valor_seguro"],
                    valor_outras=it["valor_outras"],
                    base_calculo_esperada=it["base_calculo_esperada"],
                    cst_pis=it["cst_pis"],
                    aliq_pis_xml=it["aliq_pis_xml"],
                    valor_pis_xml=it["valor_pis_xml"],
                    valor_pis_esperado=it["valor_pis_esperado"],
                    cst_cofins=it["cst_cofins"],
                    aliq_cofins_xml=it["aliq_cofins_xml"],
                    valor_cofins_xml=it["valor_cofins_xml"],
                    valor_cofins_esperado=it["valor_cofins_esperado"],
                    cst_ibscbs=it["cst_ibscbs"],
                    c_class_trib=it["c_class_trib"],
                    possui_bloco_ibscbs=it["possui_bloco_ibscbs"],
                    status_ibs_uf=it["status_ibs_uf"],
                    aliq_ibs_uf_xml=it["aliq_ibs_uf_xml"],
                    valor_ibs_uf_xml=it["valor_ibs_uf_xml"],
                    valor_ibs_uf_esperado=it["valor_ibs_uf_esperado"],
                    status_ibs_mun=it["status_ibs_mun"],
                    aliq_ibs_mun_xml=it["aliq_ibs_mun_xml"],
                    valor_ibs_mun_xml=it["valor_ibs_mun_xml"],
                    valor_ibs_mun_esperado=it["valor_ibs_mun_esperado"],
                    status_cbs=it["status_cbs"],
                    aliq_cbs_xml=it["aliq_cbs_xml"],
                    valor_cbs_xml=it["valor_cbs_xml"],
                    valor_cbs_esperado=it["valor_cbs_esperado"],
                    status_item=it["status_item"],
                    detalhe_divergencia=it["detalhe_divergencia"],
                )
                db.add(novo_item)
                itens_salvos += 1

            docs_salvos += 1
            divergencias_salvas += int(pdoc["qtd_divergencias"] or 0)
            valor_nf_salvo = q2(valor_nf_salvo + to_decimal(pdoc["valor_total_nf"], ZERO))

        lote.total_documentos = docs_salvos
        lote.total_itens = itens_salvos
        lote.total_divergencias = divergencias_salvas
        lote.valor_total_nf = float(valor_nf_salvo)

        db.commit()

        return {
            "lote_id": lote.id,
            "total_arquivos_xml": len(xmls_extraidos),
            "total_documentos": docs_salvos,
            "total_itens": itens_salvos,
            "total_divergencias": divergencias_salvas,
            "valor_total_nf": float(valor_nf_salvo),
            "xmls_invalidos": xmls_invalidos,
            "competencia_ok": comp_ok,
            "alertas_competencia": alertas_comp,
            "contagem_competencias": contagem_comp,
        }
    except Exception as exc:
        db.rollback()
        raise exc
    finally:
        db.close()


def reauditar_documentos_usuario(usuario_id: int) -> Tuple[int, int]:
    db = SessionLocal()
    try:
        regras = (
            db.query(RegraTributaria)
            .filter(RegraTributaria.usuario_id == usuario_id)
            .order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc())
            .all()
        )
        docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id).all()

        docs_atualizados = 0
        total_div = 0

        for doc in docs:
            if not doc.xml_raw:
                continue
            parsed = _parsear_xml_nfe_bytes(doc.xml_raw.encode("utf-8"), regras)
            if not parsed:
                continue

            doc.valor_bc_ibscbs = parsed["valor_bc_ibscbs"]
            doc.valor_ibs_uf = parsed["valor_ibs_uf"]
            doc.valor_ibs_mun = parsed["valor_ibs_mun"]
            doc.valor_cbs = parsed["valor_cbs"]
            doc.valor_ibs_cbs_esperado = parsed["valor_ibs_cbs_esperado"]
            doc.diferenca_ibs_cbs = parsed["diferenca_ibs_cbs"]
            doc.status_auditoria = parsed["status_auditoria"]
            doc.qtd_divergencias = parsed["qtd_divergencias"]
            doc.resumo_auditoria = parsed["resumo_auditoria"]

            db.query(ItemFiscal).filter(
                ItemFiscal.documento_id == doc.id, ItemFiscal.usuario_id == usuario_id
            ).delete()

            for it in parsed["itens"]:
                db.add(
                    ItemFiscal(
                        documento_id=doc.id,
                        usuario_id=usuario_id,
                        n_item=it["n_item"],
                        codigo_produto=it["codigo_produto"],
                        descricao=it["descricao"],
                        ncm=it["ncm"],
                        cest=it["cest"],
                        cfop=it["cfop"],
                        unidade=it["unidade"],
                        quantidade=it["quantidade"],
                        valor_unitario=it["valor_unitario"],
                        valor_bruto=it["valor_bruto"],
                        valor_desconto=it["valor_desconto"],
                        valor_frete=it["valor_frete"],
                        valor_seguro=it["valor_seguro"],
                        valor_outras=it["valor_outras"],
                        base_calculo_esperada=it["base_calculo_esperada"],
                        cst_pis=it["cst_pis"],
                        aliq_pis_xml=it["aliq_pis_xml"],
                        valor_pis_xml=it["valor_pis_xml"],
                        valor_pis_esperado=it["valor_pis_esperado"],
                        cst_cofins=it["cst_cofins"],
                        aliq_cofins_xml=it["aliq_cofins_xml"],
                        valor_cofins_xml=it["valor_cofins_xml"],
                        valor_cofins_esperado=it["valor_cofins_esperado"],
                        cst_ibscbs=it["cst_ibscbs"],
                        c_class_trib=it["c_class_trib"],
                        possui_bloco_ibscbs=it["possui_bloco_ibscbs"],
                        status_ibs_uf=it["status_ibs_uf"],
                        aliq_ibs_uf_xml=it["aliq_ibs_uf_xml"],
                        valor_ibs_uf_xml=it["valor_ibs_uf_xml"],
                        valor_ibs_uf_esperado=it["valor_ibs_uf_esperado"],
                        status_ibs_mun=it["status_ibs_mun"],
                        aliq_ibs_mun_xml=it["aliq_ibs_mun_xml"],
                        valor_ibs_mun_xml=it["valor_ibs_mun_xml"],
                        valor_ibs_mun_esperado=it["valor_ibs_mun_esperado"],
                        status_cbs=it["status_cbs"],
                        aliq_cbs_xml=it["aliq_cbs_xml"],
                        valor_cbs_xml=it["valor_cbs_xml"],
                        valor_cbs_esperado=it["valor_cbs_esperado"],
                        status_item=it["status_item"],
                        detalhe_divergencia=it["detalhe_divergencia"],
                    )
                )

            docs_atualizados += 1
            total_div += int(parsed["qtd_divergencias"] or 0)

        db.commit()
        return docs_atualizados, total_div
    finally:
        db.close()


def limpar_dados_usuario(usuario_id: int) -> None:
    db = SessionLocal()
    try:
        db.query(ItemFiscal).filter(ItemFiscal.usuario_id == usuario_id).delete()
        db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id).delete()
        db.query(LoteImportacao).filter(LoteImportacao.usuario_id == usuario_id).delete()
        db.commit()
    finally:
        db.close()


def carregar_dataframe_documentos_usuario(usuario_id: int) -> pd.DataFrame:
    db = SessionLocal()
    try:
        docs = (
            db.query(DocumentoFiscal)
            .filter(DocumentoFiscal.usuario_id == usuario_id)
            .order_by(DocumentoFiscal.data_emissao.desc(), DocumentoFiscal.id.desc())
            .all()
        )
        if not docs:
            return pd.DataFrame()

        rows = []
        for d in docs:
            rows.append(
                {
                    "id": d.id,
                    "lote_id": d.lote_id,
                    "chave_acesso": d.chave_acesso,
                    "chave_fmt": formatar_chave_acesso(d.chave_acesso),
                    "numero_nf": d.numero_nf or "",
                    "serie_nf": d.serie_nf or "",
                    "tipo_documento": d.tipo_documento or "NFE",
                    "modelo_nf": d.modelo_nf or "55",
                    "natureza_operacao": d.natureza_operacao or "",
                    "finalidade_emissao": d.finalidade_emissao or "1",
                    "finalidade_desc": FINALIDADE_MAP.get(str(d.finalidade_emissao or "1"), str(d.finalidade_emissao or "1")),
                    "tipo_operacao": d.tipo_operacao or "1",
                    "data_emissao": d.data_emissao,
                    "data_emissao_fmt": d.data_emissao.strftime("%d/%m/%Y %H:%M") if d.data_emissao else "",
                    "competencia": d.competencia or "",
                    "cnpj_emitente": d.cnpj_emitente or "",
                    "cnpj_emitente_fmt": formatar_cnpj_cpf(d.cnpj_emitente),
                    "nome_emitente": d.nome_emitente or "",
                    "uf_emitente": d.uf_emitente or "",
                    "crt_emitente": d.crt_emitente or "",
                    "regime_desc": REGIME_MAP.get(str(d.crt_emitente or ""), str(d.crt_emitente or "")),
                    "cnpj_destinatario": d.cnpj_destinatario or "",
                    "cnpj_destinatario_fmt": formatar_cnpj_cpf(d.cnpj_destinatario),
                    "nome_destinatario": d.nome_destinatario or "",
                    "uf_destinatario": d.uf_destinatario or "",
                    "valor_produtos": float(d.valor_produtos or 0.0),
                    "valor_frete": float(d.valor_frete or 0.0),
                    "valor_seguro": float(d.valor_seguro or 0.0),
                    "valor_desconto": float(d.valor_desconto or 0.0),
                    "valor_outras_despesas": float(d.valor_outras_despesas or 0.0),
                    "valor_ipi": float(d.valor_ipi or 0.0),
                    "valor_icms": float(d.valor_icms or 0.0),
                    "valor_icms_st": float(d.valor_icms_st or 0.0),
                    "valor_pis": float(d.valor_pis or 0.0),
                    "valor_cofins": float(d.valor_cofins or 0.0),
                    "valor_bc_ibscbs": float(d.valor_bc_ibscbs or 0.0),
                    "valor_ibs_uf": float(d.valor_ibs_uf or 0.0),
                    "valor_ibs_mun": float(d.valor_ibs_mun or 0.0),
                    "valor_cbs": float(d.valor_cbs or 0.0),
                    "valor_ibs_cbs_xml": float((d.valor_ibs_uf or 0.0) + (d.valor_ibs_mun or 0.0) + (d.valor_cbs or 0.0)),
                    "valor_ibs_cbs_esperado": float(d.valor_ibs_cbs_esperado or 0.0),
                    "diferenca_ibs_cbs": float(d.diferenca_ibs_cbs or 0.0),
                    "valor_total_nf": float(d.valor_total_nf or 0.0),
                    "status_auditoria": d.status_auditoria or "CONFORME",
                    "qtd_divergencias": int(d.qtd_divergencias or 0),
                    "resumo_auditoria": d.resumo_auditoria or "",
                }
            )
        return pd.DataFrame(rows)
    finally:
        db.close()


def carregar_dataframe_itens_usuario(usuario_id: int, documento_ids: Optional[List[int]] = None) -> pd.DataFrame:
    db = SessionLocal()
    try:
        q = db.query(ItemFiscal, DocumentoFiscal).join(
            DocumentoFiscal, ItemFiscal.documento_id == DocumentoFiscal.id
        ).filter(ItemFiscal.usuario_id == usuario_id)

        if documento_ids is not None:
            if not documento_ids:
                return pd.DataFrame()
            q = q.filter(ItemFiscal.documento_id.in_(documento_ids))

        rows = []
        for it, doc in q.order_by(DocumentoFiscal.id.desc(), ItemFiscal.id.asc()).all():
            rows.append(
                {
                    "documento_id": doc.id,
                    "chave_acesso": doc.chave_acesso,
                    "numero_nf": doc.numero_nf or "",
                    "serie_nf": doc.serie_nf or "",
                    "competencia": doc.competencia or "",
                    "cnpj_emitente": doc.cnpj_emitente or "",
                    "nome_emitente": doc.nome_emitente or "",
                    "uf_emitente": doc.uf_emitente or "",
                    "uf_destinatario": doc.uf_destinatario or "",
                    "n_item": it.n_item or "",
                    "codigo_produto": it.codigo_produto or "",
                    "descricao": it.descricao or "",
                    "ncm": it.ncm or "",
                    "cest": it.cest or "",
                    "cfop": it.cfop or "",
                    "unidade": it.unidade or "",
                    "quantidade": float(it.quantidade or 0.0),
                    "valor_unitario": float(it.valor_unitario or 0.0),
                    "valor_bruto": float(it.valor_bruto or 0.0),
                    "valor_desconto": float(it.valor_desconto or 0.0),
                    "valor_frete": float(it.valor_frete or 0.0),
                    "valor_seguro": float(it.valor_seguro or 0.0),
                    "valor_outras": float(it.valor_outras or 0.0),
                    "base_calculo_esperada": float(it.base_calculo_esperada or 0.0),
                    "cst_pis": it.cst_pis or "",
                    "aliq_pis_xml": float(it.aliq_pis_xml or 0.0),
                    "valor_pis_xml": float(it.valor_pis_xml or 0.0),
                    "valor_pis_esperado": float(it.valor_pis_esperado or 0.0),
                    "cst_cofins": it.cst_cofins or "",
                    "aliq_cofins_xml": float(it.aliq_cofins_xml or 0.0),
                    "valor_cofins_xml": float(it.valor_cofins_xml or 0.0),
                    "valor_cofins_esperado": float(it.valor_cofins_esperado or 0.0),
                    "cst_ibscbs": it.cst_ibscbs or "",
                    "c_class_trib": it.c_class_trib or "",
                    "possui_bloco_ibscbs": bool(it.possui_bloco_ibscbs),
                    "status_ibs_uf": it.status_ibs_uf or "AUSENTE",
                    "aliq_ibs_uf_xml": float(it.aliq_ibs_uf_xml or 0.0),
                    "valor_ibs_uf_xml": float(it.valor_ibs_uf_xml or 0.0),
                    "valor_ibs_uf_esperado": float(it.valor_ibs_uf_esperado or 0.0),
                    "status_ibs_mun": it.status_ibs_mun or "AUSENTE",
                    "aliq_ibs_mun_xml": float(it.aliq_ibs_mun_xml or 0.0),
                    "valor_ibs_mun_xml": float(it.valor_ibs_mun_xml or 0.0),
                    "valor_ibs_mun_esperado": float(it.valor_ibs_mun_esperado or 0.0),
                    "status_cbs": it.status_cbs or "AUSENTE",
                    "aliq_cbs_xml": float(it.aliq_cbs_xml or 0.0),
                    "valor_cbs_xml": float(it.valor_cbs_xml or 0.0),
                    "valor_cbs_esperado": float(it.valor_cbs_esperado or 0.0),
                    "status_item": it.status_item or "CONFORME",
                    "detalhe_divergencia": it.detalhe_divergencia or "",
                }
            )
        return pd.DataFrame(rows)
    finally:
        db.close()


def carregar_lotes_usuario(usuario_id: int) -> pd.DataFrame:
    db = SessionLocal()
    try:
        lotes = (
            db.query(LoteImportacao)
            .filter(LoteImportacao.usuario_id == usuario_id)
            .order_by(LoteImportacao.criado_em.desc(), LoteImportacao.id.desc())
            .all()
        )
        if not lotes:
            return pd.DataFrame()
        return pd.DataFrame(
            [
                {
                    "id": l.id,
                    "nome_arquivo": l.nome_arquivo,
                    "competencia_alvo": l.competencia_alvo or "TODAS",
                    "total_arquivos_xml": int(l.total_arquivos_xml or 0),
                    "total_documentos": int(l.total_documentos or 0),
                    "total_itens": int(l.total_itens or 0),
                    "total_divergencias": int(l.total_divergencias or 0),
                    "valor_total_nf": float(l.valor_total_nf or 0.0),
                    "status": l.status,
                    "observacoes": l.observacoes or "",
                    "criado_em": l.criado_em.strftime("%d/%m/%Y %H:%M") if l.criado_em else "",
                }
                for l in lotes
            ]
        )
    finally:
        db.close()

# ==============================================================================
# FILTROS E EXPORTAÇÃO COM LINHA DE TOTAIS / RODAPÉ (CSV E XLSX)
# ==============================================================================
def aplicar_filtros_documentos(
    df: pd.DataFrame,
    competencia: str = "TODAS",
    status_auditoria: str = "TODOS",
    uf_emit: str = "TODAS",
    uf_dest: str = "TODAS",
    cfop_busca: str = "",
    ncm_busca: str = "",
    texto_busca: str = "",
    usuario_id: Optional[int] = None,
) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()

    out = df.copy()

    if competencia and competencia != "TODAS":
        out = out[out["competencia"] == competencia]

    if status_auditoria and status_auditoria != "TODOS":
        if status_auditoria == "COM_DIVERGENCIA":
            out = out[out["status_auditoria"] != StatusComparacao.CONFORME]
        else:
            out = out[out["status_auditoria"] == status_auditoria]

    if uf_emit and uf_emit != "TODAS":
        out = out[out["uf_emitente"] == uf_emit]

    if uf_dest and uf_dest != "TODAS":
        out = out[out["uf_destinatario"] == uf_dest]

    cfop_clean = somente_digitos(cfop_busca)
    ncm_clean = somente_digitos(ncm_busca)
    if (cfop_clean or ncm_clean) and not out.empty and usuario_id is not None:
        df_itens = carregar_dataframe_itens_usuario(usuario_id, out["id"].tolist())
        if not df_itens.empty:
            mask = pd.Series(True, index=df_itens.index)
            if cfop_clean:
                mask = mask & df_itens["cfop"].astype(str).str.contains(cfop_clean, na=False)
            if ncm_clean:
                mask = mask & df_itens["ncm"].astype(str).str.contains(ncm_clean, na=False)
            ids_validos = set(df_itens.loc[mask, "documento_id"].unique().tolist())
            out = out[out["id"].isin(ids_validos)]
        else:
            out = out.iloc[0:0]

    termo = (texto_busca or "").strip().lower()
    if termo and not out.empty:
        colunas_texto = [
            "chave_acesso",
            "numero_nf",
            "nome_emitente",
            "cnpj_emitente",
            "nome_destinatario",
            "cnpj_destinatario",
            "natureza_operacao",
            "resumo_auditoria",
        ]
        m_txt = pd.Series(False, index=out.index)
        for col in colunas_texto:
            if col in out.columns:
                m_txt = m_txt | out[col].astype(str).str.lower().str.contains(termo, na=False, regex=False)
        out = out[m_txt]

    return out.reset_index(drop=True)


def construir_linhas_rodape(df: pd.DataFrame, colunas_numericas: List[str]) -> Dict[str, Any]:
    rodape: Dict[str, Any] = {}
    if df is None or df.empty:
        return rodape

    for col in df.columns:
        if col in colunas_numericas:
            soma = q2(sum(to_decimal(v, ZERO) for v in df[col].tolist()))
            rodape[col] = float(soma)
        else:
            rodape[col] = ""

    primeira_col = df.columns[0]
    rodape[primeira_col] = f"TOTAL GERAL ({len(df)} registros)"
    return rodape


def gerar_csv_com_rodape(df: pd.DataFrame, colunas_numericas: List[str]) -> bytes:
    if df is None or df.empty:
        return b""
    df_export = df.copy()
    rodape = construir_linhas_rodape(df_export, colunas_numericas)
    df_final = pd.concat([df_export, pd.DataFrame([rodape])], ignore_index=True)
    buf = io.StringIO()
    df_final.to_csv(buf, index=False, sep=";", decimal=",")
    return buf.getvalue().encode("utf-8-sig")


def gerar_xlsx_com_rodape(
    df: pd.DataFrame,
    colunas_numericas: List[str],
    nome_aba: str = "Auditoria",
) -> bytes:
    if not OPENPYXL_AVAILABLE:
        return gerar_csv_com_rodape(df, colunas_numericas)

    wb = Workbook()
    ws = wb.active
    ws.title = nome_aba[:31]

    if df is None or df.empty:
        ws.append(["Sem dados para exportar"])
        out = io.BytesIO()
        wb.save(out)
        return out.getvalue()

    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    total_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    thin_side = Side(border_style="thin", color="CBD5E1")
    borda_padrao = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    cols = list(df.columns)
    ws.append(cols)
    for col_idx in range(1, len(cols) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = borda_padrao
    ws.row_dimensions[1].height = 24

    for row_idx, row in enumerate(df.itertuples(index=False), start=2):
        valores_linha = []
        for c_name in cols:
            val = getattr(row, c_name, "")
            if hasattr(val, "isoformat"):
                val = val.strftime("%d/%m/%Y %H:%M")
            valores_linha.append(val)
        ws.append(valores_linha)

        for col_idx, c_name in enumerate(cols, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = borda_padrao
            if c_name in colunas_numericas:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    linha_total_idx = len(df) + 2
    rodape = construir_linhas_rodape(df, colunas_numericas)
    ws.append([rodape.get(c_name, "") for c_name in cols])

    for col_idx, c_name in enumerate(cols, start=1):
        cell = ws.cell(row=linha_total_idx, column=col_idx)
        cell.font = total_font
        cell.fill = total_fill
        cell.border = borda_padrao
        if c_name in colunas_numericas:
            cell.number_format = "#,##0.00"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        else:
            cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[linha_total_idx].height = 22

    ws.freeze_panes = "A2"
    for col_idx, c_name in enumerate(cols, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = max(len(str(c_name)), len(str(rodape.get(c_name, ""))))
        for r in range(2, min(linha_total_idx + 1, 200)):
            v_str = str(ws.cell(row=r, column=col_idx).value or "")
            if len(v_str) > max_len:
                max_len = len(v_str)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 42)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()

# ==============================================================================
# COMPONENTES VISUAIS DO LAYOUT (BASE v5.3)
# ==============================================================================
def construir_motivos_divergencia_por_campo(
    usuario_id: int,
    documento_ids: List[int],
    df_docs_div: pd.DataFrame,
) -> Dict[str, List[str]]:
    motivos: Dict[str, List[str]] = {
        "CAMPO CST / CFOP": [],
        "CAMPO NCM": [],
        "CAMPO PIS": [],
        "CAMPO COFINS": [],
        "IBS / CBS / TOTAIS": [],
    }
    if not documento_ids:
        return motivos

    df_itens = carregar_dataframe_itens_usuario(usuario_id, documento_ids)
    if not df_itens.empty:
        for row in df_itens.itertuples(index=False):
            nf = getattr(row, "numero_nf", "") or ""
            item_num = getattr(row, "n_item", "") or ""
            cod = getattr(row, "codigo_produto", "") or "s/cód"
            ncm = str(getattr(row, "ncm", "") or "").strip()
            cfop = str(getattr(row, "cfop", "") or "").strip()
            cst_ibscbs = str(getattr(row, "cst_ibscbs", "") or "").strip()
            c_class = str(getattr(row, "c_class_trib", "") or "").strip()
            detalhe = str(getattr(row, "detalhe_divergencia", "") or "").strip()
            status_item = str(getattr(row, "status_item", "") or "")

            prefixo = f"NF {nf} • Item {item_num} ({cod})" if nf else f"Item {item_num} ({cod})"

            if len(ncm) != 8 or not ncm.isdigit():
                msg_ncm = f"{prefixo}: NCM ausente ou fora do padrão de 8 dígitos ('{ncm or 'vazio'}')."
                if msg_ncm not in motivos["CAMPO NCM"]:
                    motivos["CAMPO NCM"].append(msg_ncm)

            if not cfop or len(cfop) != 4:
                msg_cfop = f"{prefixo}: CFOP ausente ou inválido ('{cfop or 'vazio'}')."
                if msg_cfop not in motivos["CAMPO CST / CFOP"]:
                    motivos["CAMPO CST / CFOP"].append(msg_cfop)

            v_pis_xml = float(getattr(row, "valor_pis_xml", 0.0) or 0.0)
            v_pis_esp = float(getattr(row, "valor_pis_esperado", 0.0) or 0.0)
            aliq_pis = float(getattr(row, "aliq_pis_xml", 0.0) or 0.0)
            cst_pis = str(getattr(row, "cst_pis", "") or "").strip()
            if abs(v_pis_xml - v_pis_esp) > 0.02 or (v_pis_esp == 0.0 and v_pis_xml > 0.0):
                diff_pis = round(v_pis_xml - v_pis_esp, 2)
                msg_pis = (
                    f"{prefixo}: CST PIS {cst_pis or 'N/I'} (alíq. {aliq_pis:.2f}%): "
                    f"informado {fmt_brl(v_pis_xml)}, esperado {fmt_brl(v_pis_esp)} (dif. {fmt_brl(diff_pis)})."
                )
                if msg_pis not in motivos["CAMPO PIS"]:
                    motivos["CAMPO PIS"].append(msg_pis)
                msg_cst_pis = f"{prefixo}: CST PIS {cst_pis or 'N/I'} / CFOP {cfop or 'N/I'} com divergência de PIS."
                if msg_cst_pis not in motivos["CAMPO CST / CFOP"]:
                    motivos["CAMPO CST / CFOP"].append(msg_cst_pis)

            v_cof_xml = float(getattr(row, "valor_cofins_xml", 0.0) or 0.0)
            v_cof_esp = float(getattr(row, "valor_cofins_esperado", 0.0) or 0.0)
            aliq_cof = float(getattr(row, "aliq_cofins_xml", 0.0) or 0.0)
            cst_cof = str(getattr(row, "cst_cofins", "") or "").strip()
            if abs(v_cof_xml - v_cof_esp) > 0.02 or (v_cof_esp == 0.0 and v_cof_xml > 0.0):
                diff_cof = round(v_cof_xml - v_cof_esp, 2)
                msg_cof = (
                    f"{prefixo}: CST COFINS {cst_cof or 'N/I'} (alíq. {aliq_cof:.2f}%): "
                    f"informado {fmt_brl(v_cof_xml)}, esperado {fmt_brl(v_cof_esp)} (dif. {fmt_brl(diff_cof)})."
                )
                if msg_cof not in motivos["CAMPO COFINS"]:
                    motivos["CAMPO COFINS"].append(msg_cof)
                msg_cst_cof = f"{prefixo}: CST COFINS {cst_cof or 'N/I'} / CFOP {cfop or 'N/I'} com divergência de COFINS."
                if msg_cst_cof not in motivos["CAMPO CST / CFOP"]:
                    motivos["CAMPO CST / CFOP"].append(msg_cst_cof)

            v_ibs_uf_xml = float(getattr(row, "valor_ibs_uf_xml", 0.0) or 0.0)
            v_ibs_uf_esp = float(getattr(row, "valor_ibs_uf_esperado", 0.0) or 0.0)
            aliq_ibs_uf = float(getattr(row, "aliq_ibs_uf_xml", 0.0) or 0.0)

            v_ibs_mun_xml = float(getattr(row, "valor_ibs_mun_xml", 0.0) or 0.0)
            v_ibs_mun_esp = float(getattr(row, "valor_ibs_mun_esperado", 0.0) or 0.0)
            aliq_ibs_mun = float(getattr(row, "aliq_ibs_mun_xml", 0.0) or 0.0)

            v_cbs_xml = float(getattr(row, "valor_cbs_xml", 0.0) or 0.0)
            v_cbs_esp = float(getattr(row, "valor_cbs_esperado", 0.0) or 0.0)
            aliq_cbs = float(getattr(row, "aliq_cbs_xml", 0.0) or 0.0)

            bc_esp = float(getattr(row, "base_calculo_esperada", 0.0) or 0.0)

            ibs_cbs_diffs = []
            if abs(v_ibs_uf_xml - v_ibs_uf_esp) > 0.02 or (v_ibs_uf_esp == 0.0 and v_ibs_uf_xml > 0.0):
                d_uf = round(v_ibs_uf_xml - v_ibs_uf_esp, 2)
                ibs_cbs_diffs.append(
                    f"IBS UF divergente (CST {cst_ibscbs or 'N/I'}, cClassTrib {c_class or 'N/I'}, "
                    f"base {fmt_brl(bc_esp)}, alíq. {aliq_ibs_uf:.2f}%): informado {fmt_brl(v_ibs_uf_xml)}, "
                    f"esperado {fmt_brl(v_ibs_uf_esp)} (dif. {fmt_brl(d_uf)})"
                )
            if abs(v_ibs_mun_xml - v_ibs_mun_esp) > 0.02 or (v_ibs_mun_esp == 0.0 and v_ibs_mun_xml > 0.0):
                d_mun = round(v_ibs_mun_xml - v_ibs_mun_esp, 2)
                ibs_cbs_diffs.append(
                    f"IBS Mun divergente (CST {cst_ibscbs or 'N/I'}, cClassTrib {c_class or 'N/I'}, "
                    f"base {fmt_brl(bc_esp)}, alíq. {aliq_ibs_mun:.2f}%): informado {fmt_brl(v_ibs_mun_xml)}, "
                    f"esperado {fmt_brl(v_ibs_mun_esp)} (dif. {fmt_brl(d_mun)})"
                )
            if abs(v_cbs_xml - v_cbs_esp) > 0.02 or (v_cbs_esp == 0.0 and v_cbs_xml > 0.0):
                d_cbs = round(v_cbs_xml - v_cbs_esp, 2)
                ibs_cbs_diffs.append(
                    f"CBS divergente (CST {cst_ibscbs or 'N/I'}, cClassTrib {c_class or 'N/I'}, "
                    f"base {fmt_brl(bc_esp)}, alíq. {aliq_cbs:.2f}%): informado {fmt_brl(v_cbs_xml)}, "
                    f"esperado {fmt_brl(v_cbs_esp)} (dif. {fmt_brl(d_cbs)})"
                )

            if ibs_cbs_diffs:
                msg_ibs = f"{prefixo}: " + "; ".join(ibs_cbs_diffs) + "."
                if msg_ibs not in motivos["IBS / CBS / TOTAIS"]:
                    motivos["IBS / CBS / TOTAIS"].append(msg_ibs)

            if detalhe and status_item != StatusComparacao.CONFORME and not ibs_cbs_diffs:
                msg_det = f"{prefixo}: {detalhe}"
                if msg_det not in motivos["IBS / CBS / TOTAIS"]:
                    motivos["IBS / CBS / TOTAIS"].append(msg_det)

    if df_docs_div is not None and not df_docs_div.empty:
        for row in df_docs_div.itertuples(index=False):
            nf = getattr(row, "numero_nf", "") or ""
            resumo = str(getattr(row, "resumo_auditoria", "") or "").strip()
            diff_tot = float(getattr(row, "diferenca_ibs_cbs", 0.0) or 0.0)
            if resumo and not any(nf in item for item in motivos["IBS / CBS / TOTAIS"]):
                msg_doc = f"NF {nf or 's/n'} (dif. total {fmt_brl(diff_tot)}): {resumo}"
                motivos["IBS / CBS / TOTAIS"].append(msg_doc)

    return motivos


def render_motivos_divergencia_por_campo(
    usuario_id: int,
    df_div: pd.DataFrame,
) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">🔍 Motivos de Divergência por Campo</div>', unsafe_allow_html=True)
    if df_div is None or df_div.empty:
        st.info("Nenhuma ocorrência detalhada por campo para os filtros atuais.")
        st.markdown("</div>", unsafe_allow_html=True)
        return

    doc_ids = [int(x) for x in df_div["id"].dropna().tolist()] if "id" in df_div.columns else []
    motivos = construir_motivos_divergencia_por_campo(usuario_id, doc_ids, df_div)

    import html as _html
    cards_html = ['<div class="div-motivos-grid">']
    for titulo, linhas in motivos.items():
        if linhas:
            corpo = _html.escape("\n\n".join(linhas[:8]))
            if len(linhas) > 8:
                corpo += f"\n\n(+{len(linhas) - 8} ocorrência(s) adicional(is))"
        else:
            corpo = "Sem divergências identificadas neste grupo."
        cards_html.append(
            f'<div class="div-motivo-card">'
            f'<div class="div-motivo-titulo">{_html.escape(titulo)}</div>'
            f'<div class="div-motivo-texto">{corpo}</div>'
            f'</div>'
        )
    cards_html.append("</div>")
    st.markdown("".join(cards_html), unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)


def render_banner_superior(usuario: Optional[Usuario] = None) -> None:
    usuario_badge = (
        f"👤 {usuario.nome} ({usuario.email})" if usuario is not None else "🔒 Acesso Restrito"
    )
    st.markdown(
        f"""
        <div class="gadfiscal-banner">
            <div class="gadfiscal-banner-top">
                <div>
                    <h1 class="gadfiscal-title">📊 GADFISCAL — Auditoria Fiscal IBS / CBS / PIS / COFINS</h1>
                    <p class="gadfiscal-subtitle">
                        Validação de NF-e / NFC-e (XML / ZIP), conferência de bases e alíquotas, regras configuráveis e isolamento multi-usuário • v5.4
                    </p>
                </div>
                <div class="gadfiscal-badge">{usuario_badge}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_kpi_grid(cards: List[Tuple[str, str, str, str]]) -> None:
    cols = st.columns(len(cards))
    for col, (label, valor, sub, accent) in zip(cols, cards):
        with col:
            st.markdown(
                f"""
                <div class="kpi-card kpi-accent-{accent}">
                    <div class="kpi-label">{label}</div>
                    <div class="kpi-value">{valor}</div>
                    <div class="kpi-sub">{sub}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

# ==============================================================================
# TELA DE AUTENTICAÇÃO (LOGIN / CADASTRO)
# ==============================================================================
def render_tela_autenticacao() -> None:
    render_banner_superior(None)

    _, col_center, _ = st.columns([1, 1.35, 1])
    with col_center:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown("### 🔐 Autenticação do Usuário")
        st.caption(
            "Cada usuário possui suas próprias importações, lotes, regras tributárias e relatórios isolados no banco de dados."
        )

        aba_login, aba_cadastro = st.tabs(["Entrar", "Criar Conta"])

        with aba_login:
            with st.form("form_login_gadfiscal", clear_on_submit=False):
                email_login = st.text_input("E-mail", value="admin@gadfiscal.local", placeholder="seu@email.com")
                senha_login = st.text_input("Senha", type="password", placeholder="••••••••")
                submitted_login = st.form_submit_button("Acessar Sistema", type="primary", use_container_width=True)

                if submitted_login:
                    user = autenticar_usuario(email_login, senha_login)
                    if user:
                        st.session_state["usuario_id"] = user.id
                        st.session_state["usuario_nome"] = user.nome
                        st.session_state["usuario_email"] = user.email
                        st.session_state["usuario_papel"] = user.papel
                        st.rerun()
                    else:
                        st.error("E-mail ou senha inválidos.")

        with aba_cadastro:
            with st.form("form_cadastro_gadfiscal", clear_on_submit=True):
                nome_cad = st.text_input("Nome completo", placeholder="Ex.: Ana Paula Souza")
                email_cad = st.text_input("E-mail", placeholder="ana.souza@escritorio.com.br")
                senha_cad = st.text_input("Senha (mín. 6 caracteres)", type="password")
                senha_cad_2 = st.text_input("Confirmar senha", type="password")
                submitted_cad = st.form_submit_button("Cadastrar Usuário", use_container_width=True)

                if submitted_cad:
                    if senha_cad != senha_cad_2:
                        st.error("As senhas não coincidem.")
                    else:
                        ok, msg = cadastrar_usuario(nome_cad, email_cad, senha_cad)
                        if ok:
                            st.success(msg)
                        else:
                            st.error(msg)

        st.markdown("</div>", unsafe_allow_html=True)

# ==============================================================================
# APLICAÇÃO PRINCIPAL (LAYOUT v5.3 + ATUALIZAÇÕES v5.4)
# ==============================================================================
def main() -> None:
    if "usuario_id" not in st.session_state or not st.session_state["usuario_id"]:
        render_tela_autenticacao()
        return

    usuario_id = int(st.session_state["usuario_id"])
    db = SessionLocal()
    try:
        usuario = db.query(Usuario).filter(Usuario.id == usuario_id, Usuario.ativo == True).first()
    finally:
        db.close()

    if not usuario:
        st.session_state.clear()
        render_tela_autenticacao()
        return

    render_banner_superior(usuario)

    df_docs_all = carregar_dataframe_documentos_usuario(usuario.id)
    df_lotes = carregar_lotes_usuario(usuario.id)
    regras_usuario = obter_regras_usuario(usuario.id)

    with st.sidebar:
        st.markdown("### 👤 Sessão do Usuário")
        st.write(f"**{usuario.nome}**")
        st.caption(f"{usuario.email} • Papel: {usuario.papel}")
        if st.button("🚪 Sair da Conta", use_container_width=True):
            for k in list(st.session_state.keys()):
                del st.session_state[k]
            st.rerun()

        st.divider()
        st.markdown("### 📥 Importar NF-e (XML / ZIP)")
        competencias_existentes = sorted(
            [c for c in (df_docs_all["competencia"].dropna().unique().tolist() if not df_docs_all.empty else []) if c]
        )
        opcoes_comp_upload = ["TODAS"] + competencias_existentes + ["Informar manualmente..."]
        sel_comp_upload = st.selectbox(
            "Validar competência do lote (AAAA-MM)",
            options=opcoes_comp_upload,
            index=0,
            help="Escolha 'TODAS' para aceitar qualquer competência ou selecione um mês específico para validar.",
        )
        comp_alvo = None
        if sel_comp_upload == "Informar manualmente...":
            comp_manual = st.text_input("Competência alvo (AAAA-MM)", value="2026-01", max_chars=7).strip()
            if re.match(r"^\d{4}-\d{2}$", comp_manual):
                comp_alvo = comp_manual
            elif comp_manual:
                st.warning("Use o formato AAAA-MM (ex.: 2026-01).")
        elif sel_comp_upload != "TODAS":
            comp_alvo = sel_comp_upload

        substituir_dup = st.checkbox("Substituir NF-e duplicada (mesma chave)", value=True)
        arquivos_upload = st.file_uploader(
            "Selecione arquivos .xml ou .zip",
            type=["xml", "zip"],
            accept_multiple_files=True,
            key=f"uploader_xml_zip_{usuario.id}",
        )

        if st.button("🚀 Processar e Importar", type="primary", use_container_width=True):
            if not arquivos_upload:
                st.warning("Selecione pelo menos um arquivo .xml ou .zip antes de importar.")
            else:
                with st.spinner("Extraindo XMLs, auditando IBS/CBS/PIS/COFINS e salvando no banco..."):
                    xmls_list, avisos_extr = extrair_xmls_de_uploads(arquivos_upload)
                    for av in avisos_extr:
                        st.warning(av)
                    if not xmls_list:
                        st.error("Nenhum arquivo .xml válido foi encontrado nos uploads selecionados.")
                    else:
                        nomes_resumo = ", ".join(getattr(u, "name", "arquivo") for u in arquivos_upload[:3])
                        if len(arquivos_upload) > 3:
                            nomes_resumo += f" (+{len(arquivos_upload) - 3})"
                        res = importar_lote_usuario(
                            usuario_id=usuario.id,
                            nome_lote=nomes_resumo,
                            xmls_extraidos=xmls_list,
                            competencia_alvo=comp_alvo,
                            substituir_duplicadas=substituir_dup,
                        )
                        st.session_state["ultimo_resultado_importacao"] = res
                        st.rerun()

        st.divider()
        st.markdown("### 🔎 Filtros Globais")
        comp_filtro = st.selectbox(
            "Competência",
            options=["TODAS"] + competencias_existentes,
            index=0,
            key="filtro_comp",
        )
        status_filtro = st.selectbox(
            "Status da Auditoria",
            options=[
                "TODOS",
                "COM_DIVERGENCIA",
                StatusComparacao.CONFORME,
                StatusComparacao.DIVERGENTE,
                StatusComparacao.PREENCHIDA_SEM_PREVISAO,
                StatusComparacao.NAO_APLICAVEL_SEM_PREVISAO,
            ],
            index=0,
            key="filtro_status",
        )
        ufs_emit = ["TODAS"] + sorted(
            [u for u in (df_docs_all["uf_emitente"].dropna().unique().tolist() if not df_docs_all.empty else []) if u]
        )
        ufs_dest = ["TODAS"] + sorted(
            [u for u in (df_docs_all["uf_destinatario"].dropna().unique().tolist() if not df_docs_all.empty else []) if u]
        )
        uf_emit_filtro = st.selectbox("UF Emitente", options=ufs_emit, index=0, key="filtro_uf_emit")
        uf_dest_filtro = st.selectbox("UF Destinatário", options=ufs_dest, index=0, key="filtro_uf_dest")
        cfop_filtro = st.text_input("Filtrar por CFOP (nos itens)", placeholder="Ex.: 5102, 5202", key="filtro_cfop")
        ncm_filtro = st.text_input("Filtrar por NCM (nos itens)", placeholder="Ex.: 8471, 2202", key="filtro_ncm")
        texto_filtro = st.text_input(
            "Busca livre (NF, Emitente, Destinatário, Chave)",
            placeholder="Digite para filtrar...",
            key="filtro_texto",
        )

    ultimo_res = st.session_state.pop("ultimo_resultado_importacao", None)
    if ultimo_res:
        if ultimo_res.get("competencia_ok"):
            st.success(
                f"Lote importado: **{ultimo_res['total_documentos']} NF-e(s)** e **{ultimo_res['total_itens']} item(ns)** "
                f"a partir de **{ultimo_res['total_arquivos_xml']} XML(s)** • Divergências: **{ultimo_res['total_divergencias']}**."
            )
        else:
            st.warning(
                f"Lote importado com alerta de competência: **{ultimo_res['total_documentos']} NF-e(s)** salvas. "
                + " ".join(ultimo_res.get("alertas_competencia", []))
            )
        if ultimo_res.get("xmls_invalidos"):
            st.info(f"Arquivos ignorados por não serem NF-e XML válida: {len(ultimo_res['xmls_invalidos'])}.")

    df_docs = aplicar_filtros_documentos(
        df=df_docs_all,
        competencia=comp_filtro,
        status_auditoria=status_filtro,
        uf_emit=uf_emit_filtro,
        uf_dest=uf_dest_filtro,
        cfop_busca=cfop_filtro,
        ncm_busca=ncm_filtro,
        texto_busca=texto_filtro,
        usuario_id=usuario.id,
    )

    total_nf_qtd = len(df_docs)
    soma_nf = q2(sum(to_decimal(x, ZERO) for x in df_docs["valor_total_nf"].tolist())) if not df_docs.empty else ZERO
    soma_ibs_cbs_xml = (
        q2(sum(to_decimal(x, ZERO) for x in df_docs["valor_ibs_cbs_xml"].tolist())) if not df_docs.empty else ZERO
    )
    soma_ibs_cbs_esp = (
        q2(sum(to_decimal(x, ZERO) for x in df_docs["valor_ibs_cbs_esperado"].tolist())) if not df_docs.empty else ZERO
    )
    soma_diff_ibs_cbs = (
        q2(sum(to_decimal(x, ZERO) for x in df_docs["diferenca_ibs_cbs"].tolist())) if not df_docs.empty else ZERO
    )
    qtd_docs_div = (
        int((df_docs["status_auditoria"] == StatusComparacao.DIVERGENTE).sum()) if not df_docs.empty else 0
    )

    render_kpi_grid(
        [
            ("NF-e Auditadas", f"{total_nf_qtd}", "Escopo isolado do usuário", "blue"),
            ("Valor Total NF-e", fmt_brl(soma_nf), "Soma dos documentos filtrados", "slate"),
            ("IBS + CBS (XML)", fmt_brl(soma_ibs_cbs_xml), "IBS UF + IBS Mun + CBS", "teal"),
            ("IBS + CBS (Esperado)", fmt_brl(soma_ibs_cbs_esp), "Conforme regras ativas", "green"),
            ("Diferença IBS + CBS", fmt_brl(soma_diff_ibs_cbs), f"{qtd_docs_div} NF-e(s) divergente(s)", "red" if qtd_docs_div > 0 else "amber"),
        ]
    )

    st.write("")

    aba_resumo, aba_docs, aba_itens, aba_regras, aba_lotes = st.tabs(
        [
            "📈 Resumo & Diagnóstico",
            "📄 Documentos (NF-e)",
            "🧾 Itens & Tributos",
            "⚙️ Regras Tributárias",
            "📦 Lotes & Manutenção",
        ]
    )

    with aba_resumo:
        if df_docs.empty:
            st.info(
                "Nenhuma NF-e encontrada para os filtros atuais. Importe arquivos `.xml` ou `.zip` na barra lateral "
                "ou ajuste os filtros."
            )
        else:
            c1, c2 = st.columns([1.15, 1.0])
            with c1:
                st.markdown('<div class="section-card">', unsafe_allow_html=True)
                st.markdown('<div class="section-title">Distribuição por Status de Auditoria</div>', unsafe_allow_html=True)
                status_counts = df_docs["status_auditoria"].value_counts().reset_index()
                status_counts.columns = ["Status", "Quantidade de NF-e"]
                st.dataframe(status_counts, use_container_width=True, hide_index=True)
                st.markdown("</div>", unsafe_allow_html=True)

            with c2:
                st.markdown('<div class="section-card">', unsafe_allow_html=True)
                st.markdown('<div class="section-title">Consolidado por Competência (AAAA-MM)</div>', unsafe_allow_html=True)
                comp_grp = (
                    df_docs.groupby("competencia", dropna=False)
                    .agg(
                        qtd_nf=("id", "count"),
                        total_nf=("valor_total_nf", "sum"),
                        ibs_cbs_xml=("valor_ibs_cbs_xml", "sum"),
                        ibs_cbs_esp=("valor_ibs_cbs_esperado", "sum"),
                        diff_ibs_cbs=("diferenca_ibs_cbs", "sum"),
                    )
                    .reset_index()
                )
                st.dataframe(comp_grp, use_container_width=True, hide_index=True)
                st.markdown("</div>", unsafe_allow_html=True)

            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">Principais Ocorrências / Divergências</div>', unsafe_allow_html=True)
            df_div = df_docs[df_docs["qtd_divergencias"] > 0]
            if df_div.empty:
                st.success("Nenhuma divergência registrada nas NF-e filtradas.")
            else:
                cols_div = [
                    "numero_nf",
                    "serie_nf",
                    "competencia",
                    "nome_emitente",
                    "status_auditoria",
                    "qtd_divergencias",
                    "diferenca_ibs_cbs",
                    "resumo_auditoria",
                    " ",
                ]
                df_div_exib = df_div.copy()
                df_div_exib[" "] = ""
                st.dataframe(
                    df_div_exib[cols_div],
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "resumo_auditoria": st.column_config.TextColumn(
                            "resumo_auditoria",
                            width="large",
                        ),
                        " ": st.column_config.TextColumn(
                            " ",
                            width="small",
                        ),
                    },
                )
            st.markdown("</div>", unsafe_allow_html=True)
            render_motivos_divergencia_por_campo(usuario.id, df_div)

    with aba_docs:
        if df_docs.empty:
            st.info("Nenhum documento fiscal disponível com os filtros selecionados.")
        else:
            cols_vis_docs = [
                "numero_nf",
                "serie_nf",
                "data_emissao_fmt",
                "competencia",
                "cnpj_emitente_fmt",
                "nome_emitente",
                "uf_emitente",
                "uf_destinatario",
                "finalidade_desc",
                "valor_produtos",
                "valor_ibs_uf",
                "valor_ibs_mun",
                "valor_cbs",
                "valor_ibs_cbs_xml",
                "valor_ibs_cbs_esperado",
                "diferenca_ibs_cbs",
                "valor_total_nf",
                "status_auditoria",
                "qtd_divergencias",
                "resumo_auditoria",
                "chave_acesso",
            ]
            cols_num_docs = [
                "valor_produtos",
                "valor_ibs_uf",
                "valor_ibs_mun",
                "valor_cbs",
                "valor_ibs_cbs_xml",
                "valor_ibs_cbs_esperado",
                "diferenca_ibs_cbs",
                "valor_total_nf",
                "qtd_divergencias",
            ]

            st.dataframe(df_docs[cols_vis_docs], use_container_width=True, hide_index=True)

            dcol1, dcol2 = st.columns(2)
            with dcol1:
                st.download_button(
                    "⬇️ Exportar Documentos (CSV com Total)",
                    data=gerar_csv_com_rodape(df_docs[cols_vis_docs], cols_num_docs),
                    file_name=f"gadfiscal_documentos_{usuario.id}.csv",
                    mime="text/csv",
                    use_container_width=True,
                )
            with dcol2:
                st.download_button(
                    "⬇️ Exportar Documentos (XLSX com Total)",
                    data=gerar_xlsx_com_rodape(df_docs[cols_vis_docs], cols_num_docs, nome_aba="Documentos"),
                    file_name=f"gadfiscal_documentos_{usuario.id}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

    with aba_itens:
        if df_docs.empty:
            st.info("Nenhum item disponível porque não há documentos no filtro atual.")
        else:
            df_itens = carregar_dataframe_itens_usuario(usuario.id, df_docs["id"].tolist())
            cfop_c = somente_digitos(cfop_filtro)
            ncm_c = somente_digitos(ncm_filtro)
            if not df_itens.empty:
                if cfop_c:
                    df_itens = df_itens[df_itens["cfop"].astype(str).str.contains(cfop_c, na=False)]
                if ncm_c:
                    df_itens = df_itens[df_itens["ncm"].astype(str).str.contains(ncm_c, na=False)]

            if df_itens.empty:
                st.info("Nenhum item encontrado para os filtros atuais.")
            else:
                cols_vis_itens = [
                    "numero_nf",
                    "competencia",
                    "n_item",
                    "codigo_produto",
                    "descricao",
                    "ncm",
                    "cfop",
                    "valor_bruto",
                    "valor_desconto",
                    "base_calculo_esperada",
                    "cst_ibscbs",
                    "c_class_trib",
                    "status_ibs_uf",
                    "valor_ibs_uf_xml",
                    "valor_ibs_uf_esperado",
                    "status_ibs_mun",
                    "valor_ibs_mun_xml",
                    "valor_ibs_mun_esperado",
                    "status_cbs",
                    "valor_cbs_xml",
                    "valor_cbs_esperado",
                    "valor_pis_xml",
                    "valor_pis_esperado",
                    "valor_cofins_xml",
                    "valor_cofins_esperado",
                    "status_item",
                    "detalhe_divergencia",
                ]
                cols_num_itens = [
                    "valor_bruto",
                    "valor_desconto",
                    "base_calculo_esperada",
                    "valor_ibs_uf_xml",
                    "valor_ibs_uf_esperado",
                    "valor_ibs_mun_xml",
                    "valor_ibs_mun_esperado",
                    "valor_cbs_xml",
                    "valor_cbs_esperado",
                    "valor_pis_xml",
                    "valor_pis_esperado",
                    "valor_cofins_xml",
                    "valor_cofins_esperado",
                ]

                st.dataframe(df_itens[cols_vis_itens], use_container_width=True, hide_index=True)

                icol1, icol2 = st.columns(2)
                with icol1:
                    st.download_button(
                        "⬇️ Exportar Itens (CSV com Total)",
                        data=gerar_csv_com_rodape(df_itens[cols_vis_itens], cols_num_itens),
                        file_name=f"gadfiscal_itens_{usuario.id}.csv",
                        mime="text/csv",
                        use_container_width=True,
                    )
                with icol2:
                    st.download_button(
                        "⬇️ Exportar Itens (XLSX com Total)",
                        data=gerar_xlsx_com_rodape(df_itens[cols_vis_itens], cols_num_itens, nome_aba="Itens"),
                        file_name=f"gadfiscal_itens_{usuario.id}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )

    with aba_regras:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Regras Tributárias Cadastradas do Usuário</div>', unsafe_allow_html=True)
        if regras_usuario:
            df_r = pd.DataFrame(
                [
                    {
                        "ID": r.id,
                        "Prioridade": r.prioridade,
                        "Ativa": "Sim" if r.ativa else "Não",
                        "Nome da Regra": r.nome_regra,
                        "NCM Prefixo": r.ncm_prefixo or "-",
                        "CFOP": r.cfop or "-",
                        "UF Orig.": r.uf_origem or "-",
                        "UF Dest.": r.uf_destino or "-",
                        "IBS UF (%)": r.aliq_ibs_uf_esperada,
                        "IBS Mun (%)": r.aliq_ibs_mun_esperada,
                        "CBS (%)": r.aliq_cbs_esperada,
                        "PIS (%)": r.aliq_pis_esperada,
                        "COFINS (%)": r.aliq_cofins_esperada,
                    }
                    for r in regras_usuario
                ]
            )
            st.dataframe(df_r, use_container_width=True, hide_index=True)
        else:
            st.info("Nenhuma regra cadastrada ainda.")
        st.markdown("</div>", unsafe_allow_html=True)

        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Cadastrar Nova Regra Tributária</div>', unsafe_allow_html=True)
        with st.form("form_nova_regra_app", clear_on_submit=True):
            r_col1, r_col2, r_col3 = st.columns(3)
            with r_col1:
                nome_regra = st.text_input("Nome da regra", placeholder="Ex.: Tributação Padrão 2026")
                prioridade = st.number_input("Prioridade (menor = primeiro)", min_value=1, max_value=999, value=10)
                ativa = st.checkbox("Regra ativa", value=True)
            with r_col2:
                ncm_pref = st.text_input("Prefixo NCM (opcional)", placeholder="Ex.: 8471")
                cfop_reg = st.text_input("CFOP exato (opcional)", placeholder="Ex.: 5102")
                uf_o = st.text_input("UF Origem (opcional)", max_chars=2, placeholder="Ex.: RJ")
                uf_d = st.text_input("UF Destino (opcional)", max_chars=2, placeholder="Ex.: SP")
            with r_col3:
                aliq_ibs_uf = st.number_input("Alíquota IBS UF esperada (%)", min_value=0.0, max_value=100.0, value=0.10, step=0.01, format="%.4f")
                aliq_ibs_mun = st.number_input("Alíquota IBS Mun esperada (%)", min_value=0.0, max_value=100.0, value=0.00, step=0.01, format="%.4f")
                aliq_cbs = st.number_input("Alíquota CBS esperada (%)", min_value=0.0, max_value=100.0, value=0.90, step=0.01, format="%.4f")
                aliq_pis = st.number_input("Alíquota PIS esperada (%)", min_value=0.0, max_value=100.0, value=1.65, step=0.01, format="%.4f")
                aliq_cofins = st.number_input("Alíquota COFINS esperada (%)", min_value=0.0, max_value=100.0, value=7.60, step=0.01, format="%.4f")

            b_col1, b_col2, b_col3, b_col4 = st.columns(4)
            with b_col1:
                inc_fr = st.checkbox("Incluir Frete na BC", value=True)
            with b_col2:
                inc_sg = st.checkbox("Incluir Seguro na BC", value=True)
            with b_col3:
                inc_ou = st.checkbox("Incluir Outras na BC", value=True)
            with b_col4:
                ab_ds = st.checkbox("Abater Desconto na BC", value=True)

            obs_regra = st.text_input("Observação da regra", placeholder="Detalhes de aplicação...")
            if st.form_submit_button("💾 Salvar Regra", type="primary"):
                ok, msg = salvar_regra_usuario(
                    usuario.id,
                    {
                        "nome_regra": nome_regra,
                        "prioridade": prioridade,
                        "ativa": ativa,
                        "ncm_prefixo": ncm_pref,
                        "cfop": cfop_reg,
                        "uf_origem": uf_o,
                        "uf_destino": uf_d,
                        "aliq_ibs_uf_esperada": aliq_ibs_uf,
                        "aliq_ibs_mun_esperada": aliq_ibs_mun,
                        "aliq_cbs_esperada": aliq_cbs,
                        "aliq_pis_esperada": aliq_pis,
                        "aliq_cofins_esperada": aliq_cofins,
                        "incluir_frete_bc": inc_fr,
                        "incluir_seguro_bc": inc_sg,
                        "incluir_outras_bc": inc_ou,
                        "abater_desconto_bc": ab_ds,
                        "observacao": obs_regra,
                    },
                )
                if ok:
                    st.success(msg)
                    st.rerun()
                else:
                    st.error(msg)
        st.markdown("</div>", unsafe_allow_html=True)

        if regras_usuario:
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">Excluir Regra Existente</div>', unsafe_allow_html=True)
            mapa_regras = {f"#{r.id} — {r.nome_regra}": r.id for r in regras_usuario}
            regra_sel_label = st.selectbox("Selecione uma regra para excluir", options=list(mapa_regras.keys()))
            if st.button("🗑️ Excluir Regra Selecionada"):
                if excluir_regra_usuario(usuario.id, mapa_regras[regra_sel_label]):
                    st.success("Regra removida.")
                    st.rerun()
            st.markdown("</div>", unsafe_allow_html=True)

    with aba_lotes:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Histórico de Lotes Importados</div>', unsafe_allow_html=True)
        if df_lotes.empty:
            st.info("Nenhum lote importado até o momento.")
        else:
            st.dataframe(df_lotes, use_container_width=True, hide_index=True)
        st.markdown("</div>", unsafe_allow_html=True)

        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Reauditoria e Limpeza de Dados do Usuário</div>', unsafe_allow_html=True)
        mcol1, mcol2 = st.columns(2)
        with mcol1:
            if st.button("🔄 Reauditar Todas as NF-e com as Regras Atuais", use_container_width=True):
                with st.spinner("Reprocessando documentos e itens..."):
                    qtd_d, qtd_div = reauditar_documentos_usuario(usuario.id)
                st.success(f"Reauditoria concluída: {qtd_d} NF-e(s) atualizada(s) • {qtd_div} divergência(s).")
                st.rerun()
        with mcol2:
            confirmar_limpeza = st.checkbox("Confirmo que desejo apagar todas as minhas NF-e e lotes importados")
            if st.button("🧹 Limpar Meus Dados Importados", disabled=not confirmar_limpeza, use_container_width=True):
                limpar_dados_usuario(usuario.id)
                st.success("Todos os seus documentos e lotes importados foram removidos.")
                st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)


if __name__ == "__main__":
    main()
