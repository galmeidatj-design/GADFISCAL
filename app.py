import base64
import html as _html
import io
import json
import os
import re
import zipfile
import hashlib
from dataclasses import dataclass
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Optional, Dict, Any, List, Tuple, Set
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
    UniqueConstraint,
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

CSTS_CREDITO_PIS_COFINS = {
    "50", "51", "52", "53", "54", "55", "56",
    "60", "61", "62", "63", "64", "65", "66", "67",
}

CSS_GADFISCAL = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        background-color: #f8fafc;
    }

    .main .block-container {
        padding-top: 1.0rem;
        padding-bottom: 2.5rem;
        max-width: 1460px;
    }

    .gadfiscal-banner {
        background: linear-gradient(120deg, #061326 0%, #0b2545 55%, #0c4a6e 100%);
        color: #f8fafc;
        padding: 1.25rem 1.65rem;
        border-radius: 14px;
        box-shadow: 0 10px 24px -6px rgba(6, 19, 38, 0.28);
        border: 1px solid rgba(255, 255, 255, 0.08);
    }
    .gadfiscal-pills-row {
        display: flex;
        flex-wrap: wrap;
        gap: 0.5rem;
        margin-bottom: 0.75rem;
    }
    .gadfiscal-pill-dark {
        background: rgba(255, 255, 255, 0.10);
        border: 1px solid rgba(255, 255, 255, 0.16);
        color: #e2e8f0;
        padding: 0.22rem 0.65rem;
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
        padding: 0.22rem 0.65rem;
        border-radius: 6px;
        font-size: 0.70rem;
        font-weight: 800;
        letter-spacing: 0.03em;
        text-transform: uppercase;
    }
    .gadfiscal-title {
        font-size: 1.75rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        margin: 0 0 0.35rem 0;
        color: #ffffff;
        line-height: 1.15;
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
        padding: 0.85rem 1.05rem;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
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
        margin-bottom: 0.35rem;
        display: flex;
        align-items: center;
        gap: 0.35rem;
    }
    .kpi-value-blue { font-size: 1.45rem; font-weight: 800; color: #0284c7; line-height: 1.2; }
    .kpi-value-purple { font-size: 1.45rem; font-weight: 800; color: #6d28d9; line-height: 1.2; }
    .kpi-value-green { font-size: 1.45rem; font-weight: 800; color: #15803d; line-height: 1.2; }
    .kpi-value-amber { font-size: 1.45rem; font-weight: 800; color: #b45309; line-height: 1.2; }
    .kpi-value-red { font-size: 1.45rem; font-weight: 800; color: #dc2626; line-height: 1.2; }

    .section-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 1.1rem 1.25rem;
        margin-bottom: 1rem;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
    }
    .section-title {
        font-size: 1.08rem;
        font-weight: 800;
        color: #0f172a;
        margin: 0 0 0.65rem 0;
    }

    .div-motivos-grid {
        display: grid;
        grid-template-columns: repeat(5, minmax(0, 1fr));
        gap: 0.8rem;
        margin-top: 0.5rem;
        margin-bottom: 1.0rem;
    }
    @media (max-width: 1100px) {
        .div-motivos-grid {
            grid-template-columns: repeat(2, minmax(0, 1fr));
        }
    }
    @media (max-width: 640px) {
        .div-motivos-grid {
            grid-template-columns: 1fr;
        }
    }
    .div-motivo-card-ok {
        background: #f0fdf4;
        border: 1px solid #86efac;
        border-radius: 10px;
        padding: 0.85rem 0.95rem;
    }
    .div-motivo-titulo-ok {
        font-size: 0.78rem;
        font-weight: 800;
        text-transform: uppercase;
        color: #166534;
        margin-bottom: 0.35rem;
    }
    .div-motivo-texto-ok {
        font-size: 0.82rem;
        color: #15803d;
        font-weight: 500;
    }
    .div-motivo-card-err {
        background: #fff5f5;
        border: 1px solid #fca5a5;
        border-radius: 10px;
        padding: 0.85rem 0.95rem;
    }
    .div-motivo-titulo-err {
        font-size: 0.78rem;
        font-weight: 800;
        text-transform: uppercase;
        color: #991b1b;
        margin-bottom: 0.35rem;
    }
    .div-motivo-texto-err {
        font-size: 0.79rem;
        line-height: 1.42;
        color: #991b1b;
        white-space: pre-line;
        word-break: break-word;
    }

    .stTabs [data-baseweb="tab-list"] {
        gap: 0.2rem;
        border-bottom: 1px solid #e2e8f0;
        flex-wrap: wrap;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px 8px 0 0;
        padding: 0.48rem 0.78rem;
        font-weight: 600;
        font-size: 0.82rem;
    }
</style>
"""
st.markdown(CSS_GADFISCAL, unsafe_allow_html=True)


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


# ==============================================================================
# OVERLAY BLOQUEANTE DE TELA CHEIA PARA IMPORTAÇÃO E VALIDAÇÃO DE XMLs
# ==============================================================================
def _render_xml_blocking_overlay(titulo: str, detalhe: str, progresso: Optional[float] = None) -> None:
    barra_html = ""
    if progresso is not None:
        pct = max(0, min(100, int(float(progresso) * 100)))
        barra_html = (
            f'<div style="width:100%;background:#e2e8f0;border-radius:999px;height:10px;'
            f'margin-top:14px;overflow:hidden;">'
            f'<div style="width:{pct}%;background:#0d7a63;height:100%;transition:width 0.2s ease;"></div>'
            f'</div>'
            f'<div style="font-size:0.8rem;color:#334155;margin-top:6px;font-weight:700;">'
            f'{pct}% concluído</div>'
        )

    st.markdown(
        f"""
        <style>
            .xml-lock-backdrop {{
                position: fixed;
                inset: 0;
                width: 100vw;
                height: 100vh;
                background-color: rgba(6, 19, 38, 0.78);
                backdrop-filter: blur(3px);
                z-index: 9999999;
                display: flex;
                align-items: center;
                justify-content: center;
                pointer-events: all;
                cursor: wait;
            }}
            .xml-lock-box {{
                background: #ffffff;
                color: #0f172a;
                width: min(92vw, 460px);
                padding: 28px 32px;
                border-radius: 14px;
                border-top: 5px solid #0d7a63;
                box-shadow: 0 24px 60px rgba(0, 0, 0, 0.42);
                text-align: center;
                font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
            }}
            .xml-lock-spinner {{
                width: 44px;
                height: 44px;
                margin: 0 auto 16px auto;
                border: 4px solid #e2e8f0;
                border-top: 4px solid #0d7a63;
                border-radius: 50%;
                animation: xmlLockSpin 0.85s linear infinite;
            }}
            @keyframes xmlLockSpin {{
                0% {{ transform: rotate(0deg); }}
                100% {{ transform: rotate(360deg); }}
            }}
            .xml-lock-title {{
                font-size: 1.08rem;
                font-weight: 800;
                margin-bottom: 6px;
                color: #0f172a;
            }}
            .xml-lock-desc {{
                font-size: 0.88rem;
                color: #475569;
                line-height: 1.45;
            }}
        </style>
        <div class="xml-lock-backdrop" role="dialog" aria-modal="true" aria-live="assertive">
            <div class="xml-lock-box">
                <div class="xml-lock-spinner"></div>
                <div class="xml-lock-title">{_html.escape(titulo)}</div>
                <div class="xml-lock-desc">{_html.escape(detalhe)}</div>
                {barra_html}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


class OverlayXML:
    def __init__(
        self,
        titulo: str = "Importando e validando XMLs...",
        detalhe: str = "Processando arquivos e validando regras fiscais. Não clique em outras opções.",
    ):
        self.titulo = titulo
        self.detalhe = detalhe
        self._slot = st.empty()

    def __enter__(self):
        st.session_state["xml_importacao_ativa"] = True
        self.atualizar(self.titulo, self.detalhe, 0.05)
        return self

    def atualizar(
        self,
        titulo: Optional[str] = None,
        detalhe: Optional[str] = None,
        progresso: Optional[float] = None,
    ) -> None:
        if titulo is not None:
            self.titulo = titulo
        if detalhe is not None:
            self.detalhe = detalhe
        with self._slot.container():
            _render_xml_blocking_overlay(self.titulo, self.detalhe, progresso)

    def __exit__(self, exc_type, exc_val, exc_tb):
        st.session_state["xml_importacao_ativa"] = False
        self._slot.empty()


# ==============================================================================
# ESTRUTURAS DE DADOS DA AUDITORIA FISCAL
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
    return "sqlite:///gadfiscal_v5_5.db"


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
    username = Column(String(80), unique=True, nullable=True, index=True)
    email = Column(String(180), unique=True, nullable=False, index=True)
    senha_hash = Column(String(256), nullable=False)
    papel = Column(String(30), default="AUDITOR", nullable=False)
    ativo = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utcnow)

    lotes = relationship("LoteImportacao", back_populates="usuario", cascade="all, delete-orphan")
    documentos = relationship("DocumentoFiscal", back_populates="usuario", cascade="all, delete-orphan")
    regras = relationship("RegraTributaria", back_populates="usuario", cascade="all, delete-orphan")
    controle_creditos = relationship("ControleCreditoMensal", back_populates="usuario", cascade="all, delete-orphan")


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
    criado_em = Column(DateTime, default=_utcnow)

    usuario = relationship("Usuario", back_populates="lotes")
    documentos = relationship("DocumentoFiscal", back_populates="lote", cascade="all, delete-orphan")


class DocumentoFiscal(Base):
    __tablename__ = "documentos_fiscais"
    __table_args__ = (
        UniqueConstraint("usuario_id", "chave_acesso", name="uq_doc_usuario_chave"),
    )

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
    criado_em = Column(DateTime, default=_utcnow)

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
    crt_emitente = Column(String(10), default="")
    regime_tributario = Column(String(20), default="")
    cnpj_emitente = Column(String(20), default="")
    cst_pis = Column(String(10), default="")
    cst_cofins = Column(String(10), default="")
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
    criado_em = Column(DateTime, default=_utcnow)

    usuario = relationship("Usuario", back_populates="regras")


class ControleCreditoMensal(Base):
    __tablename__ = "controle_credito_mensal"

    id = Column(Integer, primary_key=True, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    competencia = Column(String(7), nullable=False, index=True)
    cnpj = Column(String(20), nullable=False, index=True)
    nome_empresa = Column(String(255), default="")
    saldo_anterior_manual = Column(Float, default=0.0)
    usar_saldo_anterior_manual = Column(Boolean, default=False)
    credito_pis_sped = Column(Float, default=0.0)
    credito_cofins_sped = Column(Float, default=0.0)
    credito_utilizado_compensado = Column(Float, default=0.0)
    observacao = Column(Text, default="")
    atualizado_em = Column(DateTime, default=_utcnow)

    usuario = relationship("Usuario", back_populates="controle_creditos")


class EmpresaCadastrada(Base):
    __tablename__ = "empresas_cadastradas"
    __table_args__ = (
        UniqueConstraint("usuario_id", "cnpj", name="uq_empresa_usuario_cnpj"),
    )

    id = Column(Integer, primary_key=True, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    cnpj = Column(String(20), nullable=False, index=True)
    razao_social = Column(String(255), default="")
    nome_fantasia = Column(String(255), default="")
    uf = Column(String(5), default="")
    crt = Column(String(5), default="")
    regime_tributario = Column(String(30), default="")
    observacao = Column(Text, default="")
    criado_em = Column(DateTime, default=_utcnow)
    atualizado_em = Column(DateTime, default=_utcnow)


class RegistroCreditoSped1100_1500(Base):
    __tablename__ = "registros_credito_sped_1100_1500"

    id = Column(Integer, primary_key=True, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    cnpj = Column(String(20), nullable=False, index=True)
    tributo = Column(String(10), nullable=False, index=True)
    competencia = Column(String(7), nullable=False, index=True)
    per_apu_cred = Column(String(6), nullable=False)
    orig_cred = Column(String(2), default="01")
    cod_cred = Column(String(3), default="101")
    vl_cred_apu = Column(Float, default=0.0)
    vl_cred_ant = Column(Float, default=0.0)
    vl_cred_disp = Column(Float, default=0.0)
    vl_cred_desc_pa_ant = Column(Float, default=0.0)
    vl_cred_desc_efd = Column(Float, default=0.0)
    vl_cred_per_efd = Column(Float, default=0.0)
    vl_cred_dcomp_efd = Column(Float, default=0.0)
    sld_cred_fim = Column(Float, default=0.0)
    atualizado_em = Column(DateTime, default=_utcnow)


def _garantir_colunas_schema() -> None:
    try:
        with engine.begin() as conn:
            dialect = engine.dialect.name
            if dialect == "postgresql":
                conn.execute(text("ALTER TABLE documentos_fiscais ADD COLUMN IF NOT EXISTS xml_raw TEXT"))
                conn.execute(text("ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS username VARCHAR(80)"))
                try:
                    conn.execute(text("CREATE UNIQUE INDEX IF NOT EXISTS ix_usuarios_username ON usuarios (username)"))
                except Exception:
                    pass
                conn.execute(text("ALTER TABLE lotes_importacao ADD COLUMN IF NOT EXISTS competencia_alvo VARCHAR(7)"))
                conn.execute(text("ALTER TABLE lotes_importacao ADD COLUMN IF NOT EXISTS total_arquivos_xml INTEGER DEFAULT 0"))
                for ddl in [
                    "ALTER TABLE regras_tributarias ADD COLUMN IF NOT EXISTS crt_emitente VARCHAR(10) DEFAULT ''",
                    "ALTER TABLE regras_tributarias ADD COLUMN IF NOT EXISTS regime_tributario VARCHAR(20) DEFAULT ''",
                    "ALTER TABLE regras_tributarias ADD COLUMN IF NOT EXISTS cnpj_emitente VARCHAR(20) DEFAULT ''",
                    "ALTER TABLE regras_tributarias ADD COLUMN IF NOT EXISTS cst_pis VARCHAR(10) DEFAULT ''",
                    "ALTER TABLE regras_tributarias ADD COLUMN IF NOT EXISTS cst_cofins VARCHAR(10) DEFAULT ''",
                ]:
                    try:
                        conn.execute(text(ddl))
                    except Exception:
                        pass
            elif dialect == "sqlite":
                cols_usr = [row[1] for row in conn.execute(text("PRAGMA table_info(usuarios)"))]
                if "username" not in cols_usr:
                    conn.execute(text("ALTER TABLE usuarios ADD COLUMN username VARCHAR(80)"))
                try:
                    conn.execute(text("CREATE UNIQUE INDEX IF NOT EXISTS ix_usuarios_username ON usuarios (username)"))
                except Exception:
                    pass
                cols_doc = [row[1] for row in conn.execute(text("PRAGMA table_info(documentos_fiscais)"))]
                if "xml_raw" not in cols_doc:
                    conn.execute(text("ALTER TABLE documentos_fiscais ADD COLUMN xml_raw TEXT"))
                cols_lote = [row[1] for row in conn.execute(text("PRAGMA table_info(lotes_importacao)"))]
                if "competencia_alvo" not in cols_lote:
                    conn.execute(text("ALTER TABLE lotes_importacao ADD COLUMN competencia_alvo VARCHAR(7)"))
                if "total_arquivos_xml" not in cols_lote:
                    conn.execute(text("ALTER TABLE lotes_importacao ADD COLUMN total_arquivos_xml INTEGER DEFAULT 0"))
                cols_reg = [row[1] for row in conn.execute(text("PRAGMA table_info(regras_tributarias)"))]
                for col_name, ddl in [
                    ("crt_emitente", "ALTER TABLE regras_tributarias ADD COLUMN crt_emitente VARCHAR(10) DEFAULT ''"),
                    ("regime_tributario", "ALTER TABLE regras_tributarias ADD COLUMN regime_tributario VARCHAR(20) DEFAULT ''"),
                    ("cnpj_emitente", "ALTER TABLE regras_tributarias ADD COLUMN cnpj_emitente VARCHAR(20) DEFAULT ''"),
                    ("cst_pis", "ALTER TABLE regras_tributarias ADD COLUMN cst_pis VARCHAR(10) DEFAULT ''"),
                    ("cst_cofins", "ALTER TABLE regras_tributarias ADD COLUMN cst_cofins VARCHAR(10) DEFAULT ''"),
                ]:
                    if col_name not in cols_reg:
                        try:
                            conn.execute(text(ddl))
                        except Exception:
                            pass
    except Exception:
        pass


def _hash_senha(senha: str) -> str:
    salt = os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_salt_v5_5")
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
                username="admin",
                email=admin_email,
                senha_hash=_hash_senha("admin123"),
                papel="ADMIN",
                ativo=True,
            )
            db.add(admin)
            db.commit()
            db.refresh(admin)
        elif not admin.username:
            admin.username = "admin"
            db.commit()

        sem_user = db.query(Usuario).filter((Usuario.username == None) | (Usuario.username == "")).all()
        for u_item in sem_user:
            base_u = re.sub(r"[^a-z0-9_.-]", "", (u_item.email or f"user{u_item.id}").split("@")[0].lower()) or f"user{u_item.id}"
            candidato = base_u
            suf = 1
            while db.query(Usuario).filter(Usuario.username == candidato, Usuario.id != u_item.id).first():
                candidato = f"{base_u}{suf}"
                suf += 1
            u_item.username = candidato
        if sem_user:
            db.commit()

        regras_existentes = db.query(RegraTributaria).filter(RegraTributaria.usuario_id == admin.id).count()
        if regras_existentes == 0:
            regras_padrao = [
                RegraTributaria(
                    usuario_id=admin.id,
                    nome_regra="Devoluções de Mercadoria (CFOP 5202)",
                    ativa=True,
                    prioridade=4,
                    crt_emitente="",
                    regime_tributario="",
                    cnpj_emitente="",
                    cst_pis="",
                    cst_cofins="",
                    ncm_prefixo="",
                    cfop="5202",
                    uf_origem="",
                    uf_destino="",
                    cst_ibscbs="",
                    c_class_trib="",
                    aliq_ibs_uf_esperada=0.10,
                    aliq_ibs_mun_esperada=0.00,
                    aliq_cbs_esperada=0.90,
                    aliq_pis_esperada=0.00,
                    aliq_cofins_esperada=0.00,
                    incluir_frete_bc=True,
                    incluir_seguro_bc=True,
                    incluir_outras_bc=True,
                    abater_desconto_bc=True,
                    observacao="Devolução sem incidência esperada de PIS/COFINS no item.",
                ),
                RegraTributaria(
                    usuario_id=admin.id,
                    nome_regra="Simples Nacional (CRT 1/2 - Sem Destaque IBS/CBS em 2026)",
                    ativa=True,
                    prioridade=6,
                    crt_emitente="1",
                    regime_tributario="SIMPLES",
                    cnpj_emitente="",
                    cst_pis="",
                    cst_cofins="",
                    ncm_prefixo="",
                    cfop="",
                    uf_origem="",
                    uf_destino="",
                    cst_ibscbs="",
                    c_class_trib="",
                    aliq_ibs_uf_esperada=0.00,
                    aliq_ibs_mun_esperada=0.00,
                    aliq_cbs_esperada=0.00,
                    aliq_pis_esperada=0.00,
                    aliq_cofins_esperada=0.00,
                    incluir_frete_bc=True,
                    incluir_seguro_bc=True,
                    incluir_outras_bc=True,
                    abater_desconto_bc=True,
                    observacao="Fase de teste 2026: Simples Nacional sem destaque de IBS/CBS e PIS/COFINS no item.",
                ),
                RegraTributaria(
                    usuario_id=admin.id,
                    nome_regra="Lucro Presumido (CRT 3 - PIS 0,65% / COFINS 3,00% + IBS/CBS Teste)",
                    ativa=True,
                    prioridade=15,
                    crt_emitente="3",
                    regime_tributario="PRESUMIDO",
                    cnpj_emitente="",
                    cst_pis="",
                    cst_cofins="",
                    ncm_prefixo="",
                    cfop="",
                    uf_origem="",
                    uf_destino="",
                    cst_ibscbs="",
                    c_class_trib="",
                    aliq_ibs_uf_esperada=0.10,
                    aliq_ibs_mun_esperada=0.00,
                    aliq_cbs_esperada=0.90,
                    aliq_pis_esperada=0.65,
                    aliq_cofins_esperada=3.00,
                    incluir_frete_bc=True,
                    incluir_seguro_bc=True,
                    incluir_outras_bc=True,
                    abater_desconto_bc=True,
                    observacao="Perfil Lucro Presumido (3,65% ref. PIS/COFINS) + teste IBS/CBS (0,10% / 0,90%).",
                ),
                RegraTributaria(
                    usuario_id=admin.id,
                    nome_regra="Lucro Real (CRT 3 - PIS 1,65% / COFINS 7,60% + IBS/CBS Teste)",
                    ativa=True,
                    prioridade=20,
                    crt_emitente="3",
                    regime_tributario="REAL",
                    cnpj_emitente="",
                    cst_pis="",
                    cst_cofins="",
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
                    observacao="Perfil Lucro Real (9,25% ref. PIS/COFINS) + teste IBS/CBS (0,10% / 0,90%).",
                ),
                RegraTributaria(
                    usuario_id=admin.id,
                    nome_regra="Padrão Operações Tributadas (IBS/CBS Teste 0,10% / 0,90%)",
                    ativa=True,
                    prioridade=100,
                    crt_emitente="",
                    regime_tributario="",
                    cnpj_emitente="",
                    cst_pis="",
                    cst_cofins="",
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


def q2(val: Any) -> Decimal:
    if val is None:
        return ZERO
    d = val if isinstance(val, Decimal) else to_decimal(val, ZERO)
    if not d.is_finite():
        return ZERO
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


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
            dt = dt.astimezone(timezone.utc).replace(tzinfo=None)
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


def _score_especificidade_regra(regra: RegraTributaria) -> int:
    score = 0
    if somente_digitos(getattr(regra, "cnpj_emitente", "")):
        score += 50
    if somente_digitos(getattr(regra, "cfop", "")):
        score += 30
    if somente_digitos(getattr(regra, "ncm_prefixo", "")):
        score += 20
    if (getattr(regra, "cst_ibscbs", "") or "").strip() or (getattr(regra, "c_class_trib", "") or "").strip():
        score += 15
    if (getattr(regra, "cst_pis", "") or "").strip() or (getattr(regra, "cst_cofins", "") or "").strip():
        score += 10
    if (getattr(regra, "uf_origem", "") or "").strip() or (getattr(regra, "uf_destino", "") or "").strip():
        score += 5
    return score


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
    crt_emit: str = "",
    cnpj_emit: str = "",
    cst_pis: str = "",
    cst_cofins: str = "",
) -> Optional[RegraTributaria]:
    ncm_limpo = somente_digitos(ncm)
    cfop_limpo = somente_digitos(cfop)
    cnpj_limpo = somente_digitos(cnpj_emit)
    crt_limpo = somente_digitos(crt_emit)
    uf_orig_l = (uf_orig or "").strip().upper()
    uf_dest_l = (uf_dest or "").strip().upper()
    cst_ibs_l = (cst_ibs or "").strip()
    cclass_l = (c_class_trib or "").strip()
    cst_pis_l = (cst_pis or "").strip()
    cst_cofins_l = (cst_cofins or "").strip()

    ativas = [r for r in regras if r.ativa]
    ativas.sort(key=lambda r: (-_score_especificidade_regra(r), r.prioridade or 100, r.id or 0))

    for regra in ativas:
        r_ncm = somente_digitos(getattr(regra, "ncm_prefixo", ""))
        r_cfop = somente_digitos(getattr(regra, "cfop", ""))
        r_crt = somente_digitos(getattr(regra, "crt_emitente", ""))
        r_regime = (getattr(regra, "regime_tributario", "") or "").strip().upper()
        r_cnpj = somente_digitos(getattr(regra, "cnpj_emitente", ""))
        r_uf_o = (getattr(regra, "uf_origem", "") or "").strip().upper()
        r_uf_d = (getattr(regra, "uf_destino", "") or "").strip().upper()
        r_cst_ibs = (getattr(regra, "cst_ibscbs", "") or "").strip()
        r_cclass = (getattr(regra, "c_class_trib", "") or "").strip()
        r_cst_pis = (getattr(regra, "cst_pis", "") or "").strip()
        r_cst_cof = (getattr(regra, "cst_cofins", "") or "").strip()

        if r_regime == "SIMPLES" and crt_limpo and crt_limpo not in ("1", "2"):
            continue
        if r_crt and crt_limpo != r_crt:
            continue
        if r_cnpj and cnpj_limpo != r_cnpj:
            continue
        if r_ncm and not ncm_limpo.startswith(r_ncm):
            continue
        if r_cfop and cfop_limpo != r_cfop:
            continue
        if r_uf_o and uf_orig_l != r_uf_o:
            continue
        if r_uf_d and uf_dest_l != r_uf_d:
            continue
        if r_cst_ibs and cst_ibs_l != r_cst_ibs:
            continue
        if r_cclass and cclass_l != r_cclass:
            continue
        if r_cst_pis and cst_pis_l != r_cst_pis:
            continue
        if r_cst_cof and cst_cofins_l != r_cst_cof:
            continue
        return regra

    for regra in ativas:
        if (
            not somente_digitos(getattr(regra, "ncm_prefixo", ""))
            and not somente_digitos(getattr(regra, "cfop", ""))
            and not somente_digitos(getattr(regra, "cnpj_emitente", ""))
            and (
                not somente_digitos(getattr(regra, "crt_emitente", ""))
                or somente_digitos(getattr(regra, "crt_emitente", "")) == crt_limpo
            )
        ):
            return regra

    return ativas[-1] if ativas else None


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


def _validar_cfop_uf_item(cfop: str, uf_emit: str, uf_dest: str) -> Optional[str]:
    if not cfop or len(cfop) != 4 or not cfop.isdigit():
        return None
    primeiro = cfop[0]
    uf_o = (uf_emit or "").strip().upper()
    uf_d = (uf_dest or "").strip().upper()
    if primeiro in ("1", "5") and uf_o and uf_d and uf_o != uf_d:
        return f"CFOP {cfop} de operação interna com UFs distintas ({uf_o} → {uf_d})."
    if primeiro in ("2", "6") and uf_o and uf_d and uf_o == uf_d:
        return f"CFOP {cfop} de operação interestadual com mesma UF ({uf_o} → {uf_d})."
    if primeiro in ("3", "7") and uf_d and uf_d != "EX":
        return f"CFOP {cfop} de exterior com UF destino '{uf_d}' (esperado 'EX')."
    return None


# ==============================================================================
# PARSER XML DE NF-e / NFC-e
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
    doc_ibs_cbs_esperado_total = ZERO
    soma_itens_prod = ZERO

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

        soma_itens_prod = q2(soma_itens_prod + v_prod)

        pis_elem = _find_child(imposto, "PIS")
        pis_sub = None
        if pis_elem is not None:
            for ch in pis_elem:
                if isinstance(ch.tag, str) and ch.tag:
                    pis_sub = ch
                    break
        cst_pis = _text_of(pis_sub, "CST")
        aliq_pis_xml = _decimal_of(pis_sub, "pPIS") or ZERO
        v_pis_xml = _decimal_of(pis_sub, "vPIS")

        cofins_elem = _find_child(imposto, "COFINS")
        cofins_sub = None
        if cofins_elem is not None:
            for ch in cofins_elem:
                if isinstance(ch.tag, str) and ch.tag:
                    cofins_sub = ch
                    break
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
            crt_emit=crt_emit,
            cnpj_emit=cnpj_emit,
            cst_pis=cst_pis,
            cst_cofins=cst_cofins,
        )

        bc_esperada = calcular_base_esperada_item(
            v_prod=v_prod,
            v_frete=v_frete,
            v_seg=v_seg,
            v_outro=v_outro,
            v_desc=v_desc,
            regra=regra,
        )

        csts_sem_tributo_pis_cofins = {"04", "05", "06", "07", "08", "09", "49"}
        aliq_ibs_uf_esp = to_decimal(regra.aliq_ibs_uf_esperada if regra else 0, ZERO)
        aliq_ibs_mun_esp = to_decimal(regra.aliq_ibs_mun_esperada if regra else 0, ZERO)
        aliq_cbs_esp = to_decimal(regra.aliq_cbs_esperada if regra else 0, ZERO)
        aliq_pis_esp = (
            ZERO
            if (cst_pis or "").strip() in csts_sem_tributo_pis_cofins
            else to_decimal(regra.aliq_pis_esperada if regra else 0, ZERO)
        )
        aliq_cofins_esp = (
            ZERO
            if (cst_cofins or "").strip() in csts_sem_tributo_pis_cofins
            else to_decimal(regra.aliq_cofins_esperada if regra else 0, ZERO)
        )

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

        alerta_cfop_uf = _validar_cfop_uf_item(cfop, uf_emit, uf_dest)
        if alerta_cfop_uf:
            motivos_item.append(alerta_cfop_uf)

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

        if (
            any(c.status_comparacao == StatusComparacao.DIVERGENTE for c in (comp_ibs_uf, comp_ibs_mun, comp_cbs))
            or pis_divergente
            or cofins_divergente
            or alerta_cfop_uf is not None
        ):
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
        doc_ibs_cbs_esperado_total = q2(doc_ibs_cbs_esperado_total + item_ibs_cbs_esp)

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

    if dets and abs(q2(soma_itens_prod - v_prod_tot)) > TOLERANCIA_DECIMAL:
        doc_divergencias.append(
            f"Soma vProd itens ({fmt_brl(soma_itens_prod)}) difere do total ICMSTot ({fmt_brl(v_prod_tot)})."
        )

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
# PARSER E PERSISTÊNCIA DE SPED CONTRIBUIÇÕES (REGISTROS 1100 / 1500 / M100 / M500)
# ==============================================================================
def _parsear_sped_contribuicoes_bytes(sped_bytes: bytes) -> Dict[str, Any]:
    try:
        texto = sped_bytes.decode("utf-8-sig", errors="replace")
    except Exception:
        texto = sped_bytes.decode("latin-1", errors="replace")

    cnpj_empresa = ""
    nome_empresa = ""
    competencia = ""
    registros_1100_1500: List[Dict[str, Any]] = []
    credito_pis_m100 = ZERO
    credito_cofins_m500 = ZERO

    for linha in texto.splitlines():
        linha = linha.strip()
        if not linha.startswith("|") or not linha.endswith("|"):
            continue
        campos = linha.split("|")[1:-1]
        if not campos:
            continue
        reg = campos[0].strip().upper()

        if reg == "0000" and len(campos) >= 10:
            dt_ini = somente_digitos(campos[5] if len(campos) > 5 else "")
            if len(dt_ini) == 8:
                competencia = f"{dt_ini[4:8]}-{dt_ini[2:4]}"
            nome_empresa = (campos[7] if len(campos) > 7 else "").strip()
            cnpj_empresa = somente_digitos(campos[8] if len(campos) > 8 else "")
        elif reg == "0140" and len(campos) >= 4 and not cnpj_empresa:
            nome_empresa = campos[2].strip()
            cnpj_empresa = somente_digitos(campos[3])
        elif reg == "M100" and len(campos) >= 13:
            credito_pis_m100 = q2(credito_pis_m100 + to_decimal(campos[11], ZERO))
        elif reg == "M500" and len(campos) >= 13:
            credito_cofins_m500 = q2(credito_cofins_m500 + to_decimal(campos[11], ZERO))
        elif reg in ("1100", "1500") and len(campos) >= 12:
            tributo = "PIS" if reg == "1100" else "COFINS"
            per_apu = somente_digitos(campos[1])
            comp_reg = f"{per_apu[2:6]}-{per_apu[0:2]}" if len(per_apu) == 6 else competencia
            registros_1100_1500.append(
                {
                    "tributo": tributo,
                    "competencia": comp_reg,
                    "per_apu_cred": per_apu,
                    "orig_cred": (campos[2] if len(campos) > 2 else "01").strip(),
                    "cod_cred": (campos[3] if len(campos) > 3 else "101").strip(),
                    "vl_cred_apu": float(q2(to_decimal(campos[4] if len(campos) > 4 else 0, ZERO))),
                    "vl_cred_ant": float(q2(to_decimal(campos[5] if len(campos) > 5 else 0, ZERO))),
                    "vl_cred_disp": float(q2(to_decimal(campos[6] if len(campos) > 6 else 0, ZERO))),
                    "vl_cred_desc_pa_ant": float(q2(to_decimal(campos[7] if len(campos) > 7 else 0, ZERO))),
                    "vl_cred_desc_efd": float(q2(to_decimal(campos[8] if len(campos) > 8 else 0, ZERO))),
                    "vl_cred_per_efd": float(q2(to_decimal(campos[9] if len(campos) > 9 else 0, ZERO))),
                    "vl_cred_dcomp_efd": float(q2(to_decimal(campos[10] if len(campos) > 10 else 0, ZERO))),
                    "sld_cred_fim": float(q2(to_decimal(campos[11] if len(campos) > 11 else 0, ZERO))),
                }
            )

    return {
        "cnpj": cnpj_empresa,
        "nome_empresa": nome_empresa,
        "competencia": competencia,
        "credito_pis_m100": float(credito_pis_m100),
        "credito_cofins_m500": float(credito_cofins_m500),
        "registros_1100_1500": registros_1100_1500,
    }


def salvar_sped_contribuicoes_usuario(usuario_id: int, dados_sped: Dict[str, Any]) -> Tuple[int, str]:
    db = SessionLocal()
    try:
        cnpj = somente_digitos(dados_sped.get("cnpj", "")) or "00000000000000"
        nome_emp = (dados_sped.get("nome_empresa") or "").strip()
        comp = (dados_sped.get("competencia") or "").strip() or datetime.now().strftime("%Y-%m")
        regs = dados_sped.get("registros_1100_1500") or []

        for r in regs:
            comp_r = r.get("competencia") or comp
            existente = (
                db.query(RegistroCreditoSped1100_1500)
                .filter(
                    RegistroCreditoSped1100_1500.usuario_id == usuario_id,
                    RegistroCreditoSped1100_1500.cnpj == cnpj,
                    RegistroCreditoSped1100_1500.tributo == r["tributo"],
                    RegistroCreditoSped1100_1500.competencia == comp_r,
                    RegistroCreditoSped1100_1500.per_apu_cred == r["per_apu_cred"],
                    RegistroCreditoSped1100_1500.cod_cred == r["cod_cred"],
                )
                .first()
            )
            if existente:
                for k, v in r.items():
                    if k not in ("tributo", "competencia"):
                        setattr(existente, k, v)
                existente.atualizado_em = _utcnow()
            else:
                db.add(
                    RegistroCreditoSped1100_1500(
                        usuario_id=usuario_id,
                        cnpj=cnpj,
                        tributo=r["tributo"],
                        competencia=comp_r,
                        per_apu_cred=r["per_apu_cred"],
                        orig_cred=r["orig_cred"],
                        cod_cred=r["cod_cred"],
                        vl_cred_apu=r["vl_cred_apu"],
                        vl_cred_ant=r["vl_cred_ant"],
                        vl_cred_disp=r["vl_cred_disp"],
                        vl_cred_desc_pa_ant=r["vl_cred_desc_pa_ant"],
                        vl_cred_desc_efd=r["vl_cred_desc_efd"],
                        vl_cred_per_efd=r["vl_cred_per_efd"],
                        vl_cred_dcomp_efd=r["vl_cred_dcomp_efd"],
                        sld_cred_fim=r["sld_cred_fim"],
                    )
                )

        ctrl = (
            db.query(ControleCreditoMensal)
            .filter(
                ControleCreditoMensal.usuario_id == usuario_id,
                ControleCreditoMensal.cnpj == cnpj,
                ControleCreditoMensal.competencia == comp,
            )
            .first()
        )
        pis_sped = dados_sped.get("credito_pis_m100", 0.0) or sum(
            r["vl_cred_apu"] for r in regs if r["tributo"] == "PIS" and r.get("competencia") == comp
        )
        cof_sped = dados_sped.get("credito_cofins_m500", 0.0) or sum(
            r["vl_cred_apu"] for r in regs if r["tributo"] == "COFINS" and r.get("competencia") == comp
        )

        if ctrl:
            if nome_emp:
                ctrl.nome_empresa = nome_emp
            ctrl.credito_pis_sped = float(pis_sped)
            ctrl.credito_cofins_sped = float(cof_sped)
            ctrl.atualizado_em = _utcnow()
        else:
            db.add(
                ControleCreditoMensal(
                    usuario_id=usuario_id,
                    competencia=comp,
                    cnpj=cnpj,
                    nome_empresa=nome_emp,
                    credito_pis_sped=float(pis_sped),
                    credito_cofins_sped=float(cof_sped),
                )
            )

        db.commit()
    finally:
        db.close()

    _sincronizar_empresa_no_banco(
        usuario_id=usuario_id,
        cnpj=cnpj,
        razao_social=nome_emp,
    )
    return len(regs), f"CNPJ {formatar_cnpj_cpf(cnpj)} | Competência {comp}"


def _sincronizar_empresa_no_banco(
    usuario_id: int,
    cnpj: Any,
    razao_social: str = "",
    nome_fantasia: str = "",
    uf: str = "",
    crt: str = "",
    regime_tributario: str = "",
    observacao: str = "",
) -> Optional[EmpresaCadastrada]:
    cnpj_limpo = somente_digitos(cnpj)
    if len(cnpj_limpo) not in (11, 14):
        return None
    db = SessionLocal()
    try:
        emp = (
            db.query(EmpresaCadastrada)
            .filter(
                EmpresaCadastrada.usuario_id == usuario_id,
                EmpresaCadastrada.cnpj == cnpj_limpo,
            )
            .first()
        )
        if emp:
            if (razao_social or "").strip():
                emp.razao_social = razao_social.strip()
            if (nome_fantasia or "").strip():
                emp.nome_fantasia = nome_fantasia.strip()
            if (uf or "").strip():
                emp.uf = uf.strip().upper()
            if (crt or "").strip():
                emp.crt = crt.strip()
            if (regime_tributario or "").strip():
                emp.regime_tributario = regime_tributario.strip().upper()
            if (observacao or "").strip():
                emp.observacao = observacao.strip()
            emp.atualizado_em = _utcnow()
        else:
            emp = EmpresaCadastrada(
                usuario_id=usuario_id,
                cnpj=cnpj_limpo,
                razao_social=(razao_social or "").strip(),
                nome_fantasia=(nome_fantasia or "").strip(),
                uf=(uf or "").strip().upper(),
                crt=(crt or "").strip(),
                regime_tributario=(regime_tributario or "").strip().upper(),
                observacao=(observacao or "").strip(),
            )
            db.add(emp)
        db.commit()
        db.refresh(emp)
        return emp
    finally:
        db.close()


def _obter_empresas_cadastradas_e_historicos(
    usuario_id: int,
) -> Tuple[List[EmpresaCadastrada], Dict[str, Dict[str, Any]]]:
    db = SessionLocal()
    try:
        empresas = (
            db.query(EmpresaCadastrada)
            .filter(EmpresaCadastrada.usuario_id == usuario_id)
            .order_by(EmpresaCadastrada.razao_social.asc(), EmpresaCadastrada.cnpj.asc())
            .all()
        )
        controles = (
            db.query(ControleCreditoMensal)
            .filter(ControleCreditoMensal.usuario_id == usuario_id)
            .order_by(ControleCreditoMensal.competencia.desc(), ControleCreditoMensal.id.desc())
            .all()
        )
        registros_1100 = (
            db.query(RegistroCreditoSped1100_1500)
            .filter(RegistroCreditoSped1100_1500.usuario_id == usuario_id)
            .order_by(RegistroCreditoSped1100_1500.competencia.desc(), RegistroCreditoSped1100_1500.id.desc())
            .all()
        )
        docs = (
            db.query(DocumentoFiscal)
            .filter(DocumentoFiscal.usuario_id == usuario_id)
            .order_by(DocumentoFiscal.competencia.desc(), DocumentoFiscal.id.desc())
            .all()
        )
    finally:
        db.close()

    cnpjs_vistos: Set[str] = set()
    for e in empresas:
        cnpjs_vistos.add(somente_digitos(e.cnpj))
    for c in controles:
        cl = somente_digitos(c.cnpj)
        if len(cl) in (11, 14):
            cnpjs_vistos.add(cl)
    for r in registros_1100:
        cl = somente_digitos(r.cnpj)
        if len(cl) in (11, 14):
            cnpjs_vistos.add(cl)
    for d in docs:
        cl = somente_digitos(d.cnpj_emitente)
        if len(cl) in (11, 14):
            cnpjs_vistos.add(cl)

    mapa_emp: Dict[str, EmpresaCadastrada] = {somente_digitos(e.cnpj): e for e in empresas}
    historicos: Dict[str, Dict[str, Any]] = {}

    for cnpj_l in sorted(cnpjs_vistos):
        emp_obj = mapa_emp.get(cnpj_l)
        ctrls_emp = [c for c in controles if somente_digitos(c.cnpj) == cnpj_l]
        regs_emp = [r for r in registros_1100 if somente_digitos(r.cnpj) == cnpj_l]
        docs_emp = [d for d in docs if somente_digitos(d.cnpj_emitente) == cnpj_l]

        ultimo_ctrl = ctrls_emp[0] if ctrls_emp else None
        ultimo_reg = regs_emp[0] if regs_emp else None
        ultimo_doc = docs_emp[0] if docs_emp else None

        nome_sugerido = (
            (emp_obj.razao_social if emp_obj else "")
            or (ultimo_ctrl.nome_empresa if ultimo_ctrl else "")
            or (ultimo_doc.nome_emitente if ultimo_doc else "")
        )
        ultima_comp = (
            (ultimo_ctrl.competencia if ultimo_ctrl else "")
            or (ultimo_reg.competencia if ultimo_reg else "")
            or (ultimo_doc.competencia if ultimo_doc else "")
        )

        pis_sped_ant = float(q2(to_decimal(ultimo_ctrl.credito_pis_sped if ultimo_ctrl else 0, ZERO)))
        cofins_sped_ant = float(q2(to_decimal(ultimo_ctrl.credito_cofins_sped if ultimo_ctrl else 0, ZERO)))
        utilizado_ant = float(q2(to_decimal(ultimo_ctrl.credito_utilizado_compensado if ultimo_ctrl else 0, ZERO)))
        usar_sld_ant = bool(ultimo_ctrl.usar_saldo_anterior_manual) if ultimo_ctrl else False
        sld_ant_manual = float(q2(to_decimal(ultimo_ctrl.saldo_anterior_manual if ultimo_ctrl else 0, ZERO)))
        obs_ant = (ultimo_ctrl.observacao if ultimo_ctrl else "") or (emp_obj.observacao if emp_obj else "")

        sld_fim_1100_1500 = (
            float(q2(sum(to_decimal(r.sld_cred_fim, ZERO) for r in regs_emp if r.competencia == ultima_comp)))
            if ultima_comp
            else float(q2(sum(to_decimal(r.sld_cred_fim, ZERO) for r in regs_emp)))
        )

        pis_xml_hist = float(q2(sum(to_decimal(d.valor_pis, ZERO) for d in docs_emp)))
        cofins_xml_hist = float(q2(sum(to_decimal(d.valor_cofins, ZERO) for d in docs_emp)))
        ibs_cbs_xml_hist = float(
            q2(
                sum(
                    to_decimal(d.valor_ibs_uf, ZERO)
                    + to_decimal(d.valor_ibs_mun, ZERO)
                    + to_decimal(d.valor_cbs, ZERO)
                    for d in docs_emp
                )
            )
        )
        v_nf_hist = float(q2(sum(to_decimal(d.valor_total_nf, ZERO) for d in docs_emp)))

        historicos[cnpj_l] = {
            "cnpj": cnpj_l,
            "nome_empresa": nome_sugerido,
            "ultima_competencia": ultima_comp,
            "credito_pis_sped": pis_sped_ant,
            "credito_cofins_sped": cofins_sped_ant,
            "credito_utilizado_compensado": utilizado_ant,
            "usar_saldo_anterior_manual": usar_sld_ant,
            "saldo_anterior_manual": sld_ant_manual,
            "observacao": obs_ant,
            "saldo_final_1100_1500": sld_fim_1100_1500,
            "qtd_controles": len(ctrls_emp),
            "qtd_registros_1100_1500": len(regs_emp),
            "qtd_docs": len(docs_emp),
            "valor_nf_historico": v_nf_hist,
            "pis_xml_historico": pis_xml_hist,
            "cofins_xml_historico": cofins_xml_hist,
            "ibs_cbs_xml_historico": ibs_cbs_xml_hist,
            "ultimo_reg": {
                "tributo": ultimo_reg.tributo,
                "competencia": ultimo_reg.competencia,
                "per_apu_cred": ultimo_reg.per_apu_cred,
                "orig_cred": ultimo_reg.orig_cred,
                "cod_cred": ultimo_reg.cod_cred,
                "vl_cred_apu": ultimo_reg.vl_cred_apu,
                "vl_cred_ant": ultimo_reg.vl_cred_ant,
                "vl_cred_desc_efd": ultimo_reg.vl_cred_desc_efd,
                "vl_cred_dcomp_efd": ultimo_reg.vl_cred_dcomp_efd,
                "sld_cred_fim": ultimo_reg.sld_cred_fim,
            }
            if ultimo_reg
            else None,
        }

    return empresas, historicos

# ==============================================================================
# PERSISTÊNCIA DE LOTE XML, REGRAS E EXPORTAÇÃO EXCEL NO APP.PY
# ==============================================================================
def _obter_regras_usuario(usuario_id: int) -> List[RegraTributaria]:
    db = SessionLocal()
    try:
        regras = (
            db.query(RegraTributaria)
            .filter(RegraTributaria.usuario_id == usuario_id)
            .order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc())
            .all()
        )
        if not regras:
            admin = db.query(Usuario).filter(Usuario.email == "admin@gadfiscal.local").first()
            if admin and admin.id != usuario_id:
                regras_admin = (
                    db.query(RegraTributaria)
                    .filter(RegraTributaria.usuario_id == admin.id)
                    .all()
                )
                for ra in regras_admin:
                    db.add(
                        RegraTributaria(
                            usuario_id=usuario_id,
                            nome_regra=ra.nome_regra,
                            ativa=ra.ativa,
                            prioridade=ra.prioridade,
                            crt_emitente=ra.crt_emitente,
                            regime_tributario=ra.regime_tributario,
                            cnpj_emitente=ra.cnpj_emitente,
                            cst_pis=ra.cst_pis,
                            cst_cofins=ra.cst_cofins,
                            ncm_prefixo=ra.ncm_prefixo,
                            cfop=ra.cfop,
                            uf_origem=ra.uf_origem,
                            uf_destino=ra.uf_destino,
                            cst_ibscbs=ra.cst_ibscbs,
                            c_class_trib=ra.c_class_trib,
                            aliq_ibs_uf_esperada=ra.aliq_ibs_uf_esperada,
                            aliq_ibs_mun_esperada=ra.aliq_ibs_mun_esperada,
                            aliq_cbs_esperada=ra.aliq_cbs_esperada,
                            aliq_pis_esperada=ra.aliq_pis_esperada,
                            aliq_cofins_esperada=ra.aliq_cofins_esperada,
                            incluir_frete_bc=ra.incluir_frete_bc,
                            incluir_seguro_bc=ra.incluir_seguro_bc,
                            incluir_outras_bc=ra.incluir_outras_bc,
                            abater_desconto_bc=ra.abater_desconto_bc,
                            observacao=ra.observacao,
                        )
                    )
                db.commit()
                regras = (
                    db.query(RegraTributaria)
                    .filter(RegraTributaria.usuario_id == usuario_id)
                    .order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc())
                    .all()
                )
        return regras
    finally:
        db.close()


def persistir_lote_xmls(
    usuario_id: int,
    nome_lote: str,
    competencia_alvo: str,
    docs_parseados: List[Dict[str, Any]],
    total_arquivos_xml: int,
    sobrescrever_chaves: bool = True,
) -> Dict[str, Any]:
    db = SessionLocal()
    try:
        hasher = hashlib.sha256()
        for d in docs_parseados:
            hasher.update(d["chave_acesso"].encode("utf-8"))

        lote = LoteImportacao(
            usuario_id=usuario_id,
            nome_arquivo=nome_lote[:255],
            hash_lote=hasher.hexdigest(),
            competencia_alvo=None if competencia_alvo == "TODAS" else competencia_alvo,
            total_arquivos_xml=total_arquivos_xml,
            total_documentos=len(docs_parseados),
            total_itens=sum(len(d.get("itens", [])) for d in docs_parseados),
            total_divergencias=sum(int(d.get("qtd_divergencias", 0)) for d in docs_parseados),
            valor_total_nf=float(sum(to_decimal(d.get("valor_total_nf", 0), ZERO) for d in docs_parseados)),
            status="CONCLUIDO",
        )
        db.add(lote)
        db.flush()

        inseridos = 0
        atualizados = 0
        ignorados = 0

        chaves_lote = [d["chave_acesso"] for d in docs_parseados if d.get("chave_acesso")]
        existentes_map: Dict[str, DocumentoFiscal] = {}
        if chaves_lote:
            for idx_c in range(0, len(chaves_lote), 500):
                bloco_chaves = chaves_lote[idx_c : idx_c + 500]
                encontrados = (
                    db.query(DocumentoFiscal)
                    .filter(
                        DocumentoFiscal.usuario_id == usuario_id,
                        DocumentoFiscal.chave_acesso.in_(bloco_chaves),
                    )
                    .all()
                )
                for enc in encontrados:
                    existentes_map[enc.chave_acesso] = enc

        novos_docs_orm: List[DocumentoFiscal] = []
        pendentes_itens: List[Tuple[bool, DocumentoFiscal, List[Dict[str, Any]]]] = []
        ids_itens_apagar: List[int] = []

        for d in docs_parseados:
            chave_d = d["chave_acesso"]
            existente = existentes_map.get(chave_d)
            if existente and not sobrescrever_chaves:
                ignorados += 1
                continue

            if existente:
                ids_itens_apagar.append(existente.id)
                doc_orm = existente
                atualizados += 1
            else:
                doc_orm = DocumentoFiscal(usuario_id=usuario_id, chave_acesso=chave_d)
                novos_docs_orm.append(doc_orm)
                inseridos += 1

            doc_orm.lote_id = lote.id
            doc_orm.numero_nf = d["numero_nf"]
            doc_orm.serie_nf = d["serie_nf"]
            doc_orm.tipo_documento = d["tipo_documento"]
            doc_orm.modelo_nf = d["modelo_nf"]
            doc_orm.natureza_operacao = d["natureza_operacao"]
            doc_orm.finalidade_emissao = d["finalidade_emissao"]
            doc_orm.tipo_operacao = d["tipo_operacao"]
            doc_orm.data_emissao = d["data_emissao"]
            doc_orm.competencia = d["competencia"]
            doc_orm.cnpj_emitente = d["cnpj_emitente"]
            doc_orm.nome_emitente = d["nome_emitente"]
            doc_orm.uf_emitente = d["uf_emitente"]
            doc_orm.crt_emitente = d["crt_emitente"]
            doc_orm.cnpj_destinatario = d["cnpj_destinatario"]
            doc_orm.nome_destinatario = d["nome_destinatario"]
            doc_orm.uf_destinatario = d["uf_destinatario"]
            doc_orm.valor_produtos = d["valor_produtos"]
            doc_orm.valor_frete = d["valor_frete"]
            doc_orm.valor_seguro = d["valor_seguro"]
            doc_orm.valor_desconto = d["valor_desconto"]
            doc_orm.valor_outras_despesas = d["valor_outras_despesas"]
            doc_orm.valor_ipi = d["valor_ipi"]
            doc_orm.valor_icms = d["valor_icms"]
            doc_orm.valor_icms_st = d["valor_icms_st"]
            doc_orm.valor_pis = d["valor_pis"]
            doc_orm.valor_cofins = d["valor_cofins"]
            doc_orm.valor_bc_ibscbs = d["valor_bc_ibscbs"]
            doc_orm.valor_ibs_uf = d["valor_ibs_uf"]
            doc_orm.valor_ibs_mun = d["valor_ibs_mun"]
            doc_orm.valor_cbs = d["valor_cbs"]
            doc_orm.valor_total_nf = d["valor_total_nf"]
            doc_orm.valor_ibs_cbs_esperado = d["valor_ibs_cbs_esperado"]
            doc_orm.diferenca_ibs_cbs = d["diferenca_ibs_cbs"]
            doc_orm.status_auditoria = d["status_auditoria"]
            doc_orm.qtd_divergencias = d["qtd_divergencias"]
            doc_orm.resumo_auditoria = d["resumo_auditoria"]
            doc_orm.xml_raw = d["xml_raw"]
            pendentes_itens.append((existente is None, doc_orm, d.get("itens", [])))

        if ids_itens_apagar:
            for idx_d in range(0, len(ids_itens_apagar), 500):
                db.query(ItemFiscal).filter(
                    ItemFiscal.documento_id.in_(ids_itens_apagar[idx_d : idx_d + 500])
                ).delete(synchronize_session=False)

        if novos_docs_orm:
            db.add_all(novos_docs_orm)
            db.flush()

        itens_para_inserir: List[ItemFiscal] = []
        for _, doc_ref, lista_its in pendentes_itens:
            for it in lista_its:
                itens_para_inserir.append(
                    ItemFiscal(
                        documento_id=doc_ref.id,
                        usuario_id=usuario_id,
                        **it,
                    )
                )

        if itens_para_inserir:
            db.bulk_save_objects(itens_para_inserir)

        emitentes_lote: Dict[str, Tuple[str, str, str]] = {}
        for d in docs_parseados:
            ce = somente_digitos(d.get("cnpj_emitente", ""))
            if len(ce) in (11, 14) and ce not in emitentes_lote:
                emitentes_lote[ce] = (
                    (d.get("nome_emitente") or "").strip(),
                    (d.get("uf_emitente") or "").strip(),
                    (d.get("crt_emitente") or "").strip(),
                )

        db.commit()
    finally:
        db.close()

    for ce, (r_soc, uf_e, crt_e) in emitentes_lote.items():
        _sincronizar_empresa_no_banco(
            usuario_id=usuario_id,
            cnpj=ce,
            razao_social=r_soc,
            uf=uf_e,
            crt=crt_e,
        )

    return {
        "lote_id": lote.id,
        "inseridos": inseridos,
        "atualizados": atualizados,
        "ignorados": ignorados,
    }


def reauditar_documentos_usuario(
    usuario_id: int,
    competencia_filtro: str = "TODAS",
    chunk_size: int = 250,
) -> int:
    regras = _obter_regras_usuario(usuario_id)
    db = SessionLocal()
    try:
        q_ids = db.query(DocumentoFiscal.id).filter(
            DocumentoFiscal.usuario_id == usuario_id,
            DocumentoFiscal.xml_raw != None,
            DocumentoFiscal.xml_raw != "",
        )
        if competencia_filtro and competencia_filtro != "TODAS":
            q_ids = q_ids.filter(DocumentoFiscal.competencia == competencia_filtro)
        doc_ids_all = [row[0] for row in q_ids.order_by(DocumentoFiscal.id.asc()).all()]
        if not doc_ids_all:
            return 0

        reauditados = 0
        step = max(50, int(chunk_size or 250))

        for start in range(0, len(doc_ids_all), step):
            lote_ids = doc_ids_all[start : start + step]
            docs_lote = (
                db.query(DocumentoFiscal)
                .filter(
                    DocumentoFiscal.usuario_id == usuario_id,
                    DocumentoFiscal.id.in_(lote_ids),
                )
                .all()
            )
            if not docs_lote:
                continue

            novos_itens_lote: List[ItemFiscal] = []
            ids_para_limpar: List[int] = []

            for doc in docs_lote:
                if not doc.xml_raw:
                    continue
                parsed = _parsear_xml_nfe_bytes(doc.xml_raw.encode("utf-8"), regras)
                if not parsed:
                    continue

                ids_para_limpar.append(doc.id)
                doc.valor_bc_ibscbs = parsed["valor_bc_ibscbs"]
                doc.valor_ibs_uf = parsed["valor_ibs_uf"]
                doc.valor_ibs_mun = parsed["valor_ibs_mun"]
                doc.valor_cbs = parsed["valor_cbs"]
                doc.valor_ibs_cbs_esperado = parsed["valor_ibs_cbs_esperado"]
                doc.diferenca_ibs_cbs = parsed["diferenca_ibs_cbs"]
                doc.status_auditoria = parsed["status_auditoria"]
                doc.qtd_divergencias = parsed["qtd_divergencias"]
                doc.resumo_auditoria = parsed["resumo_auditoria"]

                for it in parsed.get("itens", []):
                    novos_itens_lote.append(ItemFiscal(documento_id=doc.id, usuario_id=usuario_id, **it))

                reauditados += 1

            if ids_para_limpar:
                db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(ids_para_limpar)).delete(
                    synchronize_session=False
                )
            if novos_itens_lote:
                db.bulk_save_objects(novos_itens_lote)

            db.commit()

        return reauditados
    except Exception:
        db.rollback()
        raise
    finally:
        db.close()


def gerar_excel_auditoria_bytes(df_docs: pd.DataFrame, df_itens: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    if OPENPYXL_AVAILABLE:
        wb = Workbook()
        ws_docs = wb.active
        ws_docs.title = "Documentos_Auditados"
        header_fill = PatternFill(start_color="0B2545", end_color="0B2545", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        if not df_docs.empty:
            ws_docs.append(list(df_docs.columns))
            for cell in ws_docs[1]:
                cell.fill = header_fill
                cell.font = header_font
            for row in df_docs.itertuples(index=False):
                ws_docs.append(list(row))

        ws_itens = wb.create_sheet(title="Itens_Auditados")
        if not df_itens.empty:
            ws_itens.append(list(df_itens.columns))
            for cell in ws_itens[1]:
                cell.fill = header_fill
                cell.font = header_font
            for row in df_itens.itertuples(index=False):
                ws_itens.append(list(row))

        wb.save(output)
    else:
        with pd.ExcelWriter(output) as writer:
            df_docs.to_excel(writer, sheet_name="Documentos_Auditados", index=False)
            df_itens.to_excel(writer, sheet_name="Itens_Auditados", index=False)
    return output.getvalue()


# ==============================================================================
# AUTENTICAÇÃO E SESSÃO DO USUÁRIO
# ==============================================================================
def _autenticar_usuario(login_input: str, senha: str) -> Optional[Usuario]:
    login_limpo = (login_input or "").strip().lower()
    if not login_limpo or not senha:
        return None
    db = SessionLocal()
    try:
        user = (
            db.query(Usuario)
            .filter(
                (Usuario.username == login_limpo) | (Usuario.email == login_limpo),
                Usuario.ativo == True,
            )
            .first()
        )
        if user and user.senha_hash == _hash_senha(senha):
            return user
        return None
    finally:
        db.close()


def _render_login_view() -> None:
    st.markdown(
        """
        <div class="gadfiscal-banner" style="margin-bottom: 1.2rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">GADFISCAL v6.2</span>
                <span class="gadfiscal-pill-amber">REFORMA TRIBUTÁRIA 2026 • IBS / CBS</span>
                <span class="gadfiscal-pill-dark">PIS / COFINS & SPED</span>
            </div>
            <h1 class="gadfiscal-title">Auditoria Fiscal Automatizada</h1>
            <p class="gadfiscal-meta">Acesso restrito por usuário • Validação de XML NF-e/NFC-e, Regras Tributárias e Créditos SPED.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    col_l, col_c, col_r = st.columns([1, 1.35, 1])
    with col_c:
        with st.container(border=True):
            st.subheader("Acesso ao Sistema")
            with st.form("form_login_gadfiscal"):
                login_txt = st.text_input("Usuário ou E-mail", value="admin")
                senha_txt = st.text_input("Senha", type="password", value="admin123")
                entrar = st.form_submit_button("Entrar no GADFISCAL", type="primary", use_container_width=True)
                if entrar:
                    u = _autenticar_usuario(login_txt, senha_txt)
                    if u:
                        st.session_state["usuario_id"] = u.id
                        st.session_state["usuario_nome"] = u.nome
                        st.session_state["usuario_papel"] = u.papel
                        st.rerun()
                    else:
                        st.error("Credenciais inválidas ou usuário inativo.")


# ==============================================================================
# CONSULTA DE DADOS FILTRADOS DO USUÁRIO
# ==============================================================================
def _carregar_docs_e_itens_filtrados(
    usuario_id: int,
    filtros: Dict[str, Any],
    apenas_divergentes: bool = False,
) -> Tuple[List[DocumentoFiscal], List[ItemFiscal], Dict[int, DocumentoFiscal]]:
    db = SessionLocal()
    try:
        q_docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id)
        if filtros.get("competencia") and filtros["competencia"] != "TODAS":
            q_docs = q_docs.filter(DocumentoFiscal.competencia == filtros["competencia"])
        if filtros.get("cnpj") and filtros["cnpj"] != "TODOS":
            q_docs = q_docs.filter(DocumentoFiscal.cnpj_emitente == filtros["cnpj"])
        if apenas_divergentes:
            q_docs = q_docs.filter(DocumentoFiscal.status_auditoria == StatusComparacao.DIVERGENTE)
        elif filtros.get("status") and filtros["status"] != "TODOS":
            q_docs = q_docs.filter(DocumentoFiscal.status_auditoria == filtros["status"])

        docs = q_docs.order_by(DocumentoFiscal.data_emissao.desc(), DocumentoFiscal.id.desc()).all()
        mapa_docs = {d.id: d for d in docs}
        doc_ids = list(mapa_docs.keys())
        itens = (
            db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(doc_ids)).all()
            if doc_ids
            else []
        )
        return docs, itens, mapa_docs
    finally:
        db.close()


# ==============================================================================
# SIDEBAR DE CONFIGURAÇÃO
# ==============================================================================
def _render_sidebar_configuracao(usuario_id: int) -> Dict[str, Any]:
    with st.sidebar:
        st.markdown("### ⚙️ Configuração do Sistema")
        db = SessionLocal()
        try:
            comps_db = [
                r[0]
                for r in db.query(DocumentoFiscal.competencia)
                .filter(DocumentoFiscal.usuario_id == usuario_id, DocumentoFiscal.competencia != "")
                .distinct()
                .order_by(DocumentoFiscal.competencia.desc())
                .all()
            ]
            cnpjs_db = [
                r[0]
                for r in db.query(DocumentoFiscal.cnpj_emitente)
                .filter(DocumentoFiscal.usuario_id == usuario_id, DocumentoFiscal.cnpj_emitente != "")
                .distinct()
                .all()
            ]
            cnpjs_cad = [
                r[0]
                for r in db.query(EmpresaCadastrada.cnpj)
                .filter(EmpresaCadastrada.usuario_id == usuario_id, EmpresaCadastrada.cnpj != "")
                .distinct()
                .all()
            ]
            cnpjs_db = sorted(list(set(cnpjs_db + cnpjs_cad)))
        finally:
            db.close()

        comp_atual = datetime.now().strftime("%Y-%m")
        opcoes_comp = ["TODAS"] + sorted(list(set(comps_db + [comp_atual])), reverse=True)
        competencia_sel = st.selectbox(
            "Competência Alvo (AAAA-MM)",
            options=opcoes_comp,
            index=0,
            help="Filtra a auditoria e valida a competência dos XMLs na importação.",
        )

        opcoes_cnpj = ["TODOS"] + sorted(cnpjs_db)
        cnpj_sel = st.selectbox(
            "Emitente (CNPJ)",
            options=opcoes_cnpj,
            format_func=lambda x: "Todos os CNPJs" if x == "TODOS" else formatar_cnpj_cpf(x),
        )

        status_sel = st.selectbox(
            "Status de Auditoria",
            options=[
                "TODOS",
                StatusComparacao.DIVERGENTE,
                StatusComparacao.CONFORME,
                StatusComparacao.PREENCHIDA_SEM_PREVISAO,
                StatusComparacao.NAO_APLICAVEL_SEM_PREVISAO,
            ],
        )

        st.divider()
        st.markdown("### 🗄️ Conexão & Parâmetros")
        tipo_banco = "PostgreSQL" if "postgres" in DATABASE_URL else "SQLite Local"
        st.caption(f"**Banco ativo:** {tipo_banco}")
        st.caption(f"**Tolerância decimal:** R$ {TOLERANCIA_DECIMAL}")

        if st.button("🔄 Reauditar XMLs com Regras Atuais", use_container_width=True):
            qtd = reauditar_documentos_usuario(usuario_id, competencia_sel)
            st.success(f"{qtd} documento(s) reauditado(s) com sucesso!")
            st.rerun()

        st.divider()
        if st.button("Sair do Sistema", use_container_width=True):
            for k in ["usuario_id", "usuario_nome", "usuario_papel"]:
                st.session_state.pop(k, None)
            st.rerun()

    return {
        "competencia": competencia_sel,
        "cnpj": cnpj_sel,
        "status": status_sel,
    }


# ==============================================================================
# ABA 1: DIVERGÊNCIAS REAIS (DOCUMENTOS + ITENS + CARDS RESUMO POR CAMPO)
# ==============================================================================
def _render_cards_resumo_divergencias(itens: List[ItemFiscal], mapa_docs: Dict[int, DocumentoFiscal]) -> None:
    grupos_cst_cfop: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    grupos_ncm: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    grupos_pis: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    grupos_cofins: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    grupos_ibscbs: Dict[Tuple[str, str, str], Dict[str, Any]] = {}

    def _acumular_grupo(
        bucket: Dict[Tuple[str, str, str], Dict[str, Any]],
        cst_val: str,
        aliq_val: str,
        motivo_val: str,
        v_xml_d: Decimal,
        v_esp_d: Decimal,
        dif_d: Decimal,
        bc_d: Decimal,
        nf_rotulo: str,
    ) -> None:
        chave = (cst_val or "--", aliq_val or "0,00%", motivo_val)
        if chave not in bucket:
            bucket[chave] = {
                "cst": chave[0],
                "aliq": chave[1],
                "motivo": chave[2],
                "qtd": 0,
                "xml": ZERO,
                "esp": ZERO,
                "dif": ZERO,
                "bc": ZERO,
                "nfs": [],
            }
        g = bucket[chave]
        g["qtd"] += 1
        g["xml"] = q2(g["xml"] + v_xml_d)
        g["esp"] = q2(g["esp"] + v_esp_d)
        g["dif"] = q2(g["dif"] + dif_d)
        g["bc"] = q2(g["bc"] + bc_d)
        if nf_rotulo and nf_rotulo not in g["nfs"] and len(g["nfs"]) < 4:
            g["nfs"].append(nf_rotulo)

    for it in itens:
        doc = mapa_docs.get(it.documento_id)
        uf = ((doc.uf_emitente if doc else "") or "").strip().upper()
        n_nf = ((doc.numero_nf if doc else "") or "").strip()
        nf_rotulo = f"NF {n_nf}" if n_nf else ""
        bc_d = q2(to_decimal(it.base_calculo_esperada, ZERO))
        v_prod_d = q2(to_decimal(it.valor_bruto, ZERO))
        bc_ref = bc_d if bc_d > ZERO else v_prod_d

        if it.detalhe_divergencia:
            partes_det = [p.strip() for p in it.detalhe_divergencia.split("|") if p.strip()]
            for p in partes_det:
                if "CFOP" in p:
                    m_cfop = re.search(r"CFOP\s+(\d{4})", p)
                    cod_cfop = m_cfop.group(1) if m_cfop else (it.cfop or "--")
                    motivo_c = f"Divergência de CFOP ({cod_cfop}) em {uf or 'UF N/I'}"
                    _acumular_grupo(grupos_cst_cfop, it.cst_ibscbs or it.cst_pis or "--", "0,00%", motivo_c, v_prod_d, ZERO, ZERO, bc_ref, nf_rotulo)
                if "NCM" in p:
                    motivo_n = f"Divergência de NCM ({it.ncm or '--'}) em {uf or 'UF N/I'}"
                    _acumular_grupo(grupos_ncm, it.ncm or "--", "0,00%", motivo_n, v_prod_d, ZERO, ZERO, bc_ref, nf_rotulo)

        p_xml = q2(to_decimal(it.valor_pis_xml, ZERO))
        p_esp = q2(to_decimal(it.valor_pis_esperado, ZERO))
        if abs(p_xml - p_esp) > TOLERANCIA_DECIMAL or (p_esp == ZERO and p_xml > ZERO):
            dif_p = q2(p_xml - p_esp)
            aliq_p = to_decimal(it.aliq_pis_xml, ZERO)
            mot_p = "Valor informado sem previsão na regra" if p_esp == ZERO and p_xml > ZERO else "Valor divergente do esperado"
            _acumular_grupo(grupos_pis, it.cst_pis or "--", f"{aliq_p:.2f}%", mot_p, p_xml, p_esp, dif_p, bc_ref, nf_rotulo)

        c_xml = q2(to_decimal(it.valor_cofins_xml, ZERO))
        c_esp = q2(to_decimal(it.valor_cofins_esperado, ZERO))
        if abs(c_xml - c_esp) > TOLERANCIA_DECIMAL or (c_esp == ZERO and c_xml > ZERO):
            dif_c = q2(c_xml - c_esp)
            aliq_c = to_decimal(it.aliq_cofins_xml, ZERO)
            mot_c = "Valor informado sem previsão na regra" if c_esp == ZERO and c_xml > ZERO else "Valor divergente do esperado"
            _acumular_grupo(grupos_cofins, it.cst_cofins or "--", f"{aliq_c:.2f}%", mot_c, c_xml, c_esp, dif_c, bc_ref, nf_rotulo)

        for label_trib, v_x, v_e, a_x in [
            ("IBS UF", to_decimal(it.valor_ibs_uf_xml, ZERO), to_decimal(it.valor_ibs_uf_esperado, ZERO), to_decimal(it.aliq_ibs_uf_xml, ZERO)),
            ("IBS MUN", to_decimal(it.valor_ibs_mun_xml, ZERO), to_decimal(it.valor_ibs_mun_esperado, ZERO), to_decimal(it.aliq_ibs_mun_xml, ZERO)),
            ("CBS", to_decimal(it.valor_cbs_xml, ZERO), to_decimal(it.valor_cbs_esperado, ZERO), to_decimal(it.aliq_cbs_xml, ZERO)),
        ]:
            vx_q = q2(v_x)
            ve_q = q2(v_e)
            if abs(vx_q - ve_q) > TOLERANCIA_DECIMAL or (ve_q == ZERO and vx_q > ZERO):
                dif_t = q2(vx_q - ve_q)
                cclass_fmt = it.c_class_trib or "000001"
                mot_t = f"{label_trib} sem previsão na regra (cClassTrib {cclass_fmt})" if ve_q == ZERO and vx_q > ZERO else f"{label_trib} divergente (cClassTrib {cclass_fmt})"
                _acumular_grupo(grupos_ibscbs, it.cst_ibscbs or "000", f"{a_x:.2f}%", mot_t, vx_q, ve_q, dif_t, bc_ref, nf_rotulo)

    def _formatar_grupos_trib(bucket: Dict[Tuple[str, str, str], Dict[str, Any]], limite: int = 6) -> List[str]:
        if not bucket:
            return []
        ordenados = sorted(bucket.values(), key=lambda x: (-abs(x["dif"]), -x["qtd"], x["cst"]))
        linhas_out: List[str] = []
        for g in ordenados[:limite]:
            nfs_txt = f" [{', '.join(g['nfs'])}]" if g["nfs"] else ""
            linhas_out.append(
                f"CST {g['cst']} • Alíq. {g['aliq']} • {g['motivo']} ({g['qtd']}x{nfs_txt}): "
                f"XML {fmt_brl(g['xml'])} | Esp. {fmt_brl(g['esp'])} | Dif. {fmt_brl(g['dif'])}"
            )
        if len(ordenados) > limite:
            linhas_out.append(f"(+{len(ordenados) - limite} agrupamento(s))")
        return linhas_out

    def _formatar_grupos_cadastro(bucket: Dict[Tuple[str, str, str], Dict[str, Any]], limite: int = 6) -> List[str]:
        if not bucket:
            return []
        ordenados = sorted(bucket.values(), key=lambda x: (-x["qtd"], x["cst"]))
        linhas_out: List[str] = []
        for g in ordenados[:limite]:
            nfs_txt = f" [{', '.join(g['nfs'])}]" if g["nfs"] else ""
            linhas_out.append(f"{g['motivo']} ({g['qtd']} item(ns){nfs_txt})")
        if len(ordenados) > limite:
            linhas_out.append(f"(+{len(ordenados) - limite} agrupamento(s))")
        return linhas_out

    cards_cfg = [
        ("CST / CFOP", _formatar_grupos_cadastro(grupos_cst_cfop)),
        ("NCM", _formatar_grupos_cadastro(grupos_ncm)),
        ("PIS", _formatar_grupos_trib(grupos_pis)),
        ("COFINS", _formatar_grupos_trib(grupos_cofins)),
        ("IBS / CBS / TOTAIS", _formatar_grupos_trib(grupos_ibscbs)),
    ]

    st.markdown("#### 🔍 Itens com Divergência (Resumo por CST + Alíquota + Motivo)")
    html_cards = ['<div class="div-motivos-grid">']
    for titulo, linhas in cards_cfg:
        if not linhas:
            html_cards.append(
                f'<div class="div-motivo-card-ok">'
                f'<div class="div-motivo-titulo-ok">{_html.escape(titulo)}</div>'
                f'<div class="div-motivo-texto-ok">Sem divergência</div>'
                f'</div>'
            )
        else:
            texto_escaped = "<br>".join(_html.escape(x) for x in linhas)
            html_cards.append(
                f'<div class="div-motivo-card-err">'
                f'<div class="div-motivo-titulo-err">{_html.escape(titulo)}</div>'
                f'<div class="div-motivo-texto-err">{texto_escaped}</div>'
                f'</div>'
            )
    html_cards.append("</div>")
    st.markdown("".join(html_cards), unsafe_allow_html=True)


def _render_aba_divergencias_reais(usuario_id: int, filtros: Dict[str, Any]) -> None:
    docs_div, itens_all, mapa_all = _carregar_docs_e_itens_filtrados(usuario_id, filtros, apenas_divergentes=True)
    _, todos_itens_filtro, mapa_filtro = _carregar_docs_e_itens_filtrados(usuario_id, filtros, apenas_divergentes=False)

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">Divergências Reais (Documentos)</div>', unsafe_allow_html=True)

    comps_disponiveis = sorted({(d.competencia or "").strip() for d in docs_div if (d.competencia or "").strip()}, reverse=True)
    emitentes_map: Dict[str, str] = {}
    for d in docs_div:
        cnpj_e = (d.cnpj_emitente or "").strip()
        nome_e = (d.nome_emitente or "").strip()
        if cnpj_e and cnpj_e not in emitentes_map:
            emitentes_map[cnpj_e] = f"{formatar_cnpj_cpf(cnpj_e)} — {nome_e}" if nome_e else formatar_cnpj_cpf(cnpj_e)
    emitentes_opcoes = sorted(emitentes_map.keys(), key=lambda c: emitentes_map[c])
    ufs_disponiveis = sorted({(d.uf_emitente or "").strip().upper() for d in docs_div if (d.uf_emitente or "").strip()})

    c1, c2, c3, c4 = st.columns([1.0, 1.5, 0.9, 1.8])
    with c1:
        comps_sel = st.multiselect(
            "Filtrar por Competência",
            options=comps_disponiveis,
            placeholder="Todas (AAAA-MM)...",
            key="div_filtro_comp",
        )
    with c2:
        emitentes_sel = st.multiselect(
            "Filtrar por Emitente",
            options=emitentes_opcoes,
            format_func=lambda c: emitentes_map.get(c, c),
            placeholder="Todos os emitentes...",
            key="div_filtro_emit",
        )
    with c3:
        ufs_sel = st.multiselect(
            "Filtrar por UF",
            options=ufs_disponiveis,
            placeholder="UFs...",
            key="div_filtro_uf",
        )
    with c4:
        busca_txt = st.text_input(
            "Buscar por documento, item, NCM, CFOP, CST ou produto",
            placeholder="Ex.: 5101, CST 01, 23099010 ou descrição...",
            key="div_filtro_busca",
        )

    docs_filtrados = docs_div
    if comps_sel:
        docs_filtrados = [d for d in docs_filtrados if (d.competencia or "").strip() in comps_sel]
    if emitentes_sel:
        docs_filtrados = [d for d in docs_filtrados if (d.cnpj_emitente or "").strip() in emitentes_sel]
    if ufs_sel:
        docs_filtrados = [d for d in docs_filtrados if (d.uf_emitente or "").strip().upper() in ufs_sel]

    if busca_txt and busca_txt.strip():
        termo = busca_txt.strip().lower()
        itens_match_doc_ids = {
            it.documento_id
            for it in itens_all
            if termo in (it.ncm or "").lower()
            or termo in (it.cfop or "").lower()
            or termo in (it.cst_pis or "").lower()
            or termo in (it.cst_cofins or "").lower()
            or termo in (it.cst_ibscbs or "").lower()
            or termo in (it.descricao or "").lower()
            or termo in (it.codigo_produto or "").lower()
            or termo in (it.detalhe_divergencia or "").lower()
        }
        docs_filtrados = [
            d
            for d in docs_filtrados
            if d.id in itens_match_doc_ids
            or termo in (d.numero_nf or "").lower()
            or termo in (d.nome_emitente or "").lower()
            or termo in (d.cnpj_emitente or "").lower()
            or termo in (d.resumo_auditoria or "").lower()
        ]

    if docs_filtrados:
        df_div_docs = pd.DataFrame(
            [
                {
                    "numero_nf": d.numero_nf,
                    "competencia": d.competencia,
                    "uf": d.uf_emitente,
                    "emitente": d.nome_emitente,
                    "cnpj_emitente": d.cnpj_emitente,
                    "data_emissao": d.data_emissao.strftime("%d/%m/%Y %H:%M") if d.data_emissao else "",
                    "valor_nf": d.valor_total_nf,
                    "ibs_total": round(float(to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO)), 2),
                    "cbs_total": d.valor_cbs,
                    "motivos_resumo": d.resumo_auditoria,
                }
                for d in docs_filtrados
            ]
        )
        st.dataframe(df_div_docs, use_container_width=True, hide_index=True)

        itens_por_doc: Dict[int, List[ItemFiscal]] = {}
        for it in (todos_itens_filtro or itens_all):
            itens_por_doc.setdefault(it.documento_id, []).append(it)

        with st.expander(f"📄 Detalhe por Documento ({len(docs_filtrados)} nota(s))", expanded=False):
            for d in docs_filtrados:
                itens_doc = itens_por_doc.get(d.id, [])
                qtd_itens_total = len(itens_doc)
                itens_div_doc = [
                    it
                    for it in itens_doc
                    if it.status_item in (StatusComparacao.DIVERGENTE, StatusComparacao.PREENCHIDA_SEM_PREVISAO)
                    or (it.detalhe_divergencia or "").strip() != ""
                ]
                qtd_itens_div = len(itens_div_doc)

                ibs_cbs_xml_doc = q2(
                    to_decimal(d.valor_ibs_uf, ZERO)
                    + to_decimal(d.valor_ibs_mun, ZERO)
                    + to_decimal(d.valor_cbs, ZERO)
                )
                ibs_cbs_esp_doc = q2(to_decimal(d.valor_ibs_cbs_esperado, ZERO))
                if ibs_cbs_esp_doc == ZERO and itens_doc:
                    ibs_cbs_esp_doc = q2(
                        sum(
                            to_decimal(it.valor_ibs_uf_esperado, ZERO)
                            + to_decimal(it.valor_ibs_mun_esperado, ZERO)
                            + to_decimal(it.valor_cbs_esperado, ZERO)
                            for it in itens_doc
                        )
                    )
                dif_ibs_cbs_exata = q2(ibs_cbs_xml_doc - ibs_cbs_esp_doc)

                if itens_doc:
                    pis_xml_doc = q2(sum(to_decimal(it.valor_pis_xml, ZERO) for it in itens_doc))
                    pis_esp_doc = q2(sum(to_decimal(it.valor_pis_esperado, ZERO) for it in itens_doc))
                    cofins_xml_doc = q2(sum(to_decimal(it.valor_cofins_xml, ZERO) for it in itens_doc))
                    cofins_esp_doc = q2(sum(to_decimal(it.valor_cofins_esperado, ZERO) for it in itens_doc))
                else:
                    pis_xml_doc = q2(to_decimal(d.valor_pis, ZERO))
                    pis_esp_doc = ZERO
                    cofins_xml_doc = q2(to_decimal(d.valor_cofins, ZERO))
                    cofins_esp_doc = ZERO

                dif_pis_exata = q2(pis_xml_doc - pis_esp_doc)
                dif_cofins_exata = q2(cofins_xml_doc - cofins_esp_doc)
                dif_pis_cofins_exata = q2(dif_pis_exata + dif_cofins_exata)

                st.markdown(
                    f"**NF {d.numero_nf}** | Série {d.serie_nf} | Emissor: **{d.nome_emitente}** "
                    f"({formatar_cnpj_cpf(d.cnpj_emitente)} - {d.uf_emitente}) | Valor NF: **{fmt_brl(d.valor_total_nf)}**"
                )
                m1, m2, m3 = st.columns(3)
                m1.metric(
                    "Itens Divergentes",
                    f"{qtd_itens_div} / {qtd_itens_total}",
                    delta=f"{qtd_itens_div} divergente(s)" if qtd_itens_div else "0 divergentes",
                    delta_color="inverse" if qtd_itens_div else "off",
                )
                m2.metric(
                    "Diferença IBS/CBS (XML − Esp.)",
                    fmt_brl(dif_ibs_cbs_exata),
                    delta=f"XML {fmt_brl(ibs_cbs_xml_doc)} vs Esp. {fmt_brl(ibs_cbs_esp_doc)}",
                    delta_color="inverse" if dif_ibs_cbs_exata != ZERO else "off",
                )
                m3.metric(
                    "Diferença PIS/COFINS (XML − Esp.)",
                    fmt_brl(dif_pis_cofins_exata),
                    delta=f"PIS {fmt_brl(dif_pis_exata)} | COFINS {fmt_brl(dif_cofins_exata)}",
                    delta_color="inverse" if dif_pis_cofins_exata != ZERO else "off",
                )
                st.caption(f"Chave: {formatar_chave_acesso(d.chave_acesso)} | Motivos: {d.resumo_auditoria}")
                st.divider()
    else:
        st.info("Nenhuma nota com divergência real encontrada com os filtros atuais.")

    itens_div = [
        it
        for it in todos_itens_filtro
        if it.status_item in (StatusComparacao.DIVERGENTE, StatusComparacao.PREENCHIDA_SEM_PREVISAO)
        or (it.detalhe_divergencia or "").strip() != ""
    ]
    if comps_sel:
        itens_div = [
            it
            for it in itens_div
            if ((mapa_filtro.get(it.documento_id).competencia if mapa_filtro.get(it.documento_id) else "") or "").strip() in comps_sel
        ]
    if emitentes_sel:
        itens_div = [
            it
            for it in itens_div
            if ((mapa_filtro.get(it.documento_id).cnpj_emitente if mapa_filtro.get(it.documento_id) else "") or "").strip() in emitentes_sel
        ]
    if ufs_sel:
        itens_div = [
            it
            for it in itens_div
            if ((mapa_filtro.get(it.documento_id).uf_emitente if mapa_filtro.get(it.documento_id) else "") or "").strip().upper() in ufs_sel
        ]
    if busca_txt and busca_txt.strip():
        termo = busca_txt.strip().lower()
        itens_div = [
            it
            for it in itens_div
            if termo in (it.ncm or "").lower()
            or termo in (it.cfop or "").lower()
            or termo in (it.cst_pis or "").lower()
            or termo in (it.cst_cofins or "").lower()
            or termo in (it.descricao or "").lower()
            or termo in (it.detalhe_divergencia or "").lower()
            or termo in ((mapa_filtro.get(it.documento_id).numero_nf if mapa_filtro.get(it.documento_id) else "") or "").lower()
        ]

    _render_cards_resumo_divergencias(itens_div or todos_itens_filtro, mapa_filtro)

    if itens_div:
        df_div_itens = pd.DataFrame(
            [
                {
                    "numero_nf": (mapa_filtro.get(it.documento_id).numero_nf if mapa_filtro.get(it.documento_id) else ""),
                    "uf": (mapa_filtro.get(it.documento_id).uf_emitente if mapa_filtro.get(it.documento_id) else ""),
                    "n_item": it.n_item,
                    "ncm": it.ncm,
                    "cfop": it.cfop,
                    "descricao": it.descricao,
                    "valor_item": it.valor_bruto,
                    "cst_pis": it.cst_pis,
                    "valor_pis": it.valor_pis_xml,
                    "cst_cofins": it.cst_cofins,
                    "valor_cofins": it.valor_cofins_xml,
                    "ibs_calculado": round(float(to_decimal(it.valor_ibs_uf_esperado, ZERO) + to_decimal(it.valor_ibs_mun_esperado, ZERO)), 2),
                    "cbs_calculado": it.valor_cbs_esperado,
                    "motivo_ibscbs": it.detalhe_divergencia,
                }
                for it in itens_div
            ]
        )
        st.dataframe(df_div_itens, use_container_width=True, hide_index=True)

    st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# ABA 2: CRUZAMENTO CONTÁBIL (CNPJ / PERÍODO)
# ==============================================================================
def _render_aba_cruzamento_contabil(usuario_id: int, filtros: Dict[str, Any]) -> None:
    docs, _, _ = _carregar_docs_e_itens_filtrados(usuario_id, filtros, apenas_divergentes=False)
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">📊 Cruzamento Contábil (CNPJ / Período)</div>', unsafe_allow_html=True)

    if not docs:
        st.info("Nenhum documento encontrado para o cruzamento contábil.")
        st.markdown("</div>", unsafe_allow_html=True)
        return

    agrupado: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for d in docs:
        chave = (d.competencia or "SEM_COMP", d.cnpj_emitente or "")
        if chave not in agrupado:
            agrupado[chave] = {
                "Competência": chave[0],
                "CNPJ Emitente": formatar_cnpj_cpf(chave[1]),
                "Emitente": d.nome_emitente,
                "UF": d.uf_emitente,
                "Qtd. Notas": 0,
                "Notas Divergentes": 0,
                "Valor Produtos": ZERO,
                "Valor Total NF": ZERO,
                "PIS XML": ZERO,
                "COFINS XML": ZERO,
                "IBS XML": ZERO,
                "CBS XML": ZERO,
                "IBS/CBS Esperado": ZERO,
                "Diferença IBS/CBS": ZERO,
            }
        row = agrupado[chave]
        row["Qtd. Notas"] += 1
        if d.status_auditoria == StatusComparacao.DIVERGENTE:
            row["Notas Divergentes"] += 1
        row["Valor Produtos"] += to_decimal(d.valor_produtos, ZERO)
        row["Valor Total NF"] += to_decimal(d.valor_total_nf, ZERO)
        row["PIS XML"] += to_decimal(d.valor_pis, ZERO)
        row["COFINS XML"] += to_decimal(d.valor_cofins, ZERO)
        row["IBS XML"] += to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO)
        row["CBS XML"] += to_decimal(d.valor_cbs, ZERO)
        row["IBS/CBS Esperado"] += to_decimal(d.valor_ibs_cbs_esperado, ZERO)
        row["Diferença IBS/CBS"] += to_decimal(d.diferenca_ibs_cbs, ZERO)

    linhas = []
    for r in agrupado.values():
        linhas.append(
            {
                "Competência": r["Competência"],
                "CNPJ Emitente": r["CNPJ Emitente"],
                "Emitente": r["Emitente"],
                "UF": r["UF"],
                "Qtd. Notas": r["Qtd. Notas"],
                "Notas Divergentes": r["Notas Divergentes"],
                "Valor Produtos": float(q2(r["Valor Produtos"])),
                "Valor Total NF": float(q2(r["Valor Total NF"])),
                "PIS XML": float(q2(r["PIS XML"])),
                "COFINS XML": float(q2(r["COFINS XML"])),
                "IBS XML": float(q2(r["IBS XML"])),
                "CBS XML": float(q2(r["CBS XML"])),
                "IBS/CBS Esperado": float(q2(r["IBS/CBS Esperado"])),
                "Diferença IBS/CBS": float(q2(r["Diferença IBS/CBS"])),
            }
        )
    st.dataframe(pd.DataFrame(linhas), use_container_width=True, hide_index=True)
    st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# ABA 3: ITENS (PIS / COFINS / IBS / CBS)
# ==============================================================================
def _render_aba_itens_tributos(usuario_id: int, filtros: Dict[str, Any]) -> None:
    _, itens, mapa_docs = _carregar_docs_e_itens_filtrados(usuario_id, filtros, apenas_divergentes=False)
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">📋 Itens Fiscais — PIS / COFINS / IBS / CBS</div>', unsafe_allow_html=True)

    if not itens:
        st.info("Nenhum item encontrado para os filtros selecionados.")
        st.markdown("</div>", unsafe_allow_html=True)
        return

    df_itens = pd.DataFrame(
        [
            {
                "NF": (mapa_docs.get(it.documento_id).numero_nf if mapa_docs.get(it.documento_id) else ""),
                "UF": (mapa_docs.get(it.documento_id).uf_emitente if mapa_docs.get(it.documento_id) else ""),
                "Item": it.n_item,
                "Código": it.codigo_produto,
                "Descrição": it.descricao,
                "NCM": it.ncm,
                "CFOP": it.cfop,
                "Vlr. Item": it.valor_bruto,
                "Base Esp.": it.base_calculo_esperada,
                "CST PIS": it.cst_pis,
                "Alíq. PIS": it.aliq_pis_xml,
                "PIS XML": it.valor_pis_xml,
                "PIS Esp.": it.valor_pis_esperado,
                "CST COFINS": it.cst_cofins,
                "Alíq. COFINS": it.aliq_cofins_xml,
                "COFINS XML": it.valor_cofins_xml,
                "COFINS Esp.": it.valor_cofins_esperado,
                "CST IBS/CBS": it.cst_ibscbs,
                "cClassTrib": it.c_class_trib,
                "IBS UF XML": it.valor_ibs_uf_xml,
                "IBS UF Esp.": it.valor_ibs_uf_esperado,
                "IBS Mun XML": it.valor_ibs_mun_xml,
                "CBS XML": it.valor_cbs_xml,
                "CBS Esp.": it.valor_cbs_esperado,
                "Status": it.status_item,
                "Detalhe": it.detalhe_divergencia,
            }
            for it in itens
        ]
    )
    st.dataframe(df_itens, use_container_width=True, hide_index=True)
    st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# ABA 4: TOTAIS POR UF
# ==============================================================================
def _render_aba_totais_uf(usuario_id: int, filtros: Dict[str, Any]) -> None:
    docs, _, _ = _carregar_docs_e_itens_filtrados(usuario_id, filtros, apenas_divergentes=False)
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">🗺️ Totais Consolidados por UF</div>', unsafe_allow_html=True)

    if not docs:
        st.info("Nenhum documento encontrado para consolidar por UF.")
        st.markdown("</div>", unsafe_allow_html=True)
        return

    por_uf: Dict[str, Dict[str, Any]] = {}
    for d in docs:
        uf = (d.uf_emitente or "N/I").strip().upper()
        if uf not in por_uf:
            por_uf[uf] = {
                "UF": uf,
                "Qtd. Notas": 0,
                "Divergentes": 0,
                "Valor Total NF": ZERO,
                "PIS XML": ZERO,
                "COFINS XML": ZERO,
                "IBS XML": ZERO,
                "CBS XML": ZERO,
                "IBS/CBS Esperado": ZERO,
                "Diferença": ZERO,
            }
        row = por_uf[uf]
        row["Qtd. Notas"] += 1
        if d.status_auditoria == StatusComparacao.DIVERGENTE:
            row["Divergentes"] += 1
        row["Valor Total NF"] += to_decimal(d.valor_total_nf, ZERO)
        row["PIS XML"] += to_decimal(d.valor_pis, ZERO)
        row["COFINS XML"] += to_decimal(d.valor_cofins, ZERO)
        row["IBS XML"] += to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO)
        row["CBS XML"] += to_decimal(d.valor_cbs, ZERO)
        row["IBS/CBS Esperado"] += to_decimal(d.valor_ibs_cbs_esperado, ZERO)
        row["Diferença"] += to_decimal(d.diferenca_ibs_cbs, ZERO)

    linhas = [
        {
            "UF": r["UF"],
            "Qtd. Notas": r["Qtd. Notas"],
            "Divergentes": r["Divergentes"],
            "Valor Total NF": float(q2(r["Valor Total NF"])),
            "PIS XML": float(q2(r["PIS XML"])),
            "COFINS XML": float(q2(r["COFINS XML"])),
            "IBS XML": float(q2(r["IBS XML"])),
            "CBS XML": float(q2(r["CBS XML"])),
            "IBS/CBS Esperado": float(q2(r["IBS/CBS Esperado"])),
            "Diferença": float(q2(r["Diferença"])),
        }
        for r in sorted(por_uf.values(), key=lambda x: x["UF"])
    ]
    st.dataframe(pd.DataFrame(linhas), use_container_width=True, hide_index=True)
    st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# ABA 5: CRÉDITOS PIS/COFINS (XML x SPED + CONCILIAÇÃO)
# ==============================================================================
def _montar_dataframe_conciliacao_sped(
    controles: List[ControleCreditoMensal],
    registros: List[RegistroCreditoSped1100_1500],
    docs_usuario: List[DocumentoFiscal],
) -> pd.DataFrame:
    if not controles and not registros and not docs_usuario:
        return pd.DataFrame()

    mapa_xml: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for d in docs_usuario:
        comp = (d.competencia or "").strip()
        cnpj_l = somente_digitos(d.cnpj_emitente)
        if not comp and not cnpj_l:
            continue
        chave = (comp, cnpj_l)
        if chave not in mapa_xml:
            mapa_xml[chave] = {
                "pis_xml": ZERO,
                "cofins_xml": ZERO,
                "nome_emit": d.nome_emitente or "",
            }
        mapa_xml[chave]["pis_xml"] = q2(mapa_xml[chave]["pis_xml"] + to_decimal(d.valor_pis, ZERO))
        mapa_xml[chave]["cofins_xml"] = q2(mapa_xml[chave]["cofins_xml"] + to_decimal(d.valor_cofins, ZERO))

    chaves_vistas: Set[Tuple[str, str]] = set()
    linhas: List[Dict[str, Any]] = []

    for c in controles:
        comp = (c.competencia or "").strip()
        cnpj_limpo = somente_digitos(c.cnpj)
        chave = (comp, cnpj_limpo)
        chaves_vistas.add(chave)

        xml_vals = mapa_xml.get(chave, {"pis_xml": ZERO, "cofins_xml": ZERO})
        regs_comp = [
            r
            for r in registros
            if (r.competencia or "").strip() == comp and somente_digitos(r.cnpj) == cnpj_limpo
        ]
        sld_fim_1100_1500 = q2(sum(to_decimal(r.sld_cred_fim, ZERO) for r in regs_comp))
        desc_efd_1100_1500 = q2(sum(to_decimal(r.vl_cred_desc_efd, ZERO) for r in regs_comp))

        pis_sped = q2(to_decimal(c.credito_pis_sped, ZERO))
        cof_sped = q2(to_decimal(c.credito_cofins_sped, ZERO))
        tot_sped = q2(pis_sped + cof_sped)
        tot_xml = q2(xml_vals["pis_xml"] + xml_vals["cofins_xml"])
        utilizado = q2(to_decimal(c.credito_utilizado_compensado, ZERO))
        saldo_disp = q2(tot_sped - utilizado)
        dif_sped_xml = q2(tot_sped - tot_xml)

        if abs(dif_sped_xml) <= TOLERANCIA_DECIMAL:
            status_conc = "CONCILIADO"
        elif tot_sped == ZERO and tot_xml > ZERO:
            status_conc = "XML_SEM_SPED"
        elif tot_sped > ZERO and tot_xml == ZERO:
            status_conc = "SPED_SEM_XML"
        else:
            status_conc = "DIVERGENTE"

        linhas.append(
            {
                "Competência": comp,
                "CNPJ": formatar_cnpj_cpf(cnpj_limpo),
                "Empresa": c.nome_empresa,
                "PIS SPED": float(pis_sped),
                "PIS XML": float(xml_vals["pis_xml"]),
                "COFINS SPED": float(cof_sped),
                "COFINS XML": float(xml_vals["cofins_xml"]),
                "Total SPED": float(tot_sped),
                "Total XML": float(tot_xml),
                "Dif. (SPED - XML)": float(dif_sped_xml),
                "Utilizado/Comp.": float(utilizado),
                "Saldo Disponível": float(saldo_disp),
                "Descontado EFD (1100/1500)": float(desc_efd_1100_1500),
                "Saldo Final (1100/1500)": float(sld_fim_1100_1500),
                "Status Conciliação": status_conc,
            }
        )

    for chave, xml_vals in mapa_xml.items():
        if chave in chaves_vistas:
            continue
        tot_xml = q2(xml_vals["pis_xml"] + xml_vals["cofins_xml"])
        if tot_xml == ZERO:
            continue
        comp, cnpj_limpo = chave
        linhas.append(
            {
                "Competência": comp,
                "CNPJ": formatar_cnpj_cpf(cnpj_limpo),
                "Empresa": xml_vals.get("nome_emit", ""),
                "PIS SPED": 0.0,
                "PIS XML": float(xml_vals["pis_xml"]),
                "COFINS SPED": 0.0,
                "COFINS XML": float(xml_vals["cofins_xml"]),
                "Total SPED": 0.0,
                "Total XML": float(tot_xml),
                "Dif. (SPED - XML)": float(q2(ZERO - tot_xml)),
                "Utilizado/Comp.": 0.0,
                "Saldo Disponível": 0.0,
                "Descontado EFD (1100/1500)": 0.0,
                "Saldo Final (1100/1500)": 0.0,
                "Status Conciliação": "XML_SEM_SPED",
            }
        )

    return pd.DataFrame(linhas)


def _render_aba_creditos_sped(usuario_id: int, competencia_filtro: str) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">💳 Créditos PIS/COFINS (XML x SPED — M100/M500/1100/1500)</div>', unsafe_allow_html=True)

    db = SessionLocal()
    try:
        q_ctrl = db.query(ControleCreditoMensal).filter(ControleCreditoMensal.usuario_id == usuario_id)
        q_reg = db.query(RegistroCreditoSped1100_1500).filter(RegistroCreditoSped1100_1500.usuario_id == usuario_id)
        q_docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id)
        if competencia_filtro != "TODAS":
            q_ctrl = q_ctrl.filter(ControleCreditoMensal.competencia == competencia_filtro)
            q_reg = q_reg.filter(RegistroCreditoSped1100_1500.competencia == competencia_filtro)
            q_docs = q_docs.filter(DocumentoFiscal.competencia == competencia_filtro)
        controles = q_ctrl.order_by(ControleCreditoMensal.competencia.desc(), ControleCreditoMensal.id.desc()).all()
        registros = q_reg.order_by(RegistroCreditoSped1100_1500.competencia.desc(), RegistroCreditoSped1100_1500.id.desc()).all()
        docs_usuario = q_docs.all()
    finally:
        db.close()

    empresas_cad, historicos_emp = _obter_empresas_cadastradas_e_historicos(usuario_id)
    mapa_emp_cad: Dict[str, EmpresaCadastrada] = {somente_digitos(e.cnpj): e for e in empresas_cad}
    cnpjs_disponiveis = sorted(historicos_emp.keys())

    with st.expander("🏢 Cadastro de Empresas (Persistido no Banco)", expanded=not bool(cnpjs_disponiveis)):
        with st.form("form_cadastro_empresa_credito"):
            e1, e2, e3 = st.columns([1.4, 2.2, 0.8])
            cnpj_cad_in = e1.text_input("CNPJ / CPF da Empresa*", placeholder="00.000.000/0001-00")
            razao_cad_in = e2.text_input("Razão Social / Nome Empresarial*", placeholder="Ex.: Empresa Exemplo LTDA")
            uf_cad_in = (e3.text_input("UF", placeholder="RJ", max_chars=2) or "").strip().upper()

            e4, e5, e6 = st.columns([1.2, 1.4, 2.6])
            crt_cad_in = e4.selectbox("CRT", ["", "1", "2", "3"])
            regime_cad_in = e5.selectbox("Regime Tributário", ["", "SIMPLES", "PRESUMIDO", "REAL"])
            obs_cad_in = e6.text_input("Observação / Notas da Empresa", placeholder="Ex.: Regime não cumulativo / crédito presumido")

            if st.form_submit_button("💾 Salvar / Atualizar Empresa", type="primary"):
                cnpj_cad_l = somente_digitos(cnpj_cad_in)
                if len(cnpj_cad_l) not in (11, 14):
                    st.error("Informe um CNPJ (14 dígitos) ou CPF (11 dígitos) válido.")
                elif not razao_cad_in.strip():
                    st.error("Informe a Razão Social da empresa.")
                else:
                    _sincronizar_empresa_no_banco(
                        usuario_id=usuario_id,
                        cnpj=cnpj_cad_l,
                        razao_social=razao_cad_in.strip(),
                        uf=uf_cad_in.strip(),
                        crt=crt_cad_in,
                        regime_tributario=regime_cad_in,
                        observacao=obs_cad_in.strip(),
                    )
                    st.success(f"Empresa {razao_cad_in.strip()} ({formatar_cnpj_cpf(cnpj_cad_l)}) salva no banco!")
                    st.rerun()

        if empresas_cad:
            df_emps = pd.DataFrame(
                [
                    {
                        "ID": e.id,
                        "CNPJ": formatar_cnpj_cpf(e.cnpj),
                        "Razão Social": e.razao_social,
                        "UF": e.uf,
                        "CRT": e.crt,
                        "Regime": e.regime_tributario,
                        "Observação": e.observacao,
                    }
                    for e in empresas_cad
                ]
            )
            st.dataframe(df_emps, use_container_width=True, hide_index=True)

    comp_default = competencia_filtro if competencia_filtro != "TODAS" else datetime.now().strftime("%Y-%m")

    with st.expander("➕ Lançar / Atualizar Controle Mensal de Crédito (PIS / COFINS)", expanded=not bool(controles)):
        opcoes_sel_emp = ["[Nova / Digitar CNPJ manualmente]"] + cnpjs_disponiveis

        def _fmt_emp_sel(val: str) -> str:
            if val == "[Nova / Digitar CNPJ manualmente]":
                return val
            h = historicos_emp.get(val, {})
            nome_h = h.get("nome_empresa") or (mapa_emp_cad[val].razao_social if val in mapa_emp_cad else "Sem razão social")
            comp_h = h.get("ultima_competencia") or "--"
            return f"{formatar_cnpj_cpf(val)} — {nome_h} (Últ. comp.: {comp_h})"

        emp_selecionada = st.selectbox(
            "Selecionar Empresa Cadastrada / Importada (traz créditos e valores anteriores)",
            options=opcoes_sel_emp,
            format_func=_fmt_emp_sel,
            key="sel_empresa_controle_credito_aba5",
        )

        hist_sel = historicos_emp.get(emp_selecionada, {}) if emp_selecionada != "[Nova / Digitar CNPJ manualmente]" else {}
        emp_obj_sel = mapa_emp_cad.get(emp_selecionada) if emp_selecionada != "[Nova / Digitar CNPJ manualmente]" else None

        if hist_sel:
            st.info(
                f"**Valores anteriores carregados para {formatar_cnpj_cpf(emp_selecionada)}** "
                f"(Última competência: **{hist_sel.get('ultima_competencia') or '--'}**): "
                f"Crédito PIS SPED **{fmt_brl(hist_sel.get('credito_pis_sped', 0.0))}** | "
                f"Crédito COFINS SPED **{fmt_brl(hist_sel.get('credito_cofins_sped', 0.0))}** | "
                f"Utilizado/Comp. **{fmt_brl(hist_sel.get('credito_utilizado_compensado', 0.0))}** | "
                f"Saldo Final 1100/1500 **{fmt_brl(hist_sel.get('saldo_final_1100_1500', 0.0))}** | "
                f"XMLs Históricos: PIS **{fmt_brl(hist_sel.get('pis_xml_historico', 0.0))}** / COFINS **{fmt_brl(hist_sel.get('cofins_xml_historico', 0.0))}**"
            )

        with st.form("form_controle_credito_pis_cofins"):
            f1, f2, f3 = st.columns(3)
            comp_in = f1.text_input("Competência (AAAA-MM)*", value=comp_default)
            cnpj_in = f2.text_input(
                "CNPJ da Empresa*",
                value=formatar_cnpj_cpf(emp_selecionada) if emp_selecionada != "[Nova / Digitar CNPJ manualmente]" else "",
                placeholder="00.000.000/0001-00",
            )
            nome_in = f3.text_input(
                "Nome / Razão Social",
                value=hist_sel.get("nome_empresa", "") or (emp_obj_sel.razao_social if emp_obj_sel else ""),
                placeholder="Opcional",
            )

            f4, f5, f6 = st.columns(3)
            pis_sped_in = f4.number_input(
                "Crédito PIS SPED (R$)",
                min_value=0.0,
                value=float(hist_sel.get("credito_pis_sped", 0.0)),
                step=10.0,
                format="%.2f",
            )
            cofins_sped_in = f5.number_input(
                "Crédito COFINS SPED (R$)",
                min_value=0.0,
                value=float(hist_sel.get("credito_cofins_sped", 0.0)),
                step=10.0,
                format="%.2f",
            )
            utilizado_in = f6.number_input(
                "Crédito Utilizado / Compensado (R$)",
                min_value=0.0,
                value=float(hist_sel.get("credito_utilizado_compensado", 0.0)),
                step=10.0,
                format="%.2f",
            )

            f7, f8, f9 = st.columns(3)
            usar_sld_ant = f7.checkbox(
                "Usar saldo anterior manual",
                value=bool(hist_sel.get("usar_saldo_anterior_manual", False)),
            )
            sld_ant_in = f8.number_input(
                "Saldo Anterior Manual (R$)",
                min_value=0.0,
                value=float(hist_sel.get("saldo_anterior_manual", 0.0)),
                step=10.0,
                format="%.2f",
            )
            obs_in = f9.text_input(
                "Observação",
                value=hist_sel.get("observacao", ""),
                placeholder="Ex.: Ajuste PER/DCOMP ou M100/M500",
            )

            if st.form_submit_button("💾 Salvar Controle Mensal", type="primary"):
                cnpj_limpo = somente_digitos(cnpj_in)
                comp_limpa = (comp_in or "").strip()
                if not re.match(r"^\d{4}-\d{2}$", comp_limpa):
                    st.error("Informe uma competência válida no formato AAAA-MM.")
                elif len(cnpj_limpo) not in (11, 14):
                    st.error("Informe um CNPJ (14 dígitos) ou CPF (11 dígitos) válido.")
                else:
                    db = SessionLocal()
                    try:
                        existente = (
                            db.query(ControleCreditoMensal)
                            .filter(
                                ControleCreditoMensal.usuario_id == usuario_id,
                                ControleCreditoMensal.competencia == comp_limpa,
                                ControleCreditoMensal.cnpj == cnpj_limpo,
                            )
                            .first()
                        )
                        if existente:
                            if nome_in.strip():
                                existente.nome_empresa = nome_in.strip()
                            existente.credito_pis_sped = float(q2(to_decimal(pis_sped_in, ZERO)))
                            existente.credito_cofins_sped = float(q2(to_decimal(cofins_sped_in, ZERO)))
                            existente.credito_utilizado_compensado = float(q2(to_decimal(utilizado_in, ZERO)))
                            existente.usar_saldo_anterior_manual = bool(usar_sld_ant)
                            existente.saldo_anterior_manual = float(q2(to_decimal(sld_ant_in, ZERO)))
                            existente.observacao = obs_in.strip()
                            existente.atualizado_em = _utcnow()
                        else:
                            db.add(
                                ControleCreditoMensal(
                                    usuario_id=usuario_id,
                                    competencia=comp_limpa,
                                    cnpj=cnpj_limpo,
                                    nome_empresa=nome_in.strip(),
                                    credito_pis_sped=float(q2(to_decimal(pis_sped_in, ZERO))),
                                    credito_cofins_sped=float(q2(to_decimal(cofins_sped_in, ZERO))),
                                    credito_utilizado_compensado=float(q2(to_decimal(utilizado_in, ZERO))),
                                    usar_saldo_anterior_manual=bool(usar_sld_ant),
                                    saldo_anterior_manual=float(q2(to_decimal(sld_ant_in, ZERO))),
                                    observacao=obs_in.strip(),
                                )
                            )
                        db.commit()
                    finally:
                        db.close()

                    _sincronizar_empresa_no_banco(
                        usuario_id=usuario_id,
                        cnpj=cnpj_limpo,
                        razao_social=nome_in.strip(),
                        observacao=obs_in.strip(),
                    )
                    st.success(f"Controle mensal salvo para {formatar_cnpj_cpf(cnpj_limpo)} ({comp_limpa})!")
                    st.rerun()

    with st.expander("📑 Importar / Lançar Registros 1100 (PIS) e 1500 (COFINS)", expanded=False):
        st.markdown("Importe o **`.txt` do SPED Contribuições** ou lance manualmente um registro 1100 / 1500:")
        up_sped_aba = st.file_uploader(
            "Arquivo SPED Contribuições (.txt)",
            type=["txt"],
            accept_multiple_files=False,
            key="uploader_sped_aba5",
        )
        if st.button("📥 Processar SPED (.txt)", key="btn_processar_sped_aba5", disabled=up_sped_aba is None):
            dados_sp = _parsear_sped_contribuicoes_bytes(up_sped_aba.getvalue())
            qtd_r, info_s = salvar_sped_contribuicoes_usuario(usuario_id, dados_sp)
            st.success(f"SPED processado ({info_s}) — {qtd_r} registro(s) 1100/1500 atualizados.")
            st.rerun()

        st.divider()
        emp_reg_sel = st.selectbox(
            "Selecionar Empresa para Registro 1100/1500 (carrega valores anteriores)",
            options=["[Manual]"] + cnpjs_disponiveis,
            format_func=_fmt_emp_sel,
            key="sel_empresa_reg_1100_1500",
        )
        h_reg = historicos_emp.get(emp_reg_sel, {}) if emp_reg_sel != "[Manual]" else {}
        ult_r = h_reg.get("ultimo_reg") or {}

        with st.form("form_registro_1100_1500_manual"):
            r1, r2, r3, r4 = st.columns(4)
            trib_opts = ["PIS", "COFINS"]
            trib_def_idx = trib_opts.index(ult_r["tributo"]) if ult_r.get("tributo") in trib_opts else 0
            trib_m = r1.selectbox("Tributo", trib_opts, index=trib_def_idx)
            comp_m = r2.text_input("Competência (AAAA-MM)", value=comp_default, key="reg_comp_m")
            cnpj_m = r3.text_input(
                "CNPJ",
                value=formatar_cnpj_cpf(emp_reg_sel) if emp_reg_sel != "[Manual]" else "",
                placeholder="00.000.000/0001-00",
                key="reg_cnpj_m",
            )
            per_apu_m = r4.text_input(
                "Per. Apuração (MMAAAA)",
                value=ult_r.get("per_apu_cred", ""),
                placeholder="112026",
            )

            r5, r6, r7, r8 = st.columns(4)
            orig_m = r5.text_input("Origem Créd.", value=ult_r.get("orig_cred", "01"))
            cod_m = r6.text_input("Cód. Crédito", value=ult_r.get("cod_cred", "101"))
            vl_apu_m = r7.number_input(
                "Créd. Apurado (R$)",
                min_value=0.0,
                value=float(ult_r.get("vl_cred_apu", 0.0)),
                step=10.0,
                format="%.2f",
            )
            sld_fim_m = r8.number_input(
                "Saldo Final (R$)",
                min_value=0.0,
                value=float(ult_r.get("sld_cred_fim", 0.0)),
                step=10.0,
                format="%.2f",
            )

            r9, r10, r11 = st.columns(3)
            vl_ant_m = r9.number_input(
                "Créd. Anterior (R$)",
                min_value=0.0,
                value=float(ult_r.get("vl_cred_ant", 0.0)),
                step=10.0,
                format="%.2f",
            )
            vl_desc_m = r10.number_input(
                "Descontado EFD (R$)",
                min_value=0.0,
                value=float(ult_r.get("vl_cred_desc_efd", 0.0)),
                step=10.0,
                format="%.2f",
            )
            vl_dcomp_m = r11.number_input(
                "PER/DCOMP EFD (R$)",
                min_value=0.0,
                value=float(ult_r.get("vl_cred_dcomp_efd", 0.0)),
                step=10.0,
                format="%.2f",
            )

            if st.form_submit_button("Adicionar Registro 1100/1500"):
                cnpj_m_limpo = somente_digitos(cnpj_m)
                if len(cnpj_m_limpo) not in (11, 14):
                    st.error("Informe um CNPJ ou CPF válido.")
                else:
                    per_limpo = somente_digitos(per_apu_m)
                    if not per_limpo and re.match(r"^\d{4}-\d{2}$", (comp_m or "").strip()):
                        aa, mm = comp_m.strip().split("-")
                        per_limpo = f"{mm}{aa}"
                    db = SessionLocal()
                    try:
                        db.add(
                            RegistroCreditoSped1100_1500(
                                usuario_id=usuario_id,
                                cnpj=cnpj_m_limpo,
                                tributo=trib_m,
                                competencia=(comp_m or "").strip() or comp_default,
                                per_apu_cred=per_limpo,
                                orig_cred=(orig_m or "01").strip(),
                                cod_cred=(cod_m or "101").strip(),
                                vl_cred_apu=float(q2(to_decimal(vl_apu_m, ZERO))),
                                vl_cred_ant=float(q2(to_decimal(vl_ant_m, ZERO))),
                                vl_cred_disp=float(q2(to_decimal(vl_apu_m, ZERO) + to_decimal(vl_ant_m, ZERO))),
                                vl_cred_desc_efd=float(q2(to_decimal(vl_desc_m, ZERO))),
                                vl_cred_dcomp_efd=float(q2(to_decimal(vl_dcomp_m, ZERO))),
                                sld_cred_fim=float(q2(to_decimal(sld_fim_m, ZERO))),
                            )
                        )
                        db.commit()
                    finally:
                        db.close()

                    _sincronizar_empresa_no_banco(usuario_id=usuario_id, cnpj=cnpj_m_limpo)
                    st.success(f"Registro ({trib_m}) adicionado com sucesso!")
                    st.rerun()

    df_conc = _montar_dataframe_conciliacao_sped(controles, registros, docs_usuario)
    if not df_conc.empty:
        st.markdown("#### Conciliação SPED Contribuições × Documentos Fiscais (XML)")
        st.dataframe(df_conc, use_container_width=True, hide_index=True)

    if controles:
        st.markdown("#### Controle Mensal de Créditos (PIS / COFINS)")
        df_ctrl = pd.DataFrame(
            [
                {
                    "ID": c.id,
                    "Competência": c.competencia,
                    "CNPJ": formatar_cnpj_cpf(c.cnpj),
                    "Empresa": c.nome_empresa,
                    "Crédito PIS SPED": c.credito_pis_sped,
                    "Crédito COFINS SPED": c.credito_cofins_sped,
                    "Compensado/Utilizado": c.credito_utilizado_compensado,
                    "Saldo Ant. Manual": c.saldo_anterior_manual if c.usar_saldo_anterior_manual else 0.0,
                    "Observação": c.observacao,
                }
                for c in controles
            ]
        )
        edited_ctrl = st.data_editor(
            df_ctrl,
            use_container_width=True,
            hide_index=True,
            disabled=["ID", "CNPJ"],
            key="editor_controle_credito_aba5",
        )
        c_act1, c_act2 = st.columns([1.2, 1.8])
        with c_act1:
            if st.button("💾 Salvar Edições no Controle Mensal", key="btn_salvar_ctrl_aba5"):
                db = SessionLocal()
                try:
                    for _, row in edited_ctrl.iterrows():
                        item_c = (
                            db.query(ControleCreditoMensal)
                            .filter(
                                ControleCreditoMensal.id == int(row["ID"]),
                                ControleCreditoMensal.usuario_id == usuario_id,
                            )
                            .first()
                        )
                        if item_c:
                            item_c.competencia = str(row["Competência"] or "").strip()
                            item_c.nome_empresa = str(row["Empresa"] or "").strip()
                            item_c.credito_pis_sped = float(q2(to_decimal(row["Crédito PIS SPED"], ZERO)))
                            item_c.credito_cofins_sped = float(q2(to_decimal(row["Crédito COFINS SPED"], ZERO)))
                            item_c.credito_utilizado_compensado = float(q2(to_decimal(row["Compensado/Utilizado"], ZERO)))
                            item_c.observacao = str(row["Observação"] or "").strip()
                            item_c.atualizado_em = _utcnow()
                    db.commit()
                    st.success("Alterações no controle mensal salvas!")
                    st.rerun()
                finally:
                    db.close()

        with c_act2:
            opcoes_exc_c = {
                f"#{c.id} — {c.competencia} | {formatar_cnpj_cpf(c.cnpj)} ({c.nome_empresa or 's/nome'})": c.id
                for c in controles
            }
            sel_exc_c = st.selectbox("Excluir controle mensal", list(opcoes_exc_c.keys()), key="sel_exc_ctrl_aba5")
            if st.button("🗑️ Excluir Controle Selecionado", key="btn_exc_ctrl_aba5"):
                db = SessionLocal()
                try:
                    db.query(ControleCreditoMensal).filter(
                        ControleCreditoMensal.id == opcoes_exc_c[sel_exc_c],
                        ControleCreditoMensal.usuario_id == usuario_id,
                    ).delete(synchronize_session=False)
                    db.commit()
                    st.success("Controle mensal excluído!")
                    st.rerun()
                finally:
                    db.close()
    else:
        st.info("Nenhum controle mensal de crédito SPED carregado para esta competência.")

    if registros:
        st.markdown("#### Registros 1100 (PIS) e 1500 (COFINS)")
        df_regs = pd.DataFrame(
            [
                {
                    "ID": r.id,
                    "Tributo": r.tributo,
                    "Competência": r.competencia,
                    "CNPJ": formatar_cnpj_cpf(r.cnpj),
                    "Per. Apuração": r.per_apu_cred,
                    "Cód. Crédito": r.cod_cred,
                    "Créd. Apurado": r.vl_cred_apu,
                    "Créd. Anterior": r.vl_cred_ant,
                    "Créd. Disponível": r.vl_cred_disp,
                    "Descontado EFD": r.vl_cred_desc_efd,
                    "Saldo Final": r.sld_cred_fim,
                }
                for r in registros
            ]
        )
        st.dataframe(df_regs, use_container_width=True, hide_index=True)

        opcoes_exc_r = {
            f"#{r.id} — {r.tributo} | {r.competencia} | Cód. {r.cod_cred} (Saldo {fmt_brl(r.sld_cred_fim)})": r.id
            for r in registros
        }
        sel_exc_r = st.selectbox("Excluir registro 1100/1500", list(opcoes_exc_r.keys()), key="sel_exc_reg_aba5")
        if st.button("🗑️ Excluir Registro 1100/1500", key="btn_exc_reg_aba5"):
            db = SessionLocal()
            try:
                db.query(RegistroCreditoSped1100_1500).filter(
                    RegistroCreditoSped1100_1500.id == opcoes_exc_r[sel_exc_r],
                    RegistroCreditoSped1100_1500.usuario_id == usuario_id,
                ).delete(synchronize_session=False)
                db.commit()
                st.success("Registro 1100/1500 excluído!")
                st.rerun()
            finally:
                db.close()

    st.markdown("</div>", unsafe_allow_html=True)
# ==============================================================================
# ABA 6: REGRAS E EXPORTAÇÃO
# ==============================================================================
def _render_aba_regras_e_exportacao(usuario_id: int, filtros: Dict[str, Any]) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">📌 Regras Tributárias e Exportação (.xlsx)</div>', unsafe_allow_html=True)

    docs, itens, _ = _carregar_docs_e_itens_filtrados(usuario_id, filtros, apenas_divergentes=False)
    df_docs = pd.DataFrame(
        [
            {
                "NF": d.numero_nf,
                "Série": d.serie_nf,
                "Competência": d.competencia,
                "Emitente": d.nome_emitente,
                "CNPJ": formatar_cnpj_cpf(d.cnpj_emitente),
                "UF": d.uf_emitente,
                "Valor NF": d.valor_total_nf,
                "PIS XML": d.valor_pis,
                "COFINS XML": d.valor_cofins,
                "IBS UF XML": d.valor_ibs_uf,
                "IBS Mun XML": d.valor_ibs_mun,
                "CBS XML": d.valor_cbs,
                "IBS/CBS Esperado": d.valor_ibs_cbs_esperado,
                "Diferença": d.diferenca_ibs_cbs,
                "Status": d.status_auditoria,
                "Resumo": d.resumo_auditoria,
                "Chave": d.chave_acesso,
            }
            for d in docs
        ]
    )
    df_itens = pd.DataFrame(
        [
            {
                "Doc ID": it.documento_id,
                "Item": it.n_item,
                "Código": it.codigo_produto,
                "Descrição": it.descricao,
                "NCM": it.ncm,
                "CFOP": it.cfop,
                "Base Esperada": it.base_calculo_esperada,
                "CST PIS": it.cst_pis,
                "PIS XML": it.valor_pis_xml,
                "PIS Esp.": it.valor_pis_esperado,
                "CST COFINS": it.cst_cofins,
                "COFINS XML": it.valor_cofins_xml,
                "COFINS Esp.": it.valor_cofins_esperado,
                "IBS UF XML": it.valor_ibs_uf_xml,
                "IBS UF Esp.": it.valor_ibs_uf_esperado,
                "CBS XML": it.valor_cbs_xml,
                "CBS Esp.": it.valor_cbs_esperado,
                "Status": it.status_item,
                "Detalhe": it.detalhe_divergencia,
            }
            for it in itens
        ]
    )

    excel_bytes = gerar_excel_auditoria_bytes(df_docs, df_itens)
    st.download_button(
        label="📊 Exportar Auditoria Completa (.xlsx)",
        data=excel_bytes,
        file_name=f"gadfiscal_auditoria_{filtros['competencia']}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    st.divider()
    regras = _obter_regras_usuario(usuario_id)
    if regras:
        df_regras = pd.DataFrame(
            [
                {
                    "ID": r.id,
                    "Ativa": r.ativa,
                    "Prioridade": r.prioridade,
                    "Nome da Regra": r.nome_regra,
                    "CRT": r.crt_emitente,
                    "Regime": r.regime_tributario,
                    "CNPJ Emit.": r.cnpj_emitente,
                    "NCM Pref.": r.ncm_prefixo,
                    "CFOP": r.cfop,
                    "CST IBS/CBS": r.cst_ibscbs,
                    "cClassTrib": r.c_class_trib,
                    "IBS UF (%)": r.aliq_ibs_uf_esperada,
                    "IBS Mun (%)": r.aliq_ibs_mun_esperada,
                    "CBS (%)": r.aliq_cbs_esperada,
                    "PIS (%)": r.aliq_pis_esperada,
                    "COFINS (%)": r.aliq_cofins_esperada,
                }
                for r in regras
            ]
        )
        edited_df = st.data_editor(
            df_regras,
            use_container_width=True,
            hide_index=True,
            disabled=["ID"],
            key="editor_regras_app_py",
        )
        if st.button("💾 Salvar Alterações nas Regras", type="primary"):
            db = SessionLocal()
            try:
                for _, row in edited_df.iterrows():
                    reg_orm = (
                        db.query(RegraTributaria)
                        .filter(RegraTributaria.id == int(row["ID"]), RegraTributaria.usuario_id == usuario_id)
                        .first()
                    )
                    if reg_orm:
                        reg_orm.ativa = bool(row["Ativa"])
                        reg_orm.prioridade = int(row["Prioridade"])
                        reg_orm.nome_regra = str(row["Nome da Regra"])
                        reg_orm.crt_emitente = str(row["CRT"] or "")
                        reg_orm.regime_tributario = str(row["Regime"] or "")
                        reg_orm.cnpj_emitente = somente_digitos(row["CNPJ Emit."])
                        reg_orm.ncm_prefixo = somente_digitos(row["NCM Pref."])
                        reg_orm.cfop = somente_digitos(row["CFOP"])
                        reg_orm.cst_ibscbs = str(row["CST IBS/CBS"] or "")
                        reg_orm.c_class_trib = str(row["cClassTrib"] or "")
                        reg_orm.aliq_ibs_uf_esperada = float(row["IBS UF (%)"] or 0.0)
                        reg_orm.aliq_ibs_mun_esperada = float(row["IBS Mun (%)"] or 0.0)
                        reg_orm.aliq_cbs_esperada = float(row["CBS (%)"] or 0.0)
                        reg_orm.aliq_pis_esperada = float(row["PIS (%)"] or 0.0)
                        reg_orm.aliq_cofins_esperada = float(row["COFINS (%)"] or 0.0)
                db.commit()
                st.success("Regras atualizadas! Clique em 'Reauditar XMLs com Regras Atuais' na barra lateral.")
            finally:
                db.close()

    with st.expander("➕ Cadastrar Nova Regra Tributária"):
        with st.form("form_nova_regra_app_py"):
            c1, c2, c3, c4 = st.columns(4)
            nome_r = c1.text_input("Nome da Regra*", placeholder="Ex.: NCM Monofásico / Benefício IBS")
            prioridade_r = c2.number_input("Prioridade", min_value=1, max_value=999, value=10)
            crt_r = c3.selectbox("CRT Emitente", ["", "1", "2", "3"])
            regime_r = c4.selectbox("Regime", ["", "SIMPLES", "PRESUMIDO", "REAL"])

            c5, c6, c7, c8 = st.columns(4)
            cnpj_r = c5.text_input("CNPJ Emitente (opcional)")
            ncm_r = c6.text_input("Prefixo NCM (opcional)")
            cfop_r = c7.text_input("CFOP (opcional)")
            cst_ibs_r = c8.text_input("CST IBS/CBS (opcional)")

            c9, c10, c11, c12, c13 = st.columns(5)
            a_ibs_uf = c9.number_input("IBS UF (%)", min_value=0.0, value=0.10, step=0.01, format="%.4f")
            a_ibs_mun = c10.number_input("IBS Mun (%)", min_value=0.0, value=0.00, step=0.01, format="%.4f")
            a_cbs = c11.number_input("CBS (%)", min_value=0.0, value=0.90, step=0.01, format="%.4f")
            a_pis = c12.number_input("PIS (%)", min_value=0.0, value=1.65, step=0.01, format="%.4f")
            a_cof = c13.number_input("COFINS (%)", min_value=0.0, value=7.60, step=0.01, format="%.4f")

            if st.form_submit_button("Adicionar Regra", type="primary"):
                if not nome_r.strip():
                    st.error("Informe o nome da regra.")
                else:
                    db = SessionLocal()
                    try:
                        db.add(
                            RegraTributaria(
                                usuario_id=usuario_id,
                                nome_regra=nome_r.strip(),
                                ativa=True,
                                prioridade=int(prioridade_r),
                                crt_emitente=crt_r,
                                regime_tributario=regime_r,
                                cnpj_emitente=somente_digitos(cnpj_r),
                                ncm_prefixo=somente_digitos(ncm_r),
                                cfop=somente_digitos(cfop_r),
                                cst_ibscbs=cst_ibs_r.strip(),
                                aliq_ibs_uf_esperada=float(a_ibs_uf),
                                aliq_ibs_mun_esperada=float(a_ibs_mun),
                                aliq_cbs_esperada=float(a_cbs),
                                aliq_pis_esperada=float(a_pis),
                                aliq_cofins_esperada=float(a_cof),
                            )
                        )
                        db.commit()
                        st.success("Regra cadastrada com sucesso!")
                        st.rerun()
                    finally:
                        db.close()

    st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# ABA 7: IMPORTAR XMLs / ZIP / SPED
# ==============================================================================
def _render_aba_importacao(usuario_id: int, competencia_alvo: str) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">📂 Importar XMLs / ZIP / SPED Contribuições</div>', unsafe_allow_html=True)

    col_xml, col_sped = st.columns(2)

    with col_xml:
        with st.container(border=True):
            st.markdown("#### 1. Documentos Fiscais (NF-e / NFC-e)")
            st.markdown("Aceita múltiplos arquivos **`.xml`** ou pacotes compactados **`.zip`** (incluindo subpastas).")
            arquivos_xml = st.file_uploader(
                "Selecione XMLs ou ZIPs de NF-e/NFC-e",
                type=["xml", "zip"],
                accept_multiple_files=True,
                key="uploader_xml_app_py",
            )
            c1, c2 = st.columns(2)
            with c1:
                sobrescrever = st.checkbox("Atualizar chaves já importadas", value=True, key="chk_sobrescrever_xml")
            with c2:
                bloquear_comp_diff = st.checkbox(
                    "Bloquear competência divergente",
                    value=False,
                    disabled=(competencia_alvo == "TODAS"),
                    key="chk_bloquear_comp",
                )

            if st.button(
                "🚀 Importar e Auditar XMLs",
                type="primary",
                use_container_width=True,
                disabled=not arquivos_xml,
            ):
                regras = _obter_regras_usuario(usuario_id)
                with OverlayXML("Extraindo arquivos...", "Lendo XMLs e pacotes ZIP selecionados...") as ov:
                    xmls_brutos, avisos = extrair_xmls_de_uploads(arquivos_xml)
                    if not xmls_brutos:
                        st.warning("Nenhum arquivo .xml válido foi encontrado nos arquivos enviados.")
                    else:
                        docs_parseados: List[Dict[str, Any]] = []
                        total_x = len(xmls_brutos)
                        for idx, (nome_x, bytes_x) in enumerate(xmls_brutos, start=1):
                            if idx == 1 or idx % 10 == 0 or idx == total_x:
                                ov.atualizar(
                                    titulo=f"Auditando XML {idx} de {total_x}...",
                                    detalhe=f"Validando regras IBS/CBS e PIS/COFINS: {nome_x[:60]}",
                                    progresso=0.15 + 0.70 * (idx / total_x),
                                )
                            parsed = _parsear_xml_nfe_bytes(bytes_x, regras)
                            if parsed:
                                docs_parseados.append(parsed)
                            else:
                                avisos.append(f"XML ignorado (não é NF-e/NFC-e válida): {nome_x}")

                        ok_comp, alertas_comp, _ = validar_competencia_lote(docs_parseados, competencia_alvo)
                        if not ok_comp and bloquear_comp_diff:
                            for al in alertas_comp:
                                st.error(al)
                        elif docs_parseados:
                            ov.atualizar("Gravando no banco de dados...", "Persistindo notas e itens auditados...", 0.92)
                            nome_lote = (
                                arquivos_xml[0].name
                                if len(arquivos_xml) == 1
                                else f"Lote ({len(arquivos_xml)} arquivos / {len(docs_parseados)} NF-e)"
                            )
                            res = persistir_lote_xmls(
                                usuario_id=usuario_id,
                                nome_lote=nome_lote,
                                competencia_alvo=competencia_alvo,
                                docs_parseados=docs_parseados,
                                total_arquivos_xml=total_x,
                                sobrescrever_chaves=sobrescrever,
                            )
                            st.success(
                                f"Importação concluída! Inseridas: **{res['inseridos']}** | "
                                f"Atualizadas: **{res['atualizados']}** | Ignoradas: **{res['ignorados']}**."
                            )
                            for al in alertas_comp:
                                st.warning(al)
                        for av in avisos[:5]:
                            st.info(av)

    with col_sped:
        with st.container(border=True):
            st.markdown("#### 2. EFD Contribuições (SPED PIS/COFINS)")
            st.markdown("Importe o arquivo **`.txt`** do SPED Contribuições para carregar créditos (M100/M500 e 1100/1500).")
            arquivo_sped = st.file_uploader(
                "Selecione o arquivo SPED Contribuições (.txt)",
                type=["txt"],
                accept_multiple_files=False,
                key="uploader_sped_app_py",
            )
            if st.button(
                "📑 Importar Créditos do SPED",
                type="primary",
                use_container_width=True,
                disabled=(arquivo_sped is None),
            ):
                dados_sped = _parsear_sped_contribuicoes_bytes(arquivo_sped.getvalue())
                qtd_regs, info_sped = salvar_sped_contribuicoes_usuario(usuario_id, dados_sped)
                st.success(
                    f"SPED importado ({info_sped})! Registros 1100/1500: **{qtd_regs}** | "
                    f"Crédito PIS M100: **{fmt_brl(dados_sped['credito_pis_m100'])}** | "
                    f"Crédito COFINS M500: **{fmt_brl(dados_sped['credito_cofins_m500'])}**."
                )

    st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# ABA 8: EXCLUIR IMPORTADOS (LOTES / DOCUMENTOS / CRÉDITOS SPED)
# ==============================================================================
def _render_aba_excluir_importados(usuario_id: int, competencia_filtro: str) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">🗑️ Excluir Importados (Lotes, Documentos e Créditos SPED)</div>', unsafe_allow_html=True)

    db = SessionLocal()
    try:
        lotes = (
            db.query(LoteImportacao)
            .filter(LoteImportacao.usuario_id == usuario_id)
            .order_by(LoteImportacao.criado_em.desc(), LoteImportacao.id.desc())
            .all()
        )
        q_docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id)
        if competencia_filtro != "TODAS":
            q_docs = q_docs.filter(DocumentoFiscal.competencia == competencia_filtro)
        docs = q_docs.order_by(DocumentoFiscal.id.desc()).all()
    finally:
        db.close()

    st.markdown("#### Lotes de Importação")
    if lotes:
        df_lotes = pd.DataFrame(
            [
                {
                    "ID Lote": l.id,
                    "Arquivo / Lote": l.nome_arquivo,
                    "Competência Alvo": l.competencia_alvo or "TODAS",
                    "Documentos": l.total_documentos,
                    "Itens": l.total_itens,
                    "Divergências": l.total_divergencias,
                    "Valor Total NF": l.valor_total_nf,
                    "Data": l.criado_em.strftime("%d/%m/%Y %H:%M") if l.criado_em else "",
                }
                for l in lotes
            ]
        )
        st.dataframe(df_lotes, use_container_width=True, hide_index=True)

        mapa_lotes = {f"Lote #{l.id} — {l.nome_arquivo} ({l.total_documentos} notas)": l.id for l in lotes}
        lote_escolhido = st.selectbox("Selecione um lote para excluir (e suas notas vinculadas)", list(mapa_lotes.keys()))
        if st.button("🗑️ Excluir Lote Selecionado", type="primary"):
            lote_id_del = mapa_lotes[lote_escolhido]
            db = SessionLocal()
            try:
                docs_lote = db.query(DocumentoFiscal).filter(
                    DocumentoFiscal.usuario_id == usuario_id,
                    DocumentoFiscal.lote_id == lote_id_del,
                ).all()
                ids_d = [x.id for x in docs_lote]
                if ids_d:
                    db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(ids_d)).delete(synchronize_session=False)
                db.query(DocumentoFiscal).filter(
                    DocumentoFiscal.usuario_id == usuario_id,
                    DocumentoFiscal.lote_id == lote_id_del,
                ).delete(synchronize_session=False)
                db.query(LoteImportacao).filter(
                    LoteImportacao.usuario_id == usuario_id,
                    LoteImportacao.id == lote_id_del,
                ).delete(synchronize_session=False)
                db.commit()
                st.success("Lote e documentos vinculados excluídos com sucesso!")
                st.rerun()
            finally:
                db.close()
    else:
        st.info("Nenhum lote de importação encontrado.")

    st.divider()
    st.markdown("#### Exclusão em Massa / Por Competência")
    c_del1, c_del2 = st.columns(2)
    with c_del1:
        rotulo_comp = "TODAS as competências" if competencia_filtro == "TODAS" else f"competência {competencia_filtro}"
        confirm_comp = st.checkbox(f"Confirmo excluir documentos fiscais de {rotulo_comp}", key="chk_del_comp")
        if st.button(f"Excluir Documentos ({rotulo_comp})", disabled=not confirm_comp):
            db = SessionLocal()
            try:
                q_d = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id)
                if competencia_filtro != "TODAS":
                    q_d = q_d.filter(DocumentoFiscal.competencia == competencia_filtro)
                ids_del = [x.id for x in q_d.all()]
                if ids_del:
                    db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(ids_del)).delete(synchronize_session=False)
                q_d.delete(synchronize_session=False)
                db.commit()
                st.success(f"Documentos de {rotulo_comp} excluídos!")
                st.rerun()
            finally:
                db.close()

    with c_del2:
        confirm_all = st.checkbox("Confirmo limpar TODOS os meus dados importados (Notas, Itens, Lotes e SPED)", key="chk_del_tudo")
        if st.button("🧹 Limpar Todos os Meus Dados Importados", disabled=not confirm_all):
            db = SessionLocal()
            try:
                db.query(ItemFiscal).filter(ItemFiscal.usuario_id == usuario_id).delete(synchronize_session=False)
                db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id).delete(synchronize_session=False)
                db.query(LoteImportacao).filter(LoteImportacao.usuario_id == usuario_id).delete(synchronize_session=False)
                db.query(RegistroCreditoSped1100_1500).filter(RegistroCreditoSped1100_1500.usuario_id == usuario_id).delete(synchronize_session=False)
                db.query(ControleCreditoMensal).filter(ControleCreditoMensal.usuario_id == usuario_id).delete(synchronize_session=False)
                db.commit()
                st.success("Todos os dados importados do usuário foram removidos!")
                st.rerun()
            finally:
                db.close()

    st.markdown("</div>", unsafe_allow_html=True)


# ==============================================================================
# PONTO DE ENTRADA PRINCIPAL DA APLICAÇÃO
# ==============================================================================
def main() -> None:
    if "usuario_id" not in st.session_state:
        _render_login_view()
        return

    usuario_id = int(st.session_state["usuario_id"])
    usuario_nome = st.session_state.get("usuario_nome", "Auditor")
    filtros = _render_sidebar_configuracao(usuario_id)

    docs, _, _ = _carregar_docs_e_itens_filtrados(usuario_id, filtros, apenas_divergentes=False)
    total_docs = len(docs)
    total_v_nf = sum(to_decimal(d.valor_total_nf, ZERO) for d in docs)
    total_ibs_cbs_xml = sum(
        to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)
        for d in docs
    )
    total_ibs_cbs_esp = sum(to_decimal(d.valor_ibs_cbs_esperado, ZERO) for d in docs)
    qtd_div = sum(1 for d in docs if d.status_auditoria == StatusComparacao.DIVERGENTE)

    st.markdown(
        f"""
        <div class="gadfiscal-banner" style="margin-bottom: 0.9rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">GADFISCAL • APP.PY MONOLÍTICO</span>
                <span class="gadfiscal-pill-amber">IBS / CBS / PIS / COFINS</span>
                <span class="gadfiscal-pill-dark">COMPETÊNCIA: {_html.escape(filtros['competencia'])}</span>
            </div>
            <h1 class="gadfiscal-title">Painel de Auditoria Fiscal</h1>
            <p class="gadfiscal-meta">Operador: <strong>{_html.escape(usuario_nome)}</strong> • Todas as visões fiscais, importação XML/ZIP/SPED e conciliação unificadas.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    k1, k2, k3, k4, k5 = st.columns(5)
    with k1:
        st.markdown(
            f'<div class="kpi-card kpi-top-blue"><div class="kpi-label">📄 Documentos Auditados</div>'
            f'<div class="kpi-value-blue">{total_docs}</div></div>',
            unsafe_allow_html=True,
        )
    with k2:
        st.markdown(
            f'<div class="kpi-card kpi-top-purple"><div class="kpi-label">💰 Valor Total NF-e</div>'
            f'<div class="kpi-value-purple">{fmt_brl(total_v_nf)}</div></div>',
            unsafe_allow_html=True,
        )
    with k3:
        st.markdown(
            f'<div class="kpi-card kpi-top-green"><div class="kpi-label">🏛️ IBS + CBS (XML)</div>'
            f'<div class="kpi-value-green">{fmt_brl(total_ibs_cbs_xml)}</div></div>',
            unsafe_allow_html=True,
        )
    with k4:
        st.markdown(
            f'<div class="kpi-card kpi-top-amber"><div class="kpi-label">📐 IBS + CBS (Esperado)</div>'
            f'<div class="kpi-value-amber">{fmt_brl(total_ibs_cbs_esp)}</div></div>',
            unsafe_allow_html=True,
        )
    with k5:
        st.markdown(
            f'<div class="kpi-card kpi-top-red"><div class="kpi-label">⚠️ Notas Divergentes</div>'
            f'<div class="kpi-value-red">{qtd_div}</div></div>',
            unsafe_allow_html=True,
        )

    st.markdown("<br>", unsafe_allow_html=True)

    tabs = st.tabs(
        [
            "⚠️ Divergências Reais",
            "📊 Cruzamento Contábil (CNPJ/Período)",
            "📋 Itens (PIS/COFINS/IBS/CBS)",
            "🗺️ Totais por UF",
            "💳 Créditos PIS/COFINS (XML x SPED)",
            "📌 Regras e Exportação",
            "📂 Importar XMLs",
            "🗑️ Excluir Importados",
        ]
    )

    with tabs[0]:
        _render_aba_divergencias_reais(usuario_id, filtros)
    with tabs[1]:
        _render_aba_cruzamento_contabil(usuario_id, filtros)
    with tabs[2]:
        _render_aba_itens_tributos(usuario_id, filtros)
    with tabs[3]:
        _render_aba_totais_uf(usuario_id, filtros)
    with tabs[4]:
        _render_aba_creditos_sped(usuario_id, filtros["competencia"])
    with tabs[5]:
        _render_aba_regras_e_exportacao(usuario_id, filtros)
    with tabs[6]:
        _render_aba_importacao(usuario_id, filtros["competencia"])
    with tabs[7]:
        _render_aba_excluir_importados(usuario_id, filtros["competencia"])


if __name__ == "__main__":
    main()
