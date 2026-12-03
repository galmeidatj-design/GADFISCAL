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

    .top-utility-pill {
        background: #ffffff;
        border: 1px solid #cbd5e1;
        border-radius: 8px;
        padding: 0.45rem 0.75rem;
        font-size: 0.82rem;
        font-weight: 600;
        color: #1e293b;
        display: flex;
        align-items: center;
        gap: 0.4rem;
    }
    .top-utility-hint {
        font-size: 0.78rem;
        color: #334155;
        padding-top: 0.45rem;
    }

    .gadfiscal-banner {
        background: linear-gradient(120deg, #061326 0%, #0b2545 55%, #0c4a6e 100%);
        color: #f8fafc;
        padding: 1.35rem 1.75rem;
        border-radius: 14px;
        box-shadow: 0 10px 24px -6px rgba(6, 19, 38, 0.28);
        border: 1px solid rgba(255, 255, 255, 0.08);
    }
    .gadfiscal-pills-row {
        display: flex;
        flex-wrap: wrap;
        gap: 0.5rem;
        margin-bottom: 0.85rem;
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
        font-size: 1.85rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        margin: 0 0 0.45rem 0;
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
        gap: 0.25rem;
        border-bottom: 1px solid #e2e8f0;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px 8px 0 0;
        padding: 0.5rem 0.85rem;
        font-weight: 600;
        font-size: 0.84rem;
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
