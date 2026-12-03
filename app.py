import base64
import io
import json
import os
import re
import zipfile
import hashlib
from urllib.parse import quote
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

CSTS_CREDITO_PIS_COFINS = {"50", "51", "52", "53", "54", "55", "56", "60", "61", "62", "63", "64", "65", "66", "67"}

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

# ==============================================================================
# OVERLAY BLOQUEANTE DE TELA CHEIA PARA IMPORTAÇÃO E VALIDAÇÃO DE XMLs
# ==============================================================================
def _render_xml_blocking_overlay(titulo: str, detalhe: str, progresso: Optional[float] = None) -> None:
    import html as _html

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
    criado_em = Column(DateTime, default=datetime.utcnow)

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


class ControleCreditoMensal(Base):
    """Armazena mês a mês o controle de créditos PIS/COFINS no SPED por competência e CNPJ."""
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
    atualizado_em = Column(DateTime, default=datetime.utcnow)

    usuario = relationship("Usuario", back_populates="controle_creditos")


class RegistroCreditoSped1100_1500(Base):
    """Armazena linhas encadeadas por período de origem (PER_APU_CRED) e código (COD_CRED) para registros 1100 e 1500."""
    __tablename__ = "registros_credito_sped_1100_1500"

    id = Column(Integer, primary_key=True, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    cnpj = Column(String(20), nullable=False, index=True)
    tributo = Column(String(10), nullable=False, index=True)  # PIS ou COFINS
    competencia = Column(String(7), nullable=False, index=True)  # AAAA-MM
    per_apu_cred = Column(String(6), nullable=False)  # MMAAAA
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
    atualizado_em = Column(DateTime, default=datetime.utcnow)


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
                for ddl in [
                    "ALTER TABLE regras_tributarias ADD COLUMN crt_emitente VARCHAR(10) DEFAULT ''",
                    "ALTER TABLE regras_tributarias ADD COLUMN regime_tributario VARCHAR(20) DEFAULT ''",
                    "ALTER TABLE regras_tributarias ADD COLUMN cnpj_emitente VARCHAR(20) DEFAULT ''",
                    "ALTER TABLE regras_tributarias ADD COLUMN cst_pis VARCHAR(10) DEFAULT ''",
                    "ALTER TABLE regras_tributarias ADD COLUMN cst_cofins VARCHAR(10) DEFAULT ''",
                ]:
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
                    nome_regra="Simples Nacional (CRT 1/2 - Sem Destaque IBS/CBS em 2026)",
                    ativa=True,
                    prioridade=5,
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
                    nome_regra="Devoluções de Mercadoria (CFOP 5202)",
                    ativa=True,
                    prioridade=8,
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
    ativas.sort(key=lambda r: (r.prioridade or 100, r.id or 0))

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
# CONTROLE MENSAL DE CRÉDITOS PIS / COFINS (XML x SPED)
# ==============================================================================
def salvar_controle_credito_mensal(
    usuario_id: int,
    competencia: str,
    cnpj: str,
    nome_empresa: str,
    credito_pis_sped: float,
    credito_cofins_sped: float,
    credito_utilizado_compensado: float,
    usar_saldo_anterior_manual: bool = False,
    saldo_anterior_manual: float = 0.0,
    observacao: str = "",
) -> Tuple[bool, str]:
    comp_limpa = (competencia or "").strip()
    if not re.match(r"^\d{4}-\d{2}$", comp_limpa):
        return False, "Informe a competência no formato AAAA-MM (ex.: 2026-10)."
    cnpj_limpo = somente_digitos(cnpj)
    if not cnpj_limpo:
        return False, "Informe o CNPJ da empresa."

    db = SessionLocal()
    try:
        reg = (
            db.query(ControleCreditoMensal)
            .filter(
                ControleCreditoMensal.usuario_id == usuario_id,
                ControleCreditoMensal.competencia == comp_limpa,
                ControleCreditoMensal.cnpj == cnpj_limpo,
            )
            .first()
        )
        if not reg:
            reg = ControleCreditoMensal(
                usuario_id=usuario_id,
                competencia=comp_limpa,
                cnpj=cnpj_limpo,
            )
            db.add(reg)

        reg.nome_empresa = (nome_empresa or "").strip()
        reg.credito_pis_sped = float(q2(to_decimal(credito_pis_sped, ZERO)))
        reg.credito_cofins_sped = float(q2(to_decimal(credito_cofins_sped, ZERO)))
        reg.credito_utilizado_compensado = float(q2(to_decimal(credito_utilizado_compensado, ZERO)))
        reg.usar_saldo_anterior_manual = bool(usar_saldo_anterior_manual)
        reg.saldo_anterior_manual = float(q2(to_decimal(saldo_anterior_manual, ZERO)))
        reg.observacao = (observacao or "").strip()
        reg.atualizado_em = datetime.utcnow()
        db.commit()
        return True, f"Controle de créditos PIS/COFINS salvo para {cnpj_limpo} na competência {comp_limpa}."
    finally:
        db.close()


def carregar_controles_credito_usuario(usuario_id: int) -> List[ControleCreditoMensal]:
    db = SessionLocal()
    try:
        return (
            db.query(ControleCreditoMensal)
            .filter(ControleCreditoMensal.usuario_id == usuario_id)
            .order_by(ControleCreditoMensal.cnpj.asc(), ControleCreditoMensal.competencia.asc())
            .all()
        )
    finally:
        db.close()


def _comp_iso_para_mmaaaa(comp_iso: str) -> str:
    s = (comp_iso or "").strip()
    m = re.match(r"^(\d{4})-(\d{2})$", s)
    if m:
        return f"{m.group(2)}{m.group(1)}"
    dig = somente_digitos(s)
    if len(dig) == 6:
        # Se vier AAAAMM, converte para MMAAAA
        if int(dig[:4]) >= 1990 and int(dig[:4]) <= 2099 and 1 <= int(dig[4:]) <= 12:
            return f"{dig[4:]}{dig[:4]}"
        return dig
    return "012026"


def _fmt_sped_val(val: Any) -> str:
    d = q2(to_decimal(val, ZERO))
    return f"{d:.2f}".replace(".", ",")


def carregar_saldos_anteriores_1100_1500(
    usuario_id: int,
    cnpj: str,
    tributo: str,
    competencia_iso: str,
) -> pd.DataFrame:
    cnpj_limpo = somente_digitos(cnpj)
    trib_u = (tributo or "PIS").strip().upper()
    comp_l = (competencia_iso or "").strip()
    db = SessionLocal()
    try:
        rows = (
            db.query(RegistroCreditoSped1100_1500)
            .filter(
                RegistroCreditoSped1100_1500.usuario_id == usuario_id,
                RegistroCreditoSped1100_1500.cnpj == cnpj_limpo,
                RegistroCreditoSped1100_1500.tributo == trib_u,
                RegistroCreditoSped1100_1500.competencia < comp_l,
            )
            .order_by(RegistroCreditoSped1100_1500.competencia.asc(), RegistroCreditoSped1100_1500.id.asc())
            .all()
        )
        if not rows:
            return pd.DataFrame(columns=["competencia", "per_apu_cred", "orig_cred", "cod_cred", "sld_cred_fim"])
        por_chave: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
        for r in rows:
            chave = (str(r.per_apu_cred or ""), str(r.orig_cred or "01"), str(r.cod_cred or "101"))
            por_chave[chave] = {
                "competencia": r.competencia,
                "per_apu_cred": chave[0],
                "orig_cred": chave[1],
                "cod_cred": chave[2],
                "sld_cred_fim": float(q2(to_decimal(r.sld_cred_fim, ZERO))),
            }
        return pd.DataFrame(list(por_chave.values()))
    finally:
        db.close()


def salvar_registros_1100_1500_db(
    usuario_id: int,
    cnpj: str,
    tributo: str,
    competencia_iso: str,
    df_encadeado: pd.DataFrame,
) -> None:
    cnpj_limpo = somente_digitos(cnpj)
    trib_u = (tributo or "PIS").strip().upper()
    comp_l = (competencia_iso or "").strip()
    db = SessionLocal()
    try:
        db.query(RegistroCreditoSped1100_1500).filter(
            RegistroCreditoSped1100_1500.usuario_id == usuario_id,
            RegistroCreditoSped1100_1500.cnpj == cnpj_limpo,
            RegistroCreditoSped1100_1500.tributo == trib_u,
            RegistroCreditoSped1100_1500.competencia == comp_l,
        ).delete()

        if df_encadeado is not None and not df_encadeado.empty:
            for _, r in df_encadeado.iterrows():
                db.add(
                    RegistroCreditoSped1100_1500(
                        usuario_id=usuario_id,
                        cnpj=cnpj_limpo,
                        tributo=trib_u,
                        competencia=comp_l,
                        per_apu_cred=str(r.get("per_apu_cred", "")),
                        orig_cred=str(r.get("orig_cred", "01")),
                        cod_cred=str(r.get("cod_cred", "101")),
                        vl_cred_apu=float(q2(to_decimal(r.get("vl_cred_apu", 0.0), ZERO))),
                        vl_cred_ant=float(q2(to_decimal(r.get("vl_cred_ant", 0.0), ZERO))),
                        vl_cred_disp=float(q2(to_decimal(r.get("vl_cred_disp", 0.0), ZERO))),
                        vl_cred_desc_pa_ant=float(q2(to_decimal(r.get("vl_cred_desc_pa_ant", 0.0), ZERO))),
                        vl_cred_desc_efd=float(q2(to_decimal(r.get("vl_cred_desc_efd", 0.0), ZERO))),
                        vl_cred_per_efd=float(q2(to_decimal(r.get("vl_cred_per_efd", 0.0), ZERO))),
                        vl_cred_dcomp_efd=float(q2(to_decimal(r.get("vl_cred_dcomp_efd", 0.0), ZERO))),
                        sld_cred_fim=float(q2(to_decimal(r.get("sld_cred_fim", 0.0), ZERO))),
                    )
                )
        db.commit()
    finally:
        db.close()


def calcular_encadeamento_fifo_1100_1500(
    df_saldos_anteriores: pd.DataFrame,
    credito_apurado_mes: Decimal,
    debito_a_abater: Decimal,
    competencia_iso: str,
    orig_cred: str = "01",
    cod_cred: str = "101",
    saldo_anterior_manual: Optional[Decimal] = None,
) -> Tuple[pd.DataFrame, Decimal]:
    comp_mmaaaa = _comp_iso_para_mmaaaa(competencia_iso)
    itens_fifo: List[Dict[str, Any]] = []

    if saldo_anterior_manual is not None:
        sld_man = q2(to_decimal(saldo_anterior_manual, ZERO))
        if sld_man > ZERO:
            itens_fifo.append({
                "per_apu_cred": comp_mmaaaa,
                "orig_cred": (orig_cred or "01").strip(),
                "cod_cred": (cod_cred or "101").strip(),
                "vl_cred_apu": ZERO,
                "vl_cred_ant": sld_man,
                "vl_cred_disp": sld_man,
                "eh_mes_atual": False,
            })
    elif df_saldos_anteriores is not None and not df_saldos_anteriores.empty:
        df_ant = df_saldos_anteriores.copy()
        df_ant["sld_num"] = df_ant["sld_cred_fim"].apply(lambda x: q2(to_decimal(x, ZERO)))
        df_ant = df_ant[df_ant["sld_num"] > ZERO].sort_values("per_apu_cred")
        for _, row in df_ant.iterrows():
            sld = q2(to_decimal(row["sld_cred_fim"], ZERO))
            itens_fifo.append({
                "per_apu_cred": str(row["per_apu_cred"]),
                "orig_cred": str(row.get("orig_cred") or orig_cred or "01"),
                "cod_cred": str(row.get("cod_cred") or cod_cred or "101"),
                "vl_cred_apu": ZERO,
                "vl_cred_ant": sld,
                "vl_cred_disp": sld,
                "eh_mes_atual": False,
            })

    apu_mes = q2(to_decimal(credito_apurado_mes, ZERO))
    if apu_mes > ZERO:
        itens_fifo.append({
            "per_apu_cred": comp_mmaaaa,
            "orig_cred": (orig_cred or "01").strip(),
            "cod_cred": (cod_cred or "101").strip(),
            "vl_cred_apu": apu_mes,
            "vl_cred_ant": ZERO,
            "vl_cred_disp": apu_mes,
            "eh_mes_atual": True,
        })

    deb_rest = q2(to_decimal(debito_a_abater, ZERO))
    linhas_out: List[Dict[str, Any]] = []

    for it in itens_fifo:
        disp = q2(to_decimal(it["vl_cred_disp"], ZERO))
        util = min(disp, deb_rest) if deb_rest > ZERO else ZERO
        util = q2(util)
        deb_rest = q2(deb_rest - util)
        sld_fim = q2(disp - util)

        linhas_out.append({
            "per_apu_cred": it["per_apu_cred"],
            "orig_cred": it["orig_cred"],
            "cod_cred": it["cod_cred"],
            "vl_cred_apu": float(q2(to_decimal(it["vl_cred_apu"], ZERO))),
            "vl_cred_ant": float(q2(to_decimal(it["vl_cred_ant"], ZERO))),
            "vl_cred_disp": float(disp),
            "vl_cred_desc_pa_ant": float(ZERO if it["eh_mes_atual"] else util),
            "vl_cred_desc_efd": float(util if it["eh_mes_atual"] else ZERO),
            "vl_cred_per_efd": 0.0,
            "vl_cred_dcomp_efd": 0.0,
            "sld_cred_fim": float(sld_fim),
        })

    cols = [
        "per_apu_cred", "orig_cred", "cod_cred",
        "vl_cred_apu", "vl_cred_ant", "vl_cred_disp",
        "vl_cred_desc_pa_ant", "vl_cred_desc_efd",
        "vl_cred_per_efd", "vl_cred_dcomp_efd", "sld_cred_fim",
    ]
    return pd.DataFrame(linhas_out, columns=cols), deb_rest


def gerar_linhas_registro_1100_1500(df_encadeado: pd.DataFrame, tributo: str) -> str:
    if df_encadeado is None or df_encadeado.empty:
        return ""
    reg_cod = "1100" if (tributo or "").strip().upper() == "PIS" else "1500"
    linhas_txt: List[str] = []

    for _, r in df_encadeado.iterrows():
        disp = q2(to_decimal(r.get("vl_cred_disp", 0.0), ZERO))
        sld_fim = q2(to_decimal(r.get("sld_cred_fim", 0.0), ZERO))
        if disp <= ZERO and sld_fim <= ZERO:
            continue

        campos = [
            "",
            reg_cod,
            str(r.get("per_apu_cred", "")),
            str(r.get("orig_cred", "01")),
            "",
            str(r.get("cod_cred", "101")),
            _fmt_sped_val(r.get("vl_cred_apu", 0.0)),
            "0,00",
            _fmt_sped_val(disp),
            _fmt_sped_val(r.get("vl_cred_desc_pa_ant", 0.0)),
            "0,00",
            "0,00",
            _fmt_sped_val(sld_fim),
            _fmt_sped_val(r.get("vl_cred_desc_efd", 0.0)),
            _fmt_sped_val(r.get("vl_cred_per_efd", 0.0)),
            _fmt_sped_val(r.get("vl_cred_dcomp_efd", 0.0)),
            "0,00",
            "0,00",
            _fmt_sped_val(sld_fim),
            "",
        ]
        linhas_txt.append("|".join(campos))

    return "\n".join(linhas_txt)


def injetar_registros_1100_1500_no_sped(conteudo_sped: str, linhas_1100: str, linhas_1500: str) -> str:
    linhas = [l.strip() for l in (conteudo_sped or "").splitlines() if l.strip()]
    novos_1100 = [l.strip() for l in (linhas_1100 or "").splitlines() if l.strip()]
    novos_1500 = [l.strip() for l in (linhas_1500 or "").splitlines() if l.strip()]

    linhas_sem_antigos = [
        l for l in linhas
        if not l.startswith("|1100|") and not l.startswith("|1500|")
    ]

    novas_linhas: List[str] = []
    tem_bloco_1 = any(l.startswith("|1001|") for l in linhas_sem_antigos)

    for linha in linhas_sem_antigos:
        if linha.startswith("|1001|"):
            if novos_1100 or novos_1500:
                novas_linhas.append("|1001|0|")
            else:
                novas_linhas.append(linha)
            novas_linhas.extend(novos_1100)
            novas_linhas.extend(novos_1500)
        else:
            novas_linhas.append(linha)

    if not tem_bloco_1 and (novos_1100 or novos_1500):
        temp_bloco: List[str] = []
        inserido = False
        for l in novas_linhas:
            if not inserido and l.startswith("|9001|"):
                temp_bloco.append("|1001|0|")
                temp_bloco.extend(novos_1100)
                temp_bloco.extend(novos_1500)
                qtd_b1 = 1 + len(novos_1100) + len(novos_1500) + 1
                temp_bloco.append(f"|1990|{qtd_b1}|")
                inserido = True
            temp_bloco.append(l)
        novas_linhas = temp_bloco

    qtd_bloco_1 = (
        sum(
            1
            for l in novas_linhas
            if len(l.split("|")) > 2 and l.split("|")[1].startswith("1") and l.split("|")[1] != "1990"
        )
        + 1
    )
    novas_linhas = [
        f"|1990|{qtd_bloco_1}|" if l.startswith("|1990|") else l
        for l in novas_linhas
    ]

    sem_9900_cred = [
        l for l in novas_linhas
        if not l.startswith("|9900|1100|") and not l.startswith("|9900|1500|")
    ]
    final_linhas: List[str] = []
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


def construir_conciliacao_creditos_mensal(
    usuario_id: int,
    df_docs: pd.DataFrame,
    df_itens: pd.DataFrame,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Gera:
    1. df_resumo_mensal: controle mês a mês (competência a competência) por CNPJ/Empresa
       encadeando Saldo Anterior -> Crédito XML -> Crédito SPED -> Divergência -> Utilizado -> Saldo Final.
    2. df_itens_credito: detalhamento de itens/notas com crédito potencial/XML e diagnóstico frente ao SPED.
    """
    controles_db = carregar_controles_credito_usuario(usuario_id)
    mapa_ctrl: Dict[Tuple[str, str], ControleCreditoMensal] = {
        (somente_digitos(c.cnpj), (c.competencia or "").strip()): c for c in controles_db
    }

    # Agrupa créditos dos XMLs por (cnpj_emitente, competencia) e também por (cnpj_destinatario, competencia)
    # Em auditoria de entradas/compras ou emissão: usamos cnpj_emitente como chave padrão da operação no XML
    xml_agrup: Dict[Tuple[str, str], Dict[str, Any]] = {}

    if df_docs is not None and not df_docs.empty:
        for row in df_docs.itertuples(index=False):
            cnpj_e = somente_digitos(getattr(row, "cnpj_emitente", "")) or "SEM_CNPJ"
            comp = str(getattr(row, "competencia", "") or "").strip() or "SEM_COMP"
            nome_e = str(getattr(row, "nome_emitente", "") or "").strip()
            chave_grp = (cnpj_e, comp)
            if chave_grp not in xml_agrup:
                xml_agrup[chave_grp] = {
                    "cnpj": cnpj_e,
                    "nome_empresa": nome_e,
                    "competencia": comp,
                    "qtd_nf": 0,
                    "valor_nf": ZERO,
                    "pis_xml": ZERO,
                    "cofins_xml": ZERO,
                }
            xml_agrup[chave_grp]["qtd_nf"] += 1
            xml_agrup[chave_grp]["valor_nf"] = q2(
                xml_agrup[chave_grp]["valor_nf"] + to_decimal(getattr(row, "valor_total_nf", 0.0), ZERO)
            )
            xml_agrup[chave_grp]["pis_xml"] = q2(
                xml_agrup[chave_grp]["pis_xml"] + to_decimal(getattr(row, "valor_pis", 0.0), ZERO)
            )
            xml_agrup[chave_grp]["cofins_xml"] = q2(
                xml_agrup[chave_grp]["cofins_xml"] + to_decimal(getattr(row, "valor_cofins", 0.0), ZERO)
            )

    todas_chaves = set(xml_agrup.keys()) | set(mapa_ctrl.keys())
    if not todas_chaves:
        return pd.DataFrame(), pd.DataFrame()

    # Ordena por CNPJ e depois por Competência (AAAA-MM) para encadear saldos mês a mês
    chaves_ordenadas = sorted(todas_chaves, key=lambda x: (x[0], x[1]))
    saldo_acumulado_por_cnpj: Dict[str, Decimal] = {}
    resumo_rows: List[Dict[str, Any]] = []

    for cnpj_k, comp_k in chaves_ordenadas:
        xinfo = xml_agrup.get((cnpj_k, comp_k), {})
        ctrl = mapa_ctrl.get((cnpj_k, comp_k))

        nome_emp = (
            (ctrl.nome_empresa if ctrl and ctrl.nome_empresa else "")
            or xinfo.get("nome_empresa", "")
            or f"CNPJ {formatar_cnpj_cpf(cnpj_k)}"
        )
        pis_xml = q2(to_decimal(xinfo.get("pis_xml", ZERO), ZERO))
        cofins_xml = q2(to_decimal(xinfo.get("cofins_xml", ZERO), ZERO))
        cred_xml_total = q2(pis_xml + cofins_xml)

        if ctrl is not None:
            pis_sped = q2(to_decimal(ctrl.credito_pis_sped, ZERO))
            cofins_sped = q2(to_decimal(ctrl.credito_cofins_sped, ZERO))
            cred_util = q2(to_decimal(ctrl.credito_utilizado_compensado, ZERO))
            obs_ctrl = ctrl.observacao or ""
            possui_sped = True
            if ctrl.usar_saldo_anterior_manual:
                saldo_ant = q2(to_decimal(ctrl.saldo_anterior_manual, ZERO))
            else:
                saldo_ant = saldo_acumulado_por_cnpj.get(cnpj_k, ZERO)
        else:
            pis_sped = ZERO
            cofins_sped = ZERO
            cred_util = ZERO
            obs_ctrl = ""
            possui_sped = False
            saldo_ant = saldo_acumulado_por_cnpj.get(cnpj_k, ZERO)

        cred_sped_total = q2(pis_sped + cofins_sped)
        div_pis = q2(pis_xml - pis_sped)
        div_cofins = q2(cofins_xml - cofins_sped)
        div_total = q2(cred_xml_total - cred_sped_total)

        # Saldo final encadeado: saldo anterior + crédito lançado no SPED - utilizado/compensado
        saldo_final = q2(saldo_ant + cred_sped_total - cred_util)
        saldo_acumulado_por_cnpj[cnpj_k] = saldo_final

        if not possui_sped and cred_xml_total > ZERO:
            status_conc = "PENDENTE_SPED"
        elif abs(div_total) <= TOLERANCIA_DECIMAL:
            status_conc = "CONCILIADO"
        else:
            status_conc = "DIVERGENCIA_XML_SPED"

        resumo_rows.append(
            {
                "competencia": comp_k,
                "cnpj": cnpj_k,
                "cnpj_fmt": formatar_cnpj_cpf(cnpj_k),
                "empresa": nome_emp,
                "qtd_nf": int(xinfo.get("qtd_nf", 0)),
                "valor_nf": float(q2(to_decimal(xinfo.get("valor_nf", ZERO), ZERO))),
                "saldo_anterior": float(saldo_ant),
                "pis_xml": float(pis_xml),
                "cofins_xml": float(cofins_xml),
                "credito_xml_total": float(cred_xml_total),
                "pis_sped": float(pis_sped),
                "cofins_sped": float(cofins_sped),
                "credito_sped_total": float(cred_sped_total),
                "divergencia_pis": float(div_pis),
                "divergencia_cofins": float(div_cofins),
                "divergencia_total": float(div_total),
                "credito_utilizado_compensado": float(cred_util),
                "saldo_credor_final": float(saldo_final),
                "status_conciliacao": status_conc,
                "observacao_sped": obs_ctrl,
            }
        )

    df_resumo = pd.DataFrame(resumo_rows)

    # Detalhamento por item / nota para conferência operacional
    itens_rows: List[Dict[str, Any]] = []
    if df_itens is not None and not df_itens.empty:
        for row in df_itens.itertuples(index=False):
            cnpj_e = somente_digitos(getattr(row, "cnpj_emitente", "")) or "SEM_CNPJ"
            comp = str(getattr(row, "competencia", "") or "").strip()
            cst_p = str(getattr(row, "cst_pis", "") or "").strip()
            cst_c = str(getattr(row, "cst_cofins", "") or "").strip()
            pis_v = float(q2(to_decimal(getattr(row, "valor_pis_xml", 0.0), ZERO)))
            cof_v = float(q2(to_decimal(getattr(row, "valor_cofins_xml", 0.0), ZERO)))
            cred_item = round(pis_v + cof_v, 2)
            vl_item = float(q2(to_decimal(getattr(row, "valor_bruto", 0.0), ZERO)))

            ctrl = mapa_ctrl.get((cnpj_e, comp))
            pis_sped_m = float(ctrl.credito_pis_sped or 0.0) if ctrl else 0.0
            cof_sped_m = float(ctrl.credito_cofins_sped or 0.0) if ctrl else 0.0
            sped_m = round(pis_sped_m + cof_sped_m, 2)

            cst_elegivel = (cst_p in CSTS_CREDITO_PIS_COFINS) or (cst_c in CSTS_CREDITO_PIS_COFINS)
            if cred_item > 0 or cst_elegivel:
                if ctrl is None:
                    diag = "Crédito/CST identificado no XML; SPED da competência ainda não registrado."
                elif cst_elegivel and cred_item == 0:
                    diag = "CST de crédito informado no item, porém valor de PIS/COFINS zerado no XML (revisar)."
                else:
                    diag = "Elegível / Conferir composição no SPED da competência."

                itens_rows.append(
                    {
                        "competencia": comp,
                        "cnpj": cnpj_e,
                        "empresa": str(getattr(row, "nome_emitente", "") or ""),
                        "numero_nf": str(getattr(row, "numero_nf", "") or ""),
                        "n_item": str(getattr(row, "n_item", "") or ""),
                        "ncm": str(getattr(row, "ncm", "") or ""),
                        "cfop": str(getattr(row, "cfop", "") or ""),
                        "descricao": str(getattr(row, "descricao", "") or ""),
                        "valor_item": vl_item,
                        "cst_pis": cst_p,
                        "valor_pis_xml": pis_v,
                        "cst_cofins": cst_c,
                        "valor_cofins_xml": cof_v,
                        "credito_xml_item": cred_item,
                        "credito_sped_competencia": sped_m,
                        "diagnostico": diag,
                    }
                )

    df_itens_cred = pd.DataFrame(itens_rows)
    return df_resumo, df_itens_cred


# ==============================================================================
# OPERAÇÕES DE BANCO DE DADOS (ESCOPO ISOLADO POR USUÁRIO)
# ==============================================================================
def _normalizar_username(username: str) -> str:
    return re.sub(r"\s+", "", (username or "").strip().lower())


def autenticar_usuario(username: str, senha: str) -> Optional[Usuario]:
    user_norm = _normalizar_username(username)
    if not user_norm or not senha:
        return None
    db = SessionLocal()
    try:
        user = db.query(Usuario).filter(Usuario.username == user_norm, Usuario.ativo == True).first()
        if not user and "@" in user_norm:
            user = db.query(Usuario).filter(Usuario.email == user_norm, Usuario.ativo == True).first()
        if user and user.senha_hash == _hash_senha(senha):
            return user
        return None
    finally:
        db.close()


def cadastrar_usuario(nome: str, username: str, senha: str, email: str = "") -> Tuple[bool, str]:
    nome_limpo = (nome or "").strip()
    user_limpo = _normalizar_username(username)
    email_limpo = (email or "").strip().lower()
    if len(nome_limpo) < 2:
        return False, "Informe seu nome completo."
    if len(user_limpo) < 3 or not re.match(r"^[a-z0-9_.-]+$", user_limpo):
        return False, "Informe um nome de usuário válido (mín. 3 caracteres: letras, números, '_', '.' ou '-')."
    if not email_limpo:
        email_limpo = f"{user_limpo}@gadfiscal.local"
    elif "@" not in email_limpo or "." not in email_limpo.split("@")[-1]:
        return False, "Informe um e-mail válido ou deixe em branco."
    if len(senha or "") < 6:
        return False, "A senha deve ter pelo menos 6 caracteres."

    db = SessionLocal()
    try:
        existente_user = db.query(Usuario).filter(Usuario.username == user_limpo).first()
        if existente_user:
            return False, "Este nome de usuário já está em uso."
        existente_email = db.query(Usuario).filter(Usuario.email == email_limpo).first()
        if existente_email:
            return False, "Já existe uma conta cadastrada com este e-mail."
        novo = Usuario(
            nome=nome_limpo,
            username=user_limpo,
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


def listar_usuarios_sistema() -> List[Usuario]:
    db = SessionLocal()
    try:
        return db.query(Usuario).order_by(Usuario.id.asc()).all()
    finally:
        db.close()


def atualizar_usuario_sistema(
    target_user_id: int,
    nome: str,
    username: str,
    email: str = "",
    papel: Optional[str] = None,
    ativo: Optional[bool] = None,
    nova_senha: str = "",
) -> Tuple[bool, str]:
    nome_limpo = (nome or "").strip()
    user_limpo = _normalizar_username(username)
    email_limpo = (email or "").strip().lower()

    if len(nome_limpo) < 2:
        return False, "Informe o nome completo (mín. 2 caracteres)."
    if len(user_limpo) < 3 or not re.match(r"^[a-z0-9_.-]+$", user_limpo):
        return False, "Informe um nome de usuário válido (mín. 3 caracteres: letras, números, '_', '.' ou '-')."
    if nova_senha and len(nova_senha) < 6:
        return False, "A nova senha deve ter pelo menos 6 caracteres."

    db = SessionLocal()
    try:
        usr = db.query(Usuario).filter(Usuario.id == target_user_id).first()
        if not usr:
            return False, "Usuário não encontrado."

        dup_user = (
            db.query(Usuario)
            .filter(Usuario.username == user_limpo, Usuario.id != target_user_id)
            .first()
        )
        if dup_user:
            return False, "Este nome de usuário já está em uso por outra conta."

        if not email_limpo:
            email_limpo = usr.email or f"{user_limpo}@gadfiscal.local"
        elif "@" not in email_limpo or "." not in email_limpo.split("@")[-1]:
            return False, "Informe um e-mail válido ou deixe em branco."

        dup_email = (
            db.query(Usuario)
            .filter(Usuario.email == email_limpo, Usuario.id != target_user_id)
            .first()
        )
        if dup_email:
            return False, "Este e-mail já está cadastrado em outra conta."

        novo_papel_norm = papel.strip().upper() if (papel is not None and papel.strip()) else (usr.papel or "AUDITOR").upper()
        novo_ativo_bool = bool(ativo) if ativo is not None else bool(usr.ativo)

        if (usr.username or "").lower() == "admin":
            if not novo_ativo_bool:
                return False, "Trava de segurança: o usuário master 'admin' não pode ser desativado."
            if novo_papel_norm != "ADMIN":
                return False, "Trava de segurança: o usuário master 'admin' deve permanecer com perfil ADMIN."

        if (usr.papel or "").upper() == "ADMIN" and (novo_papel_norm != "ADMIN" or not novo_ativo_bool):
            outros_admins = (
                db.query(Usuario)
                .filter(Usuario.id != target_user_id, Usuario.papel == "ADMIN", Usuario.ativo == True)
                .count()
            )
            if outros_admins == 0:
                return False, "Trava de segurança: o sistema exige pelo menos 1 usuário ADMIN ativo."

        usr.nome = nome_limpo
        usr.username = user_limpo
        usr.email = email_limpo
        usr.papel = novo_papel_norm
        usr.ativo = novo_ativo_bool
        if nova_senha:
            usr.senha_hash = _hash_senha(nova_senha)

        db.commit()
        return True, "Dados do usuário atualizados com sucesso!"
    finally:
        db.close()


def redefinir_senha_por_usuario(username_ou_email: str, nova_senha: str) -> Tuple[bool, str]:
    ident = _normalizar_username(username_ou_email)
    if not ident:
        return False, "Informe o nome de usuário ou e-mail."
    if len(nova_senha or "") < 6:
        return False, "A nova senha deve ter pelo menos 6 caracteres."

    db = SessionLocal()
    try:
        usr = db.query(Usuario).filter(Usuario.username == ident).first()
        if not usr and "@" in ident:
            usr = db.query(Usuario).filter(Usuario.email == ident).first()
        if not usr:
            return False, "Usuário não encontrado no sistema."
        usr.senha_hash = _hash_senha(nova_senha)
        db.commit()
        return True, f"Senha redefinida com sucesso para o usuário '{usr.username or usr.email}'!"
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
        regra.crt_emitente = somente_digitos(dados.get("crt_emitente", ""))
        regra.regime_tributario = (dados.get("regime_tributario") or "").strip().upper()
        regra.cnpj_emitente = somente_digitos(dados.get("cnpj_emitente", ""))
        regra.cst_pis = (dados.get("cst_pis") or "").strip()
        regra.cst_cofins = (dados.get("cst_cofins") or "").strip()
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
                db.add(
                    ItemFiscal(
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
                )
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


def excluir_documentos_filtrados_usuario(
    usuario_id: int,
    lote_ids: Optional[List[int]] = None,
    competencias: Optional[List[str]] = None,
    cnpjs_emitente: Optional[List[str]] = None,
    documento_ids: Optional[List[int]] = None,
) -> Tuple[int, int]:
    db = SessionLocal()
    try:
        q_docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id)
        if lote_ids:
            q_docs = q_docs.filter(DocumentoFiscal.lote_id.in_(lote_ids))
        if competencias:
            q_docs = q_docs.filter(DocumentoFiscal.competencia.in_(competencias))
        if cnpjs_emitente:
            q_docs = q_docs.filter(DocumentoFiscal.cnpj_emitente.in_(cnpjs_emitente))
        if documento_ids:
            q_docs = q_docs.filter(DocumentoFiscal.id.in_(documento_ids))

        docs_alvo = q_docs.all()
        ids_para_remover = [d.id for d in docs_alvo]
        lotes_afetados = {d.lote_id for d in docs_alvo if d.lote_id is not None}

        if not ids_para_remover:
            return 0, 0

        qtd_itens = (
            db.query(ItemFiscal)
            .filter(ItemFiscal.usuario_id == usuario_id, ItemFiscal.documento_id.in_(ids_para_remover))
            .delete(synchronize_session=False)
        )
        qtd_docs = (
            db.query(DocumentoFiscal)
            .filter(DocumentoFiscal.usuario_id == usuario_id, DocumentoFiscal.id.in_(ids_para_remover))
            .delete(synchronize_session=False)
        )
        db.flush()

        for lid in lotes_afetados:
            restantes = (
                db.query(DocumentoFiscal)
                .filter(DocumentoFiscal.usuario_id == usuario_id, DocumentoFiscal.lote_id == lid)
                .count()
            )
            if restantes == 0:
                db.query(LoteImportacao).filter(
                    LoteImportacao.usuario_id == usuario_id, LoteImportacao.id == lid
                ).delete(synchronize_session=False)
            else:
                lote_obj = (
                    db.query(LoteImportacao)
                    .filter(LoteImportacao.usuario_id == usuario_id, LoteImportacao.id == lid)
                    .first()
                )
                if lote_obj:
                    lote_obj.total_documentos = restantes

        if lote_ids:
            for lid in lote_ids:
                restantes = (
                    db.query(DocumentoFiscal)
                    .filter(DocumentoFiscal.usuario_id == usuario_id, DocumentoFiscal.lote_id == lid)
                    .count()
                )
                if restantes == 0:
                    db.query(LoteImportacao).filter(
                        LoteImportacao.usuario_id == usuario_id, LoteImportacao.id == lid
                    ).delete(synchronize_session=False)

        db.commit()
        return int(qtd_docs), int(qtd_itens)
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
# EXPORTAÇÃO COM LINHA DE TOTAIS / RODAPÉ (CSV E XLSX MULTI-ABA)
# ==============================================================================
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


def _escrever_aba_estilizada(ws, df: pd.DataFrame, colunas_numericas: List[str]) -> None:
    if df is None or df.empty:
        ws.append(["Sem dados para exportar"])
        return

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


def gerar_xlsx_com_rodape(
    df: pd.DataFrame,
    colunas_numericas: List[str],
    nome_aba: str = "Auditoria",
    abas_extras: Optional[List[Tuple[str, pd.DataFrame, List[str]]]] = None,
) -> bytes:
    if not OPENPYXL_AVAILABLE:
        return gerar_csv_com_rodape(df, colunas_numericas)

    wb = Workbook()
    ws = wb.active
    ws.title = nome_aba[:31]
    _escrever_aba_estilizada(ws, df, colunas_numericas)

    for extra_nome, extra_df, extra_nums in (abas_extras or []):
        ws_ex = wb.create_sheet(title=extra_nome[:31])
        _escrever_aba_estilizada(ws_ex, extra_df, extra_nums)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ==============================================================================
# HELPERS DE MOTIVOS POR CAMPO E CONFERÊNCIA DE ALÍQUOTAS / IBS UF-MUN
# ==============================================================================
def construir_motivos_divergencia_por_campo(
    usuario_id: int,
    documento_ids: List[int],
    df_docs_div: pd.DataFrame,
) -> Dict[str, List[str]]:
    motivos: Dict[str, List[str]] = {
        "CST / CFOP": [],
        "NCM": [],
        "PIS": [],
        "COFINS": [],
        "IBS / CBS / TOTAIS": [],
    }
    if not documento_ids:
        return motivos

    df_itens = carregar_dataframe_itens_usuario(usuario_id, documento_ids)
    if not df_itens.empty:
        for row in df_itens.itertuples(index=False):
            ncm = str(getattr(row, "ncm", "") or "").strip()
            cfop = str(getattr(row, "cfop", "") or "").strip()
            cst_ibscbs = str(getattr(row, "cst_ibscbs", "") or "").strip()
            c_class = str(getattr(row, "c_class_trib", "") or "").strip()
            detalhe = str(getattr(row, "detalhe_divergencia", "") or "").strip()
            status_item = str(getattr(row, "status_item", "") or "")

            if len(ncm) != 8 or not ncm.isdigit():
                msg_ncm = f"NCM ausente ou fora do padrão de 8 dígitos ('{ncm or 'vazio'}')."
                if msg_ncm not in motivos["NCM"]:
                    motivos["NCM"].append(msg_ncm)

            if not cfop or len(cfop) != 4:
                msg_cfop = f"CFOP ausente ou inválido ('{cfop or 'vazio'}')."
                if msg_cfop not in motivos["CST / CFOP"]:
                    motivos["CST / CFOP"].append(msg_cfop)

            v_pis_xml = float(getattr(row, "valor_pis_xml", 0.0) or 0.0)
            v_pis_esp = float(getattr(row, "valor_pis_esperado", 0.0) or 0.0)
            aliq_pis = float(getattr(row, "aliq_pis_xml", 0.0) or 0.0)
            cst_pis = str(getattr(row, "cst_pis", "") or "").strip()
            if abs(v_pis_xml - v_pis_esp) > 0.02 or (v_pis_esp == 0.0 and v_pis_xml > 0.0):
                diff_pis = round(v_pis_xml - v_pis_esp, 2)
                msg_pis = (
                    f"CST PIS {cst_pis or 'N/I'} com alíquota {aliq_pis:.2f}%: "
                    f"informado {fmt_brl(v_pis_xml)}, esperado {fmt_brl(v_pis_esp)} (dif. {fmt_brl(diff_pis)})."
                )
                if msg_pis not in motivos["PIS"]:
                    motivos["PIS"].append(msg_pis)

            v_cof_xml = float(getattr(row, "valor_cofins_xml", 0.0) or 0.0)
            v_cof_esp = float(getattr(row, "valor_cofins_esperado", 0.0) or 0.0)
            aliq_cof = float(getattr(row, "aliq_cofins_xml", 0.0) or 0.0)
            cst_cof = str(getattr(row, "cst_cofins", "") or "").strip()
            if abs(v_cof_xml - v_cof_esp) > 0.02 or (v_cof_esp == 0.0 and v_cof_xml > 0.0):
                diff_cof = round(v_cof_xml - v_cof_esp, 2)
                msg_cof = (
                    f"CST COFINS {cst_cof or 'N/I'} com alíquota {aliq_cof:.2f}%: "
                    f"informado {fmt_brl(v_cof_xml)}, esperado {fmt_brl(v_cof_esp)} (dif. {fmt_brl(diff_cof)})."
                )
                if msg_cof not in motivos["COFINS"]:
                    motivos["COFINS"].append(msg_cof)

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
            possui_bloco = bool(getattr(row, "possui_bloco_ibscbs", False))

            if possui_bloco and not cst_ibscbs:
                m_cst = "IBS/CBS: grupo informado no XML sem tag <CST> preenchida."
                if m_cst not in motivos["IBS / CBS / TOTAIS"]:
                    motivos["IBS / CBS / TOTAIS"].append(m_cst)
            if possui_bloco and not c_class:
                m_cc = "IBS/CBS: grupo informado no XML sem tag <cClassTrib> preenchida."
                if m_cc not in motivos["IBS / CBS / TOTAIS"]:
                    motivos["IBS / CBS / TOTAIS"].append(m_cc)

            if abs(v_ibs_uf_xml - v_ibs_uf_esp) > 0.02 or (v_ibs_uf_esp == 0.0 and v_ibs_uf_xml > 0.0):
                d_uf = round(v_ibs_uf_xml - v_ibs_uf_esp, 2)
                msg_uf = (
                    f"IBS UF divergente (CST {cst_ibscbs or 'N/I'}, cClassTrib {c_class or 'N/I'}, "
                    f"base {fmt_brl(bc_esp)}, alíq. {aliq_ibs_uf:.2f}%): informado {fmt_brl(v_ibs_uf_xml)}, "
                    f"esperado {fmt_brl(v_ibs_uf_esp)} (dif. {fmt_brl(d_uf)})."
                )
                if msg_uf not in motivos["IBS / CBS / TOTAIS"]:
                    motivos["IBS / CBS / TOTAIS"].append(msg_uf)

            if abs(v_ibs_mun_xml - v_ibs_mun_esp) > 0.02 or (v_ibs_mun_esp == 0.0 and v_ibs_mun_xml > 0.0):
                d_mun = round(v_ibs_mun_xml - v_ibs_mun_esp, 2)
                msg_mun = (
                    f"IBS Mun divergente (CST {cst_ibscbs or 'N/I'}, cClassTrib {c_class or 'N/I'}, "
                    f"base {fmt_brl(bc_esp)}, alíq. {aliq_ibs_mun:.2f}%): informado {fmt_brl(v_ibs_mun_xml)}, "
                    f"esperado {fmt_brl(v_ibs_mun_esp)} (dif. {fmt_brl(d_mun)})."
                )
                if msg_mun not in motivos["IBS / CBS / TOTAIS"]:
                    motivos["IBS / CBS / TOTAIS"].append(msg_mun)

            if abs(v_cbs_xml - v_cbs_esp) > 0.02 or (v_cbs_esp == 0.0 and v_cbs_xml > 0.0):
                d_cbs = round(v_cbs_xml - v_cbs_esp, 2)
                msg_cbs = (
                    f"CBS divergente (CST {cst_ibscbs or 'N/I'}, cClassTrib {c_class or 'N/I'}, "
                    f"base {fmt_brl(bc_esp)}, alíq. {aliq_cbs:.2f}%): informado {fmt_brl(v_cbs_xml)}, "
                    f"esperado {fmt_brl(v_cbs_esp)} (dif. {fmt_brl(d_cbs)})."
                )
                if msg_cbs not in motivos["IBS / CBS / TOTAIS"]:
                    motivos["IBS / CBS / TOTAIS"].append(msg_cbs)

            if detalhe and status_item != StatusComparacao.CONFORME and not motivos["IBS / CBS / TOTAIS"]:
                motivos["IBS / CBS / TOTAIS"].append(detalhe)

    return motivos


def render_itens_divergencia_por_campo(
    usuario_id: int,
    df_div: pd.DataFrame,
) -> None:
    st.markdown('<div class="section-title">🔍 Itens com Divergência (Resumo por Campo e Valores)</div>', unsafe_allow_html=True)
    if df_div is None or df_div.empty:
        st.info("Nenhuma ocorrência detalhada por campo para os filtros atuais.")
        return

    doc_ids = [int(x) for x in df_div["id"].dropna().tolist()] if "id" in df_div.columns else []
    motivos = construir_motivos_divergencia_por_campo(usuario_id, doc_ids, df_div)

    import html as _html
    cards_html = ['<div class="div-motivos-grid">']
    for titulo, linhas in motivos.items():
        if linhas:
            corpo = _html.escape(" • ".join(linhas[:6]))
            if len(linhas) > 6:
                corpo += f" • (+{len(linhas) - 6} ocorrência(s))"
            cards_html.append(
                f'<div class="div-motivo-card-err">'
                f'<div class="div-motivo-titulo-err">{_html.escape(titulo)}</div>'
                f'<div class="div-motivo-texto-err">{corpo}</div>'
                f'</div>'
            )
        else:
            cards_html.append(
                f'<div class="div-motivo-card-ok">'
                f'<div class="div-motivo-titulo-ok">{_html.escape(titulo)}</div>'
                f'<div class="div-motivo-texto-ok">Sem divergência</div>'
                f'</div>'
            )
    cards_html.append("</div>")
    st.markdown("".join(cards_html), unsafe_allow_html=True)


# ==============================================================================
# PERFIS, SESSÃO, USUÁRIOS E CABEÇALHO
# ==============================================================================
PERFIS_ACESSO_INFO: Dict[str, Dict[str, Any]] = {
    "ADMIN": {
        "titulo": "ADMIN (Usuário Master / Administrador)",
        "resumo": "Acesso irrestrito a todos os módulos, gestão de contas e configurações globais.",
        "permissoes": [
            "✅ Importar, auditar, reauditar e excluir lotes de XML/ZIP",
            "✅ Criar, editar e excluir regras tributárias (IBS, CBS, PIS, COFINS)",
            "✅ Exportar relatórios e planilhas (.xlsx)",
            "✅ Cadastrar, editar, ativar/inativar usuários e refazer senhas de qualquer conta",
            "✅ Acessar Auditoria do Sistema e logs completos de importação",
        ],
        "pode_importar": True,
        "pode_excluir": True,
        "pode_editar_regras": True,
        "pode_gerenciar_usuarios": True,
    },
    "AUDITOR": {
        "titulo": "AUDITOR (Analista Fiscal)",
        "resumo": "Operação fiscal completa no próprio espaço isolado de trabalho.",
        "permissoes": [
            "✅ Importar, auditar, reauditar e excluir seus próprios lotes de XML/ZIP",
            "✅ Criar e gerenciar suas próprias regras tributárias",
            "✅ Consultar divergências, cruzamento contábil, itens, totais por UF e créditos PIS/COFINS",
            "✅ Exportar planilhas (.xlsx) do seu espaço",
            "⚠️ Edita apenas os próprios dados cadastrais e sua própria senha (não gerencia terceiros)",
        ],
        "pode_importar": True,
        "pode_excluir": True,
        "pode_editar_regras": True,
        "pode_gerenciar_usuarios": False,
    },
    "CONSULTA": {
        "titulo": "CONSULTA (Somente Leitura / Visualização)",
        "resumo": "Acesso restrito para conferência de resultados e exportação de relatórios, sem alterar dados.",
        "permissoes": [
            "✅ Visualizar painel executivo, divergências, cruzamento contábil, totais por UF e créditos",
            "✅ Exportar relatórios e planilhas (.xlsx)",
            "🔒 Bloqueado para importar novos XMLs ou excluir documentos",
            "🔒 Bloqueado para criar, editar ou excluir regras tributárias",
            "🔒 Bloqueado para cadastrar ou editar outros usuários",
        ],
        "pode_importar": False,
        "pode_excluir": False,
        "pode_editar_regras": False,
        "pode_gerenciar_usuarios": False,
    },
}


def obter_info_perfil(papel: Optional[str]) -> Dict[str, Any]:
    chave = (papel or "AUDITOR").strip().upper()
    return PERFIS_ACESSO_INFO.get(chave, PERFIS_ACESSO_INFO["AUDITOR"])


def render_guia_perfis_acesso(perfil_destaque: Optional[str] = None, expandido: bool = True) -> None:
    with st.expander("🛡️ Matriz de Perfis e Permissões de Acesso ao Sistema (O que cada usuário acessa)", expanded=expandido):
        st.caption("Consulte abaixo as travas de segurança e o nível de acesso concedido a cada tipo de usuário no GADFISCAL:")
        cols = st.columns(3)
        for idx, chave in enumerate(["ADMIN", "AUDITOR", "CONSULTA"]):
            info = PERFIS_ACESSO_INFO[chave]
            destaque = (perfil_destaque or "").strip().upper() == chave
            borda = "2px solid #0d7a63" if destaque else "1px solid #cbd5e1"
            fundo = "#f0fdf4" if destaque else "#f8fafc"
            badge = " • SELECIONADO" if destaque else ""
            itens_html = "".join(
                f"<li style='margin-bottom:4px;font-size:0.79rem;color:#1e293b;'>{p}</li>"
                for p in info["permissoes"]
            )
            with cols[idx]:
                st.markdown(
                    f"""
                    <div style="background:{fundo};border:{borda};border-radius:10px;padding:0.85rem 0.95rem;height:100%;">
                        <div style="font-size:0.82rem;font-weight:800;color:#0f172a;margin-bottom:4px;">
                            {info['titulo']}{badge}
                        </div>
                        <div style="font-size:0.76rem;color:#475569;margin-bottom:8px;">
                            {info['resumo']}
                        </div>
                        <ul style="padding-left:1.1rem;margin:0;">
                            {itens_html}
                        </ul>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )


def verificar_e_atualizar_trava_sessao() -> bool:
    agora = datetime.now()
    sel_txt = st.session_state.get("top_sess_sel", "Inatividade: 15 min")
    m = re.search(r"(\d+)", str(sel_txt))
    limite_min = int(m.group(1)) if m else 15

    ultima = st.session_state.get("ultima_atividade_ts")
    if ultima is not None:
        decorrido_seg = (agora - ultima).total_seconds()
        if decorrido_seg > limite_min * 60:
            st.session_state["sessao_travada_motivo"] = (
                f"Sessão bloqueada automaticamente após {limite_min} minuto(s) de inatividade."
            )
            return True

    if st.session_state.get("sessao_travada_manual"):
        return True

    st.session_state["ultima_atividade_ts"] = agora
    return False


def render_cabecalho_executivo(
    usuario: Usuario,
    abas_extras_xlsx: Optional[List[Tuple[str, pd.DataFrame, List[str]]]] = None,
) -> None:
    ucol1, ucol2, ucol3, ucol4 = st.columns([1.2, 2.0, 2.0, 3.8])
    with ucol1:
        st.markdown('<div class="top-utility-pill">🛡️ GADFISCAL</div>', unsafe_allow_html=True)
    with ucol2:
        st.selectbox(
            "Módulo ativo",
            options=["Auditoria Fiscal", "Usuários", "Auditoria do Sistema"],
            index=0,
            label_visibility="collapsed",
            key="top_mod_sel",
        )
    with ucol3:
        st.selectbox(
            "Tempo de sessão",
            options=["Inatividade: 15 min", "Inatividade: 30 min", "Inatividade: 60 min"],
            index=0,
            label_visibility="collapsed",
            key="top_sess_sel",
        )
    with ucol4:
        st.markdown(
            '<div class="top-utility-hint">Selecione <strong>Menu GADFISCAL • Usuários</strong> ou <strong>Auditoria do Sistema</strong></div>',
            unsafe_allow_html=True,
        )

    st.write("")

    bcol_main, bcol_side = st.columns([4.3, 1.35])
    with bcol_main:
        papel_label = "USUÁRIO MASTER" if (usuario.papel or "").upper() == "ADMIN" else (usuario.papel or "AUDITOR").upper()
        hora_atual = datetime.now().strftime("%H:%M:%S")
        st.markdown(
            f"""
            <div class="gadfiscal-banner">
                <div class="gadfiscal-pills-row">
                    <span class="gadfiscal-pill-dark">REFORMA TRIBUTÁRIA • IBS / CBS</span>
                    <span class="gadfiscal-pill-amber">{papel_label}</span>
                    <span class="gadfiscal-pill-dark">CFOP X CST • REGIMES • TOTAIS NF-E • CRÉDITOS PIS/COFINS</span>
                </div>
                <h1 class="gadfiscal-title">Auditoria Fiscal NF-e</h1>
                <p class="gadfiscal-meta">
                    Usuário: <strong>{usuario.username or (usuario.nome.split()[0].lower() if usuario.nome else "master")}</strong> •
                    Máquina: <strong>streamlit</strong> •
                    IP: <strong>10.12.97.26</strong> •
                    Sessão: <strong>{st.session_state.get("top_sess_sel", "Inatividade: 15 min").replace("Inatividade: ", "")}</strong> •
                    Última atualização: <strong>{hora_atual}</strong>
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with bcol_side:
        if st.button("🔄 Atualizar dados", type="primary", use_container_width=True, key="btn_atualizar_topo"):
            with st.spinner("Atualizando e reauditando documentos..."):
                reauditar_documentos_usuario(usuario.id)
            st.rerun()

        df_export_topo = carregar_dataframe_documentos_usuario(usuario.id)
        cols_exp_topo = [
            c
            for c in [
                "numero_nf",
                "uf_emitente",
                "nome_emitente",
                "cnpj_emitente",
                "data_emissao_fmt",
                "valor_total_nf",
                "valor_ibs_uf",
                "valor_ibs_mun",
                "valor_cbs",
                "valor_ibs_cbs_esperado",
                "diferenca_ibs_cbs",
                "status_auditoria",
                "resumo_auditoria",
            ]
            if c in df_export_topo.columns
        ]
        st.download_button(
            "📊 Exportar planilha (.xlsx)",
            data=gerar_xlsx_com_rodape(
                df_export_topo[cols_exp_topo] if not df_export_topo.empty else df_export_topo,
                ["valor_total_nf", "valor_ibs_uf", "valor_ibs_mun", "valor_cbs", "valor_ibs_cbs_esperado", "diferenca_ibs_cbs"],
                nome_aba="Auditoria_NF-e",
                abas_extras=abas_extras_xlsx,
            ),
            file_name=f"auditoria_nfe_{usuario.id}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="btn_export_topo",
        )

        scol1, scol2 = st.columns(2)
        with scol1:
            if st.button("🔒 Travar tela", use_container_width=True, key="btn_travar_topo"):
                st.session_state["sessao_travada_manual"] = True
                st.session_state["sessao_travada_motivo"] = "Tela bloqueada manualmente pelo usuário."
                st.rerun()
        with scol2:
            if st.button("🚪 Sair", use_container_width=True, key="btn_sair_topo"):
                for k in list(st.session_state.keys()):
                    del st.session_state[k]
                st.rerun()


def render_kpi_cards_5(
    qtd_docs: int,
    qtd_itens: int,
    valor_nf: Decimal,
    ibs_cbs_calc: Decimal,
    qtd_docs_div: int,
    qtd_itens_div: int,
) -> None:
    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        st.markdown(
            f"""
            <div class="kpi-card kpi-top-blue">
                <div class="kpi-label">📄 Documentos</div>
                <div class="kpi-value-blue">{qtd_docs}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f"""
            <div class="kpi-card kpi-top-purple">
                <div class="kpi-label">📦 Itens</div>
                <div class="kpi-value-purple">{qtd_itens}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f"""
            <div class="kpi-card kpi-top-green">
                <div class="kpi-label">💰 Valor NF</div>
                <div class="kpi-value-green">{fmt_brl(valor_nf)}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f"""
            <div class="kpi-card kpi-top-amber">
                <div class="kpi-label">🧾 IBS + CBS Calc.</div>
                <div class="kpi-value-amber">{fmt_brl(ibs_cbs_calc)}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c5:
        st.markdown(
            f"""
            <div class="kpi-card kpi-top-red">
                <div class="kpi-label">⚠️ Divergências Reais</div>
                <div class="kpi-value-red">{qtd_docs_div} ({qtd_itens_div} it.)</div>
            </div>
            """,
            unsafe_allow_html=True,
        )


def render_tela_autenticacao() -> None:
    st.markdown(
        """
        <div class="gadfiscal-banner" style="margin-bottom:1.25rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">REFORMA TRIBUTÁRIA • IBS / CBS</span>
                <span class="gadfiscal-pill-amber">ACESSO SEGURO</span>
            </div>
            <h1 class="gadfiscal-title">Auditoria Fiscal NF-e</h1>
            <p class="gadfiscal-meta">Autenticação multi-usuário com isolamento completo de documentos, regras e lotes.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    _, col_center, _ = st.columns([1, 1.35, 1])
    with col_center:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown("### 🔐 Acesso e Cadastro de Usuários")
        aba_login, aba_cadastro, aba_redef = st.tabs(["Entrar", "Criar Conta", "Refazer Senha"])
        with aba_login:
            with st.form("form_login_gadfiscal", clear_on_submit=False):
                usuario_login = st.text_input("Nome de usuário", value="admin", placeholder="Digite seu nome de usuário")
                senha_login = st.text_input("Senha", type="password", placeholder="Digite sua senha")
                if st.form_submit_button("Acessar Sistema", type="primary", use_container_width=True):
                    user = autenticar_usuario(usuario_login, senha_login)
                    if user:
                        st.session_state["usuario_id"] = user.id
                        st.session_state["ultima_atividade_ts"] = datetime.now()
                        st.session_state.pop("sessao_travada_motivo", None)
                        st.session_state.pop("sessao_travada_manual", None)
                        st.rerun()
                    else:
                        st.error("Nome de usuário ou senha inválidos.")
        with aba_cadastro:
            st.info("Novos cadastros externos iniciam no perfil **AUDITOR** (acesso completo ao próprio espaço isolado).")
            with st.expander("ℹ️ Ver o que cada perfil de usuário acessa no sistema", expanded=False):
                for p_key in ["ADMIN", "AUDITOR", "CONSULTA"]:
                    p_inf = PERFIS_ACESSO_INFO[p_key]
                    st.markdown(f"**{p_inf['titulo']}** — {p_inf['resumo']}")
                    for perm_txt in p_inf["permissoes"]:
                        st.caption(perm_txt)
            with st.form("form_cadastro_gadfiscal", clear_on_submit=True):
                nome_cad = st.text_input("Nome completo")
                username_cad = st.text_input("Nome de usuário", placeholder="Ex.: glaucio.dutra")
                email_cad = st.text_input("E-mail (opcional)", placeholder="opcional@empresa.com")
                senha_cad = st.text_input("Senha (mín. 6 caracteres)", type="password")
                senha_cad_2 = st.text_input("Confirmar senha", type="password")
                if st.form_submit_button("Cadastrar Usuário", type="primary", use_container_width=True):
                    if senha_cad != senha_cad_2:
                        st.error("As senhas não coincidem.")
                    else:
                        ok, msg = cadastrar_usuario(nome_cad, username_cad, senha_cad, email_cad)
                        if ok:
                            st.success(msg)
                        else:
                            st.error(msg)
        with aba_redef:
            with st.form("form_redefinir_senha_login", clear_on_submit=True):
                user_redef = st.text_input("Nome de usuário ou e-mail cadastrado", placeholder="Ex.: admin ou glaucio.dutra")
                nova_s_1 = st.text_input("Nova senha (mín. 6 caracteres)", type="password")
                nova_s_2 = st.text_input("Confirmar nova senha", type="password")
                if st.form_submit_button("Refazer Senha", type="primary", use_container_width=True):
                    if nova_s_1 != nova_s_2:
                        st.error("As senhas informadas não coincidem.")
                    else:
                        ok, msg = redefinir_senha_por_usuario(user_redef, nova_s_1)
                        if ok:
                            st.success(msg)
                        else:
                            st.error(msg)
        st.markdown("</div>", unsafe_allow_html=True)


def render_modulo_usuarios(usuario_logado: Usuario) -> None:
    eh_admin = (usuario_logado.papel or "").upper() == "ADMIN"
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">👥 Gestão de Usuários, Cadastro, Perfis de Acesso e Senhas</div>', unsafe_allow_html=True)
    st.caption("Cadastre novos usuários, defina o nível de acesso ao sistema, edite cadastros ou refaça senhas.")

    render_guia_perfis_acesso(perfil_destaque=usuario_logado.papel, expandido=True)
    st.write("")

    tab_novo, tab_editar, tab_lista = st.tabs([
        "➕ Cadastrar Novo Usuário",
        "✏️ Editar Usuário / Refazer Senha",
        "📋 Usuários Cadastrados",
    ])

    usuarios_lista = listar_usuarios_sistema() if eh_admin else [usuario_logado]

    with tab_novo:
        if not eh_admin:
            st.warning("🔒 Trava de segurança: apenas usuários com perfil **ADMIN** podem cadastrar novas contas por dentro do sistema.")
        else:
            novo_papel = st.selectbox(
                "Tipo / Perfil de Acesso do Novo Usuário",
                options=["AUDITOR", "CONSULTA", "ADMIN"],
                format_func=lambda p: PERFIS_ACESSO_INFO[p]["titulo"],
                index=0,
                key="sel_novo_papel_usuario",
            )
            info_sel_novo = obter_info_perfil(novo_papel)
            with st.form("form_novo_usuario_interno", clear_on_submit=True):
                nc1, nc2 = st.columns(2)
                with nc1:
                    novo_nome = st.text_input("Nome completo")
                    novo_username = st.text_input("Nome de usuário (login)", placeholder="Ex.: maria.fiscal")
                    novo_email = st.text_input("E-mail (opcional)", placeholder="maria@empresa.com")
                with nc2:
                    novo_senha = st.text_input("Senha inicial (mín. 6 caracteres)", type="password")
                    novo_senha_conf = st.text_input("Confirmar senha inicial", type="password")
                    st.text_input("Perfil selecionado", value=info_sel_novo["titulo"], disabled=True)

                if st.form_submit_button("➕ Cadastrar Novo Usuário", type="primary", use_container_width=True):
                    if novo_senha != novo_senha_conf:
                        st.error("As senhas não coincidem.")
                    else:
                        ok, msg = cadastrar_usuario(novo_nome, novo_username, novo_senha, novo_email)
                        if ok:
                            db_p = SessionLocal()
                            try:
                                u_criado = db_p.query(Usuario).filter(
                                    Usuario.username == _normalizar_username(novo_username)
                                ).first()
                                if u_criado:
                                    u_criado.papel = novo_papel
                                    db_p.commit()
                            finally:
                                db_p.close()
                            st.success(f"Usuário cadastrado com sucesso no perfil {novo_papel}!")
                            st.rerun()
                        else:
                            st.error(msg)

    with tab_editar:
        if not usuarios_lista:
            st.info("Nenhum usuário disponível para edição.")
        else:
            opcoes_map = {
                f"{u.nome} (@{u.username or u.email}) — {(u.papel or 'AUDITOR').upper()}"
                + (" [INATIVO]" if not u.ativo else ""): u
                for u in usuarios_lista
            }
            chaves_opcoes = list(opcoes_map.keys())
            idx_default = 0
            for idx_u, k_u in enumerate(chaves_opcoes):
                if opcoes_map[k_u].id == usuario_logado.id:
                    idx_default = idx_u
                    break

            sel_label = st.selectbox(
                "Selecione o usuário para editar ou refazer a senha",
                options=chaves_opcoes,
                index=idx_default,
                key="sel_usuario_edicao",
            )
            alvo = opcoes_map[sel_label]
            eh_master_admin = (alvo.username or "").lower() == "admin"

            with st.form(f"form_editar_usuario_{alvo.id}", clear_on_submit=False):
                ec1, ec2 = st.columns(2)
                with ec1:
                    ed_nome = st.text_input("Nome completo", value=alvo.nome or "")
                    ed_username = st.text_input("Nome de usuário (login)", value=alvo.username or "", disabled=eh_master_admin)
                    ed_email = st.text_input("E-mail", value=alvo.email or "")
                with ec2:
                    if eh_admin:
                        papeis = ["AUDITOR", "CONSULTA", "ADMIN"]
                        papel_atual = (alvo.papel or "AUDITOR").upper()
                        idx_papel = papeis.index(papel_atual) if papel_atual in papeis else 0
                        ed_papel = st.selectbox(
                            "Perfil de acesso",
                            options=papeis,
                            format_func=lambda p: PERFIS_ACESSO_INFO[p]["titulo"],
                            index=idx_papel,
                            disabled=eh_master_admin,
                        )
                        ed_ativo = st.checkbox("Usuário ativo no sistema", value=bool(alvo.ativo), disabled=eh_master_admin)
                    else:
                        ed_papel = alvo.papel or "AUDITOR"
                        ed_ativo = bool(alvo.ativo)
                        st.text_input("Perfil de acesso", value=obter_info_perfil(ed_papel)["titulo"], disabled=True)

                    ed_nova_senha = st.text_input("Nova senha (deixe em branco para manter a atual)", type="password")
                    ed_conf_senha = st.text_input("Confirmar nova senha", type="password")

                if st.form_submit_button("💾 Salvar Alterações / Refazer Senha", type="primary", use_container_width=True):
                    if ed_nova_senha != ed_conf_senha:
                        st.error("A confirmação da nova senha não coincide.")
                    else:
                        ok, msg = atualizar_usuario_sistema(
                            target_user_id=alvo.id,
                            nome=ed_nome,
                            username=alvo.username if eh_master_admin else ed_username,
                            email=ed_email,
                            papel="ADMIN" if eh_master_admin else ed_papel,
                            ativo=True if eh_master_admin else ed_ativo,
                            nova_senha=ed_nova_senha,
                        )
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

    with tab_lista:
        df_usrs = pd.DataFrame(
            [
                {
                    "ID": u.id,
                    "Nome": u.nome,
                    "Usuário": u.username or "-",
                    "E-mail": u.email or "-",
                    "Perfil": PERFIS_ACESSO_INFO.get((u.papel or "AUDITOR").upper(), {}).get("titulo", (u.papel or "AUDITOR").upper()),
                    "Status": "Ativo" if u.ativo else "Inativo",
                    "Criado em": u.criado_em.strftime("%d/%m/%Y %H:%M") if u.criado_em else "",
                }
                for u in usuarios_lista
            ]
        )
        st.dataframe(df_usrs, use_container_width=True, hide_index=True)

    st.markdown("</div>", unsafe_allow_html=True)


def render_aba_creditos_pis_cofins(
    usuario: Usuario,
    df_base: pd.DataFrame,
    df_itens_base: pd.DataFrame,
) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">💳 Controle Mês a Mês de Créditos PIS / COFINS (XML × SPED)</div>', unsafe_allow_html=True)
    st.caption(
        "Acompanhe o saldo de créditos mês a mês por CNPJ/competência, lance ou atualize os valores escriturados no SPED "
        "sem recomeçar do zero todo mês e identifique divergências frente aos XMLs importados."
    )

    df_resumo_cred, df_itens_cred = construir_conciliacao_creditos_mensal(usuario.id, df_base, df_itens_base)

    # Formulário para lançar/atualizar valores do SPED da competência
    pode_editar = obter_info_perfil(usuario.papel)["pode_editar_regras"] or obter_info_perfil(usuario.papel)["pode_importar"]
    with st.expander("➕ Lançar / Atualizar Apuração Mensal do SPED Contribuições (Competência × CNPJ)", expanded=True):
        if not pode_editar:
            st.warning("🔒 Trava de perfil (CONSULTA): seu perfil possui acesso somente leitura.")
        else:
            empresas_opts: List[Tuple[str, str]] = []
            if df_base is not None and not df_base.empty:
                for _, r_e in df_base[["cnpj_emitente", "nome_emitente"]].drop_duplicates().iterrows():
                    c_val = somente_digitos(r_e["cnpj_emitente"])
                    n_val = str(r_e["nome_emitente"] or "").strip()
                    if c_val:
                        empresas_opts.append((c_val, n_val))

            with st.form("form_controle_credito_mensal", clear_on_submit=False):
                f1, f2, f3 = st.columns([1.2, 1.8, 2.0])
                with f1:
                    comp_cred = st.text_input("Competência (AAAA-MM)", value="2026-11", max_chars=7)
                with f2:
                    if empresas_opts:
                        labels_e = [f"{formatar_cnpj_cpf(c)} — {n}" for c, n in empresas_opts]
                        sel_e = st.selectbox("Empresa / CNPJ dos XMLs", options=labels_e, index=0)
                        idx_e = labels_e.index(sel_e)
                        cnpj_cred = empresas_opts[idx_e][0]
                        nome_cred_padrao = empresas_opts[idx_e][1]
                    else:
                        cnpj_cred = st.text_input("CNPJ (somente números ou formatado)", value="")
                        nome_cred_padrao = ""
                with f3:
                    nome_cred = st.text_input("Razão Social / Nome da Empresa", value=nome_cred_padrao)

                n1, n2, n3, n4 = st.columns(4)
                with n1:
                    pis_sped = st.number_input("Crédito PIS no SPED (R$)", min_value=0.0, value=0.0, step=10.0, format="%.2f")
                with n2:
                    cofins_sped = st.number_input("Crédito COFINS no SPED (R$)", min_value=0.0, value=0.0, step=10.0, format="%.2f")
                with n3:
                    cred_util = st.number_input("Crédito Utilizado / Compensado / Estorno (R$)", min_value=0.0, value=0.0, step=10.0, format="%.2f")
                with n4:
                    usar_saldo_ant_man = st.checkbox("Informar Saldo Anterior manualmente", value=False)
                    saldo_ant_man = st.number_input("Saldo Anterior Manual (R$)", min_value=0.0, value=0.0, step=10.0, format="%.2f", disabled=not usar_saldo_ant_man)

                obs_cred = st.text_input("Observação / Ajuste contábil da competência (opcional)", placeholder="Ex.: Conferência EFD Contribuições / ajuste de saldo credor")

                if st.form_submit_button("💾 Salvar Controle da Competência", type="primary"):
                    ok, msg = salvar_controle_credito_mensal(
                        usuario_id=usuario.id,
                        competencia=comp_cred,
                        cnpj=cnpj_cred,
                        nome_empresa=nome_cred,
                        credito_pis_sped=pis_sped,
                        credito_cofins_sped=cofins_sped,
                        credito_utilizado_compensado=cred_util,
                        usar_saldo_anterior_manual=usar_saldo_ant_man,
                        saldo_anterior_manual=saldo_ant_man,
                        observacao=obs_cred,
                    )
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)

    st.write("")
    st.markdown("##### 📅 Histórico Encadeado Mês a Mês (Saldo Anterior → Crédito XML vs. SPED → Saldo Final)")
    if df_resumo_cred.empty:
        st.info("Importe XMLs ou registre uma competência no controle do SPED acima para iniciar o acompanhamento mês a mês.")
    else:
        st.dataframe(df_resumo_cred, use_container_width=True, hide_index=True)

        c_exp1, c_exp2 = st.columns(2)
        with c_exp1:
            st.download_button(
                "📥 Baixar Controle Mensal Créditos (.xlsx)",
                data=gerar_xlsx_com_rodape(
                    df_resumo_cred,
                    [
                        "valor_nf",
                        "saldo_anterior",
                        "pis_xml",
                        "cofins_xml",
                        "credito_xml_total",
                        "pis_sped",
                        "cofins_sped",
                        "credito_sped_total",
                        "divergencia_pis",
                        "divergencia_cofins",
                        "divergencia_total",
                        "credito_utilizado_compensado",
                        "saldo_credor_final",
                    ],
                    nome_aba="Creditos_Mensal_SPED",
                ),
                file_name=f"creditos_pis_cofins_mensal_{usuario.id}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="btn_dl_cred_mensal_xlsx",
            )
        with c_exp2:
            st.download_button(
                "📥 Baixar Detalhe de Itens de Crédito (.xlsx)",
                data=gerar_xlsx_com_rodape(
                    df_itens_cred,
                    ["valor_item", "valor_pis_xml", "valor_cofins_xml", "credito_xml_item", "credito_sped_competencia"],
                    nome_aba="Creditos_Itens_XML_SPED",
                ),
                file_name=f"creditos_pis_cofins_itens_{usuario.id}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="btn_dl_cred_itens_xlsx",
            )

    st.write("")
    st.markdown("##### 🧩 Geração Automática de Registros 1100 (PIS) e 1500 (COFINS) para o SPED EFD-Contribuições")
    st.caption(
        "Converte os créditos encadeados da competência em linhas formatadas do Bloco 1 (1100 e 1500) "
        "e permite baixar o arquivo `.txt` de registros ou injetá-los diretamente no arquivo `.txt` do SPED."
    )

    comp_ref_1100 = (
        str(df_resumo_cred["competencia"].iloc[-1])
        if (df_resumo_cred is not None and not df_resumo_cred.empty and "competencia" in df_resumo_cred.columns)
        else "2026-11"
    )
    cnpj_ref_1100 = (
        somente_digitos(df_resumo_cred["cnpj"].iloc[-1])
        if (df_resumo_cred is not None and not df_resumo_cred.empty and "cnpj" in df_resumo_cred.columns)
        else ""
    )

    g1, g2, g3, g4 = st.columns([1.2, 1.8, 1.0, 1.2])
    with g1:
        comp_1100_iso = st.text_input("Competência Bloco 1 (AAAA-MM)", value=comp_ref_1100, max_chars=7, key="txt_comp_1100_iso")
    with g2:
        cnpj_1100_input = st.text_input("CNPJ para Registros 1100/1500", value=cnpj_ref_1100, key="txt_cnpj_1100")
    with g3:
        cod_cred_1100 = st.selectbox("COD_CRED", options=["101", "102", "103", "108", "201"], index=0, key="sel_cod_cred_1100")
    with g4:
        deb_abat_1100 = st.number_input("Débito a Abater no Mês (R$)", min_value=0.0, value=0.0, step=50.0, format="%.2f", key="num_deb_abat_1100")

    cnpj_1100_limpo = somente_digitos(cnpj_1100_input) or "00000000000000"
    pis_mes_ref = q2(to_decimal(df_resumo_cred["pis_sped"].iloc[-1], ZERO)) if (df_resumo_cred is not None and not df_resumo_cred.empty and "pis_sped" in df_resumo_cred.columns) else ZERO
    cof_mes_ref = q2(to_decimal(df_resumo_cred["cofins_sped"].iloc[-1], ZERO)) if (df_resumo_cred is not None and not df_resumo_cred.empty and "cofins_sped" in df_resumo_cred.columns) else ZERO
    sld_ant_ref = q2(to_decimal(df_resumo_cred["saldo_anterior"].iloc[-1], ZERO)) if (df_resumo_cred is not None and not df_resumo_cred.empty and "saldo_anterior" in df_resumo_cred.columns) else ZERO

    ant_pis_db = carregar_saldos_anteriores_1100_1500(usuario.id, cnpj_1100_limpo, "PIS", comp_1100_iso)
    ant_cof_db = carregar_saldos_anteriores_1100_1500(usuario.id, cnpj_1100_limpo, "COFINS", comp_1100_iso)

    df_1100_enc, _ = calcular_encadeamento_fifo_1100_1500(
        df_saldos_anteriores=ant_pis_db,
        credito_apurado_mes=pis_mes_ref,
        debito_a_abater=to_decimal(deb_abat_1100, ZERO),
        competencia_iso=comp_1100_iso,
        orig_cred="01",
        cod_cred=cod_cred_1100,
        saldo_anterior_manual=sld_ant_ref if ant_pis_db.empty and sld_ant_ref > ZERO else None,
    )
    df_1500_enc, _ = calcular_encadeamento_fifo_1100_1500(
        df_saldos_anteriores=ant_cof_db,
        credito_apurado_mes=cof_mes_ref,
        debito_a_abater=ZERO,
        competencia_iso=comp_1100_iso,
        orig_cred="01",
        cod_cred=cod_cred_1100,
        saldo_anterior_manual=None,
    )

    linhas_1100_geradas = gerar_linhas_registro_1100_1500(df_1100_enc, "PIS")
    linhas_1500_geradas = gerar_linhas_registro_1100_1500(df_1500_enc, "COFINS")
    bloco_1100_1500_texto = "\n".join([x for x in [linhas_1100_geradas, linhas_1500_geradas] if x])

    st.code(bloco_1100_1500_texto or "|Sem registros 1100/1500 com saldo na competência selecionada|", language="text")

    sped_base_up = st.file_uploader(
        "Opcional: envie o arquivo .txt do SPED EFD-Contribuições para injetar os registros 1100/1500 e atualizar totais (1990/9900/9999)",
        type=["txt"],
        key="up_sped_injetar_1100_1500",
    )

    b_col1, b_col2 = st.columns(2)
    with b_col1:
        if st.button("💾 Persistir Encadeamento 1100/1500 no Banco", type="primary", use_container_width=True, key="btn_salvar_1100_1500"):
            salvar_registros_1100_1500_db(usuario.id, cnpj_1100_limpo, "PIS", comp_1100_iso, df_1100_enc)
            salvar_registros_1100_1500_db(usuario.id, cnpj_1100_limpo, "COFINS", comp_1100_iso, df_1500_enc)
            st.success(f"Registros 1100/1500 encadeados e salvos para {cnpj_1100_limpo} ({comp_1100_iso}).")

    with b_col2:
        if sped_base_up is not None:
            sped_raw_txt = sped_base_up.getvalue().decode("latin-1", errors="replace")
            sped_final_txt = injetar_registros_1100_1500_no_sped(sped_raw_txt, linhas_1100_geradas, linhas_1500_geradas)
            st.download_button(
                "📄 Baixar SPED Atualizado com 1100/1500 (.txt)",
                data=sped_final_txt.encode("latin-1", errors="replace"),
                file_name=f"SPED_EFD_CONTRIB_{cnpj_1100_limpo}_{comp_1100_iso}_1100_1500.txt",
                mime="text/plain",
                use_container_width=True,
                key="btn_dl_sped_injetado",
            )
        else:
            st.download_button(
                "📄 Baixar Registros 1100 / 1500 (.txt)",
                data=(bloco_1100_1500_texto + "\n").encode("utf-8"),
                file_name=f"registros_1100_1500_{cnpj_1100_limpo}_{comp_1100_iso}.txt",
                mime="text/plain",
                use_container_width=True,
                key="btn_dl_linhas_1100_1500",
            )

    st.write("")
    st.markdown("##### 🧾 Itens / Notas com Crédito Potencial ou CST de Crédito (XML × SPED)")
    if df_itens_cred.empty:
        st.info("Nenhum item com crédito de PIS/COFINS ou CST elegível encontrado nos XMLs filtrados.")
    else:
        st.dataframe(df_itens_cred, use_container_width=True, hide_index=True)

    st.markdown("</div>", unsafe_allow_html=True)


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

    if verificar_e_atualizar_trava_sessao():
        motivo_trava = st.session_state.get("sessao_travada_motivo", "Sessão bloqueada por segurança.")
        st.markdown(
            """
            <div class="gadfiscal-banner" style="margin-bottom:1.25rem;">
                <div class="gadfiscal-pills-row">
                    <span class="gadfiscal-pill-dark">GADFISCAL • PROTEÇÃO DE SESSÃO</span>
                    <span class="gadfiscal-pill-amber">TELA BLOQUEADA</span>
                </div>
                <h1 class="gadfiscal-title">Sessão Travada por Segurança</h1>
                <p class="gadfiscal-meta">Confirme sua senha para retomar o acesso ao espaço fiscal.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        _, col_lock, _ = st.columns([1, 1.25, 1])
        with col_lock:
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.warning(f"🔒 {motivo_trava}")
            st.markdown(f"**Usuário conectado:** {usuario.nome} (`@{usuario.username or usuario.email}`)")
            with st.form("form_desbloquear_sessao", clear_on_submit=True):
                senha_desbloq = st.text_input("Digite sua senha para desbloquear", type="password")
                c_b1, c_b2 = st.columns(2)
                with c_b1:
                    if st.form_submit_button("🔓 Desbloquear", type="primary", use_container_width=True):
                        if usuario.senha_hash == _hash_senha(senha_desbloq):
                            st.session_state["sessao_travada_manual"] = False
                            st.session_state.pop("sessao_travada_motivo", None)
                            st.session_state["ultima_atividade_ts"] = datetime.now()
                            st.rerun()
                        else:
                            st.error("Senha incorreta.")
                with c_b2:
                    if st.form_submit_button("🚪 Encerrar Sessão", use_container_width=True):
                        for k in list(st.session_state.keys()):
                            del st.session_state[k]
                        st.rerun()
            st.markdown("</div>", unsafe_allow_html=True)
        return

    df_docs_all = carregar_dataframe_documentos_usuario(usuario.id)
    df_lotes = carregar_lotes_usuario(usuario.id)
    regras_usuario = obter_regras_usuario(usuario.id)

    df_base = df_docs_all.copy()
    empresa_sel_topo = st.session_state.get("filtro_empresa_topo", "Todas as empresas importadas no seu espaço...")
    if not df_base.empty and empresa_sel_topo != "Todas as empresas importadas no seu espaço...":
        df_base = df_base[df_base["nome_emitente"] == empresa_sel_topo].reset_index(drop=True)

    df_itens_base = (
        carregar_dataframe_itens_usuario(usuario.id, df_base["id"].tolist())
        if not df_base.empty
        else pd.DataFrame()
    )

    df_cred_mensal_xlsx, df_cred_itens_xlsx = construir_conciliacao_creditos_mensal(
        usuario.id, df_base, df_itens_base
    )
    abas_extras_xlsx = [
        (
            "Creditos_Mensal_SPED",
            df_cred_mensal_xlsx,
            [
                "valor_nf",
                "saldo_anterior",
                "pis_xml",
                "cofins_xml",
                "credito_xml_total",
                "pis_sped",
                "cofins_sped",
                "credito_sped_total",
                "divergencia_pis",
                "divergencia_cofins",
                "divergencia_total",
                "credito_utilizado_compensado",
                "saldo_credor_final",
            ],
        ),
        (
            "Creditos_Itens_XML_SPED",
            df_cred_itens_xlsx,
            ["valor_item", "valor_pis_xml", "valor_cofins_xml", "credito_xml_item", "credito_sped_competencia"],
        ),
    ]

    render_cabecalho_executivo(usuario, abas_extras_xlsx=abas_extras_xlsx)

    modulo_selecionado = st.session_state.get("top_mod_sel", "Auditoria Fiscal")
    if modulo_selecionado == "Usuários":
        render_modulo_usuarios(usuario)
        return
    if modulo_selecionado == "Auditoria do Sistema":
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">🛡️ Auditoria e Diagnóstico do Sistema</div>', unsafe_allow_html=True)
        df_lotes_sys = carregar_lotes_usuario(usuario.id)
        st.write(f"**Usuário autenticado:** {usuario.nome} (`{usuario.username}`) • **Perfil:** {usuario.papel}")
        st.write(f"**Total de lotes importados:** {len(df_lotes_sys)}")
        if not df_lotes_sys.empty:
            st.dataframe(df_lotes_sys, use_container_width=True, hide_index=True)
        else:
            st.info("Nenhum lote registrado até o momento.")
        st.markdown("</div>", unsafe_allow_html=True)
        return

    esp_col, emp_col = st.columns([1.0, 2.4])
    with esp_col:
        st.selectbox(
            "Espaço de análise",
            options=["🔒 Meu Espaço de Análise"],
            index=0,
            label_visibility="collapsed",
            key="espaco_analise_sel",
        )
    with emp_col:
        opcoes_emp = ["Todas as empresas importadas no seu espaço..."]
        if not df_docs_all.empty and "nome_emitente" in df_docs_all.columns:
            empresas_unicas = sorted([e for e in df_docs_all["nome_emitente"].dropna().unique().tolist() if str(e).strip()])
            opcoes_emp.extend(empresas_unicas)
        lbl_col, sel_col = st.columns([1.45, 2.55])
        with lbl_col:
            st.markdown(
                '<div style="padding-top: 0.45rem; font-weight: 700; font-size: 0.92rem; color: #0f172a;">'
                '🏢 Filtrar Empresa / Emitente em análise</div>',
                unsafe_allow_html=True,
            )
        with sel_col:
            st.selectbox(
                "Filtrar Empresa / Emitente em análise",
                options=opcoes_emp,
                index=0,
                label_visibility="collapsed",
                key="filtro_empresa_topo",
            )

    qtd_docs = len(df_base)
    qtd_itens = len(df_itens_base)
    valor_nf = q2(sum(to_decimal(x, ZERO) for x in df_base["valor_total_nf"].tolist())) if not df_base.empty else ZERO
    ibs_cbs_calc = (
        q2(sum(to_decimal(x, ZERO) for x in df_base["valor_ibs_cbs_esperado"].tolist())) if not df_base.empty else ZERO
    )
    qtd_docs_div = (
        int((df_base["status_auditoria"] == StatusComparacao.DIVERGENTE).sum()) if not df_base.empty else 0
    )
    qtd_itens_div = (
        int((df_itens_base["status_item"] == StatusComparacao.DIVERGENTE).sum())
        if (not df_itens_base.empty and "status_item" in df_itens_base.columns)
        else 0
    )

    st.write("")
    render_kpi_cards_5(
        qtd_docs=qtd_docs,
        qtd_itens=qtd_itens,
        valor_nf=valor_nf,
        ibs_cbs_calc=ibs_cbs_calc,
        qtd_docs_div=qtd_docs_div,
        qtd_itens_div=qtd_itens_div,
    )
    st.write("")

    (
        aba_div_reais,
        aba_cruzamento,
        aba_itens_trib,
        aba_totais_uf,
        aba_creditos_pc,
        aba_regras_exp,
        aba_importar,
        aba_excluir,
    ) = st.tabs(
        [
            "⚠️ Divergências Reais",
            "📊 Cruzamento Contábil (CNPJ/Período)",
            "🧾 Itens (PIS/COFINS/IBS/CBS)",
            "🗺️ Totais por UF",
            "💳 Créditos PIS/COFINS (XML x SPED)",
            "📌 Regras e Exportação",
            "📂 Importar XMLs",
            "🗑️ Excluir Importados",
        ]
    )

    with aba_div_reais:
        st.markdown('<div class="section-title">Divergências Reais (Documentos)</div>', unsafe_allow_html=True)
        fcol1, fcol2 = st.columns([1.0, 2.2])
        with fcol1:
            st.markdown("**Filtrar por UF**")
            ufs_disp = sorted([u for u in (df_base["uf_emitente"].dropna().unique().tolist() if not df_base.empty else []) if str(u).strip()])
            ufs_sel = st.multiselect(
                "Filtrar por UF",
                options=ufs_disp,
                default=[],
                placeholder="Escolha uma ou mais UFs...",
                label_visibility="collapsed",
                key="div_uf_multi",
            )
        with fcol2:
            st.markdown("**Buscar por documento, item, NCM, CFOP, CST ou produto**")
            busca_div = st.text_input(
                "Buscar por documento, item, NCM, CFOP, CST ou produto",
                value="",
                placeholder="Ex.: 5101, CST 01, 23099010 ou descrição...",
                label_visibility="collapsed",
                key="div_busca_txt",
            )

        df_div_docs = df_base[df_base["qtd_divergencias"] > 0].copy() if not df_base.empty else pd.DataFrame()
        if not df_div_docs.empty and ufs_sel:
            df_div_docs = df_div_docs[df_div_docs["uf_emitente"].isin(ufs_sel)]

        if not df_div_docs.empty and busca_div.strip():
            termo = busca_div.strip().lower()
            ids_match_itens = set()
            if not df_itens_base.empty:
                m_it = (
                    df_itens_base["ncm"].astype(str).str.lower().str.contains(termo, na=False, regex=False)
                    | df_itens_base["cfop"].astype(str).str.lower().str.contains(termo, na=False, regex=False)
                    | df_itens_base["descricao"].astype(str).str.lower().str.contains(termo, na=False, regex=False)
                    | df_itens_base["cst_pis"].astype(str).str.lower().str.contains(termo, na=False, regex=False)
                    | df_itens_base["cst_cofins"].astype(str).str.lower().str.contains(termo, na=False, regex=False)
                )
                ids_match_itens = set(df_itens_base.loc[m_it, "documento_id"].tolist())

            m_doc = (
                df_div_docs["numero_nf"].astype(str).str.lower().str.contains(termo, na=False, regex=False)
                | df_div_docs["nome_emitente"].astype(str).str.lower().str.contains(termo, na=False, regex=False)
                | df_div_docs["cnpj_emitente"].astype(str).str.lower().str.contains(termo, na=False, regex=False)
                | df_div_docs["resumo_auditoria"].astype(str).str.lower().str.contains(termo, na=False, regex=False)
                | df_div_docs["id"].isin(ids_match_itens)
            )
            df_div_docs = df_div_docs[m_doc]

        if df_div_docs.empty:
            st.info("Nenhuma divergência real encontrada com os filtros selecionados.")
        else:
            df_tab_div = pd.DataFrame(
                {
                    "numero_nf": df_div_docs["numero_nf"],
                    "uf": df_div_docs["uf_emitente"],
                    "emitente": df_div_docs["nome_emitente"],
                    "cnpj_emitente": df_div_docs["cnpj_emitente"],
                    "data_emissao": df_div_docs["data_emissao_fmt"],
                    "valor_nf": df_div_docs["valor_total_nf"],
                    "ibs_total": df_div_docs["valor_ibs_uf"] + df_div_docs["valor_ibs_mun"],
                    "cbs_total": df_div_docs["valor_cbs"],
                    "motivos_resumo": df_div_docs["resumo_auditoria"],
                    " ": "",
                }
            )
            st.dataframe(
                df_tab_div,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "motivos_resumo": st.column_config.TextColumn("motivos_resumo", width="large"),
                    " ": st.column_config.TextColumn(" ", width="small"),
                },
            )

            with st.expander(f"📄 Detalhe por Documento ({len(df_div_docs)} nota(s))", expanded=False):
                for _, rdoc in df_div_docs.iterrows():
                    st.markdown(
                        f"**NF {rdoc['numero_nf']}** ({rdoc['competencia']}) — {rdoc['nome_emitente']} "
                        f"({rdoc['cnpj_emitente_fmt']}) • Valor NF: **{fmt_brl(rdoc['valor_total_nf'])}** • "
                        f"IBS+CBS XML: **{fmt_brl(rdoc['valor_ibs_cbs_xml'])}** vs Esperado: **{fmt_brl(rdoc['valor_ibs_cbs_esperado'])}**"
                    )
                    st.caption(rdoc["resumo_auditoria"])

            st.write("")
            render_itens_divergencia_por_campo(usuario.id, df_div_docs)
            st.write("")

            if not df_itens_base.empty:
                df_it_div = df_itens_base[
                    df_itens_base["documento_id"].isin(df_div_docs["id"].tolist())
                    & (df_itens_base["status_item"] != StatusComparacao.CONFORME)
                ].copy()
                if not df_it_div.empty:
                    df_it_div["ibs_calculado"] = df_it_div["valor_ibs_uf_esperado"] + df_it_div["valor_ibs_mun_esperado"]
                    df_it_div["cbs_calculado"] = df_it_div["valor_cbs_esperado"]
                    df_tab_it_div = pd.DataFrame(
                        {
                            "numero_nf": df_it_div["numero_nf"],
                            "uf": df_it_div["uf_emitente"],
                            "n_item": df_it_div["n_item"],
                            "ncm": df_it_div["ncm"],
                            "cfop": df_it_div["cfop"],
                            "descricao": df_it_div["descricao"],
                            "valor_item": df_it_div["valor_bruto"],
                            "cst_pis": df_it_div["cst_pis"],
                            "valor_pis": df_it_div["valor_pis_xml"],
                            "cst_cofins": df_it_div["cst_cofins"],
                            "valor_cofins": df_it_div["valor_cofins_xml"],
                            "ibs_calculado": df_it_div["ibs_calculado"],
                            "cbs_calculado": df_it_div["cbs_calculado"],
                            "motivo_ibscbs": df_it_div["detalhe_divergencia"],
                            " ": "",
                        }
                    )
                    st.dataframe(
                        df_tab_it_div,
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            "motivo_ibscbs": st.column_config.TextColumn("motivo_ibscbs", width="large"),
                            " ": st.column_config.TextColumn(" ", width="small"),
                        },
                    )

    with aba_cruzamento:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Cruzamento Contábil (CNPJ / Período)</div>', unsafe_allow_html=True)
        if df_base.empty:
            st.info("Nenhum documento importado para cruzamento contábil.")
        else:
            cruz = (
                df_base.groupby(["cnpj_emitente", "nome_emitente", "competencia"], dropna=False)
                .agg(
                    qtd_nf=("id", "count"),
                    valor_nf=("valor_total_nf", "sum"),
                    ibs_cbs_xml=("valor_ibs_cbs_xml", "sum"),
                    ibs_cbs_esp=("valor_ibs_cbs_esperado", "sum"),
                    diferenca=("diferenca_ibs_cbs", "sum"),
                    divergencias=("qtd_divergencias", "sum"),
                )
                .reset_index()
            )
            st.dataframe(cruz, use_container_width=True, hide_index=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with aba_itens_trib:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Itens (PIS / COFINS / IBS / CBS)</div>', unsafe_allow_html=True)
        if df_itens_base.empty:
            st.info("Nenhum item disponível.")
        else:
            cols_it_all = [
                "numero_nf",
                "competencia",
                "n_item",
                "codigo_produto",
                "descricao",
                "ncm",
                "cfop",
                "valor_bruto",
                "base_calculo_esperada",
                "cst_pis",
                "valor_pis_xml",
                "valor_pis_esperado",
                "cst_cofins",
                "valor_cofins_xml",
                "valor_cofins_esperado",
                "cst_ibscbs",
                "c_class_trib",
                "valor_ibs_uf_xml",
                "valor_ibs_uf_esperado",
                "valor_ibs_mun_xml",
                "valor_ibs_mun_esperado",
                "valor_cbs_xml",
                "valor_cbs_esperado",
                "status_item",
                "detalhe_divergencia",
            ]
            st.dataframe(df_itens_base[cols_it_all], use_container_width=True, hide_index=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with aba_totais_uf:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Totais por UF</div>', unsafe_allow_html=True)
        if df_base.empty:
            st.info("Nenhum documento disponível para agrupar por UF.")
        else:
            tot_uf = (
                df_base.groupby("uf_emitente", dropna=False)
                .agg(
                    qtd_nf=("id", "count"),
                    valor_produtos=("valor_produtos", "sum"),
                    valor_nf=("valor_total_nf", "sum"),
                    ibs_uf=("valor_ibs_uf", "sum"),
                    ibs_mun=("valor_ibs_mun", "sum"),
                    cbs=("valor_cbs", "sum"),
                    ibs_cbs_esperado=("valor_ibs_cbs_esperado", "sum"),
                    diferenca=("diferenca_ibs_cbs", "sum"),
                )
                .reset_index()
            )
            st.dataframe(tot_uf, use_container_width=True, hide_index=True)
        st.markdown("</div>", unsafe_allow_html=True)

    with aba_creditos_pc:
        render_aba_creditos_pis_cofins(usuario, df_base, df_itens_base)

    with aba_regras_exp:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Regras Tributárias Cadastradas</div>', unsafe_allow_html=True)
        if regras_usuario:
            df_r = pd.DataFrame(
                [
                    {
                        "ID": r.id,
                        "Prioridade": r.prioridade,
                        "Ativa": "Sim" if r.ativa else "Não",
                        "Nome": r.nome_regra,
                        "NCM": r.ncm_prefixo or "-",
                        "CFOP": r.cfop or "-",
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
        st.markdown("</div>", unsafe_allow_html=True)

        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Nova Regra Tributária</div>', unsafe_allow_html=True)
        if not obter_info_perfil(usuario.papel)["pode_editar_regras"]:
            st.warning("🔒 Trava de perfil (CONSULTA): seu usuário possui acesso somente leitura e não pode cadastrar ou alterar regras tributárias.")
        else:
            with st.form("form_nova_regra_layout", clear_on_submit=True):
                c1, c2, c3 = st.columns(3)
                with c1:
                    nome_regra = st.text_input("Nome da regra")
                    prioridade = st.number_input("Prioridade", min_value=1, max_value=999, value=10)
                    crt_reg = st.selectbox("CRT Emitente", options=["", "1", "2", "3"], index=0)
                    regime_reg = st.selectbox("Regime Tributário", options=["", "SIMPLES", "PRESUMIDO", "REAL"], index=0)
                    cnpj_reg = st.text_input("CNPJ Emitente (opcional)")
                    ativa = st.checkbox("Ativa", value=True)
                with c2:
                    ncm_pref = st.text_input("Prefixo NCM")
                    cfop_reg = st.text_input("CFOP")
                    cst_pis_reg = st.text_input("CST PIS (opcional)")
                    cst_cof_reg = st.text_input("CST COFINS (opcional)")
                    uf_o = st.text_input("UF Origem", max_chars=2)
                    uf_d = st.text_input("UF Destino", max_chars=2)
                with c3:
                    aliq_ibs_uf = st.number_input("IBS UF (%)", min_value=0.0, max_value=100.0, value=0.10, step=0.01, format="%.4f")
                    aliq_ibs_mun = st.number_input("IBS Mun (%)", min_value=0.0, max_value=100.0, value=0.00, step=0.01, format="%.4f")
                    aliq_cbs = st.number_input("CBS (%)", min_value=0.0, max_value=100.0, value=0.90, step=0.01, format="%.4f")
                    aliq_pis = st.number_input("PIS (%)", min_value=0.0, max_value=100.0, value=1.65, step=0.01, format="%.4f")
                    aliq_cofins = st.number_input("COFINS (%)", min_value=0.0, max_value=100.0, value=7.60, step=0.01, format="%.4f")
                if st.form_submit_button("💾 Salvar Regra", type="primary"):
                    ok, msg = salvar_regra_usuario(
                        usuario.id,
                        {
                            "nome_regra": nome_regra,
                            "prioridade": prioridade,
                            "crt_emitente": crt_reg,
                            "regime_tributario": regime_reg,
                            "cnpj_emitente": cnpj_reg,
                            "cst_pis": cst_pis_reg,
                            "cst_cofins": cst_cof_reg,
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
                        },
                    )
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)
        st.markdown("</div>", unsafe_allow_html=True)

    with aba_importar:
        if not obter_info_perfil(usuario.papel)["pode_importar"]:
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.warning("🔒 Trava de perfil (CONSULTA): seu perfil possui permissão somente para consulta e exportação, não podendo importar XMLs.")
            st.markdown("</div>", unsafe_allow_html=True)
        else:
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">Importar Arquivos XML ou ZIP de NF-e</div>', unsafe_allow_html=True)
            xml_em_andamento = bool(st.session_state.get("xml_importacao_ativa", False))
            comp_input = st.text_input(
                "Competência alvo (AAAA-MM, opcional)",
                value="",
                max_chars=7,
                disabled=xml_em_andamento,
            )
            subst_dup = st.checkbox(
                "Substituir NF-e duplicada",
                value=True,
                disabled=xml_em_andamento,
            )
            uploads = st.file_uploader(
                "Selecione .xml ou .zip",
                type=["xml", "zip"],
                accept_multiple_files=True,
                disabled=xml_em_andamento,
            )
            if st.button("🚀 Importar Lote", type="primary", disabled=xml_em_andamento):
                if not uploads:
                    st.warning("Selecione ao menos um arquivo .xml ou .zip.")
                else:
                    res = None
                    avisos: List[str] = []
                    erro_importacao: Optional[str] = None
                    with OverlayXML(
                        titulo="Importando e validando XMLs...",
                        detalhe="Extraindo arquivos e validando regras fiscais. Não clique em outras opções até concluir.",
                    ) as overlay:
                        try:
                            overlay.atualizar(
                                detalhe="Extraindo arquivos XML dos pacotes enviados...",
                                progresso=0.25,
                            )
                            xmls_list, avisos = extrair_xmls_de_uploads(uploads)

                            if xmls_list:
                                overlay.atualizar(
                                    detalhe=f"Validando {len(xmls_list)} arquivo(s) XML e gravando no banco...",
                                    progresso=0.65,
                                )
                                comp_val = (
                                    comp_input.strip()
                                    if re.match(r"^\d{4}-\d{2}$", comp_input.strip())
                                    else None
                                )
                                res = importar_lote_usuario(
                                    usuario_id=usuario.id,
                                    nome_lote=", ".join(getattr(u, "name", "arquivo") for u in uploads[:3]),
                                    xmls_extraidos=xmls_list,
                                    competencia_alvo=comp_val,
                                    substituir_duplicadas=subst_dup,
                                )
                                overlay.atualizar(
                                    detalhe="Importação e validação concluídas!",
                                    progresso=1.0,
                                )
                        except Exception as exc:
                            erro_importacao = str(exc)

                    for a in avisos:
                        st.warning(a)

                    if erro_importacao:
                        st.error(f"Erro durante a importação/validação dos XMLs: {erro_importacao}")
                    elif res is not None:
                        if res["total_arquivos_xml"] == 0:
                            st.warning("Nenhum arquivo .xml válido foi encontrado na seleção.")
                        else:
                            st.success(
                                f"Importados {res['total_documentos']} documento(s) e {res['total_itens']} item(ns) "
                                f"({res['total_divergencias']} divergência(s))."
                            )
                            st.rerun()
            st.markdown("</div>", unsafe_allow_html=True)

            if not df_lotes.empty:
                st.markdown('<div class="section-card">', unsafe_allow_html=True)
                st.markdown('<div class="section-title">Lotes Importados</div>', unsafe_allow_html=True)
                st.dataframe(df_lotes, use_container_width=True, hide_index=True)
                st.markdown("</div>", unsafe_allow_html=True)

    with aba_excluir:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">🗑️ Gerenciar e Excluir XMLs / Lotes Importados</div>', unsafe_allow_html=True)
        st.caption(
            "Visualize tudo o que foi importado no seu espaço (lotes, empresas, competências e notas fiscais) "
            "e exclua seletivamente por lote, competência, empresa ou NF-e específica, ou limpe toda a base."
        )

        if df_docs_all.empty and df_lotes.empty:
            st.info("Nenhum XML ou lote importado encontrado no seu espaço até o momento.")
            st.markdown("</div>", unsafe_allow_html=True)
        else:
            qtd_lotes_imp = len(df_lotes) if not df_lotes.empty else 0
            qtd_docs_imp = len(df_docs_all) if not df_docs_all.empty else 0
            df_itens_todos_imp = (
                carregar_dataframe_itens_usuario(usuario.id, df_docs_all["id"].tolist())
                if not df_docs_all.empty
                else pd.DataFrame()
            )
            qtd_itens_imp = len(df_itens_todos_imp)
            vl_total_imp = (
                q2(sum(to_decimal(x, ZERO) for x in df_docs_all["valor_total_nf"].tolist()))
                if not df_docs_all.empty
                else ZERO
            )

            m1, m2, m3, m4 = st.columns(4)
            with m1:
                st.metric("📦 Lotes Importados", qtd_lotes_imp)
            with m2:
                st.metric("📄 NF-e / NFC-e no Banco", qtd_docs_imp)
            with m3:
                st.metric("🧾 Itens Importados", qtd_itens_imp)
            with m4:
                st.metric("💰 Valor Total Importado", fmt_brl(vl_total_imp))

            st.write("")
            st.markdown("##### 📦 Lotes Importados no Sistema")
            if df_lotes.empty:
                st.info("Nenhum registro de lote encontrado.")
            else:
                st.dataframe(df_lotes, use_container_width=True, hide_index=True)

            st.write("")
            st.markdown("##### 📄 Resumo dos XMLs Importados por Empresa e Competência")
            if not df_docs_all.empty:
                df_resumo_imp = (
                    df_docs_all.groupby(["competencia", "cnpj_emitente_fmt", "nome_emitente", "uf_emitente"], dropna=False)
                    .agg(
                        qtd_nf=("id", "count"),
                        valor_total_nf=("valor_total_nf", "sum"),
                        valor_pis=("valor_pis", "sum"),
                        valor_cofins=("valor_cofins", "sum"),
                        valor_ibs_cbs=("valor_ibs_cbs_xml", "sum"),
                        divergencias=("qtd_divergencias", "sum"),
                    )
                    .reset_index()
                    .sort_values(["competencia", "nome_emitente"], ascending=[False, True])
                )
                st.dataframe(df_resumo_imp, use_container_width=True, hide_index=True)

                with st.expander(f"🔎 Listar todas as NF-e importadas ({qtd_docs_imp} documento(s))", expanded=False):
                    cols_list_imp = [
                        c
                        for c in [
                            "id",
                            "lote_id",
                            "competencia",
                            "numero_nf",
                            "serie_nf",
                            "data_emissao_fmt",
                            "cnpj_emitente_fmt",
                            "nome_emitente",
                            "uf_emitente",
                            "valor_total_nf",
                            "status_auditoria",
                            "chave_fmt",
                        ]
                        if c in df_docs_all.columns
                    ]
                    st.dataframe(df_docs_all[cols_list_imp], use_container_width=True, hide_index=True)

            st.write("")
            if not obter_info_perfil(usuario.papel)["pode_excluir"]:
                st.warning("🔒 Trava de perfil (CONSULTA): seu perfil possui acesso somente leitura e não pode excluir documentos importados.")
            else:
                st.markdown("##### 🎯 Exclusão Seletiva (por Lote, Competência, Empresa ou NF-e)")
                f_ex1, f_ex2, f_ex3 = st.columns(3)

                lotes_opts_map: Dict[str, int] = {}
                if not df_lotes.empty:
                    for _, rl in df_lotes.iterrows():
                        lbl_l = f"Lote #{rl['id']} — {rl['nome_arquivo']} ({rl['criado_em']} | {rl['total_documentos']} NF)"
                        lotes_opts_map[lbl_l] = int(rl["id"])

                comps_disp_ex = (
                    sorted([c for c in df_docs_all["competencia"].dropna().unique().tolist() if str(c).strip()], reverse=True)
                    if not df_docs_all.empty
                    else []
                )
                emps_opts_map: Dict[str, str] = {}
                if not df_docs_all.empty:
                    for _, re_emp in df_docs_all[["cnpj_emitente", "cnpj_emitente_fmt", "nome_emitente"]].drop_duplicates().iterrows():
                        c_raw = str(re_emp["cnpj_emitente"] or "").strip()
                        if c_raw:
                            emps_opts_map[f"{re_emp['cnpj_emitente_fmt']} — {re_emp['nome_emitente']}"] = c_raw

                with f_ex1:
                    lotes_sel_ex = st.multiselect(
                        "Filtrar por Lote(s)",
                        options=list(lotes_opts_map.keys()),
                        default=[],
                        placeholder="Todos os lotes...",
                        key="ms_excluir_lotes",
                    )
                with f_ex2:
                    comps_sel_ex = st.multiselect(
                        "Filtrar por Competência(s)",
                        options=comps_disp_ex,
                        default=[],
                        placeholder="Todas as competências...",
                        key="ms_excluir_comps",
                    )
                with f_ex3:
                    emps_sel_ex = st.multiselect(
                        "Filtrar por Empresa(s) / CNPJ",
                        options=list(emps_opts_map.keys()),
                        default=[],
                        placeholder="Todas as empresas...",
                        key="ms_excluir_emps",
                    )

                docs_opts_map: Dict[str, int] = {}
                if not df_docs_all.empty:
                    df_cand_docs = df_docs_all.copy()
                    if lotes_sel_ex:
                        ids_l_cand = [lotes_opts_map[k] for k in lotes_sel_ex]
                        df_cand_docs = df_cand_docs[df_cand_docs["lote_id"].isin(ids_l_cand)]
                    if comps_sel_ex:
                        df_cand_docs = df_cand_docs[df_cand_docs["competencia"].isin(comps_sel_ex)]
                    if emps_sel_ex:
                        cnpjs_cand = [emps_opts_map[k] for k in emps_sel_ex]
                        df_cand_docs = df_cand_docs[df_cand_docs["cnpj_emitente"].isin(cnpjs_cand)]

                    for _, rd in df_cand_docs.iterrows():
                        lbl_d = (
                            f"NF {rd['numero_nf']} (Série {rd['serie_nf']}) | {rd['competencia']} | "
                            f"{rd['nome_emitente']} | {fmt_brl(rd['valor_total_nf'])}"
                        )
                        docs_opts_map[lbl_d] = int(rd["id"])

                docs_sel_ex = st.multiselect(
                    "Opcional: selecionar NF-e(s) específica(s) para excluir",
                    options=list(docs_opts_map.keys()),
                    default=[],
                    placeholder="Deixe vazio para excluir todas as notas que atendem aos filtros acima...",
                    key="ms_excluir_docs_especificos",
                )

                tem_filtro_seletivo = bool(lotes_sel_ex or comps_sel_ex or emps_sel_ex or docs_sel_ex)
                if tem_filtro_seletivo:
                    ids_lotes_alvo = [lotes_opts_map[k] for k in lotes_sel_ex]
                    cnpjs_alvo = [emps_opts_map[k] for k in emps_sel_ex]
                    ids_docs_alvo = [docs_opts_map[k] for k in docs_sel_ex]

                    df_preview_ex = df_docs_all.copy() if not df_docs_all.empty else pd.DataFrame()
                    if not df_preview_ex.empty:
                        if ids_lotes_alvo:
                            df_preview_ex = df_preview_ex[df_preview_ex["lote_id"].isin(ids_lotes_alvo)]
                        if comps_sel_ex:
                            df_preview_ex = df_preview_ex[df_preview_ex["competencia"].isin(comps_sel_ex)]
                        if cnpjs_alvo:
                            df_preview_ex = df_preview_ex[df_preview_ex["cnpj_emitente"].isin(cnpjs_alvo)]
                        if ids_docs_alvo:
                            df_preview_ex = df_preview_ex[df_preview_ex["id"].isin(ids_docs_alvo)]

                    qtd_prev = len(df_preview_ex)
                    vl_prev = (
                        q2(sum(to_decimal(x, ZERO) for x in df_preview_ex["valor_total_nf"].tolist()))
                        if qtd_prev > 0
                        else ZERO
                    )
                    st.warning(
                        f"⚠️ Seleção atual atingirá **{qtd_prev} documento(s)** (totalizando **{fmt_brl(vl_prev)}**) e seus respectivos itens."
                    )
                    conf_sel = st.checkbox(
                        f"Confirmo a exclusão permanente dos {qtd_prev} documento(s) selecionado(s).",
                        key="chk_conf_excluir_seletivo",
                    )
                    if st.button(
                        "🗑️ Excluir Selecionados",
                        type="primary",
                        disabled=(not conf_sel or (qtd_prev == 0 and not ids_lotes_alvo)),
                        key="btn_excluir_seletivos",
                    ):
                        rm_docs, rm_itens = excluir_documentos_filtrados_usuario(
                            usuario_id=usuario.id,
                            lote_ids=ids_lotes_alvo or None,
                            competencias=comps_sel_ex or None,
                            cnpjs_emitente=cnpjs_alvo or None,
                            documento_ids=ids_docs_alvo or None,
                        )
                        st.success(f"Exclusão concluída: {rm_docs} documento(s) e {rm_itens} item(ns) removidos.")
                        st.rerun()

                st.divider()
                st.markdown("##### 💥 Limpeza Total da Base Importada")
                conf = st.checkbox(
                    f"Confirmo a exclusão permanente de TODOS os meus {qtd_docs_imp} documento(s), {qtd_itens_imp} item(ns) e {qtd_lotes_imp} lote(s) importados.",
                    key="chk_conf_excluir_tudo",
                )
                if st.button("🗑️ Excluir Todos os Importados", disabled=not conf, key="btn_excluir_todos"):
                    limpar_dados_usuario(usuario.id)
                    st.success("Todos os dados importados foram removidos.")
                    st.rerun()

            st.markdown("</div>", unsafe_allow_html=True)


if __name__ == "__main__":
    main()import base64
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
        return len(regs), f"CNPJ {formatar_cnpj_cpf(cnpj)} | Competência {comp}"
    finally:
        db.close()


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

        for d in docs_parseados:
            existente = (
                db.query(DocumentoFiscal)
                .filter(
                    DocumentoFiscal.usuario_id == usuario_id,
                    DocumentoFiscal.chave_acesso == d["chave_acesso"],
                )
                .first()
            )
            if existente and not sobrescrever_chaves:
                ignorados += 1
                continue

            if existente:
                db.query(ItemFiscal).filter(ItemFiscal.documento_id == existente.id).delete()
                doc_orm = existente
                atualizados += 1
            else:
                doc_orm = DocumentoFiscal(usuario_id=usuario_id, chave_acesso=d["chave_acesso"])
                db.add(doc_orm)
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
            db.flush()

            for it in d.get("itens", []):
                db.add(
                    ItemFiscal(
                        documento_id=doc_orm.id,
                        usuario_id=usuario_id,
                        **it,
                    )
                )

        db.commit()
        return {
            "lote_id": lote.id,
            "inseridos": inseridos,
            "atualizados": atualizados,
            "ignorados": ignorados,
        }
    finally:
        db.close()


def reauditar_documentos_usuario(usuario_id: int, competencia_filtro: str = "TODAS") -> int:
    regras = _obter_regras_usuario(usuario_id)
    db = SessionLocal()
    try:
        q = db.query(DocumentoFiscal).filter(
            DocumentoFiscal.usuario_id == usuario_id,
            DocumentoFiscal.xml_raw != None,
            DocumentoFiscal.xml_raw != "",
        )
        if competencia_filtro and competencia_filtro != "TODAS":
            q = q.filter(DocumentoFiscal.competencia == competencia_filtro)
        docs = q.all()
        reauditados = 0
        for doc in docs:
            parsed = _parsear_xml_nfe_bytes(doc.xml_raw.encode("utf-8"), regras)
            if not parsed:
                continue
            db.query(ItemFiscal).filter(ItemFiscal.documento_id == doc.id).delete()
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
                db.add(ItemFiscal(documento_id=doc.id, usuario_id=usuario_id, **it))
            reauditados += 1
        db.commit()
        return reauditados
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
# INTERFACE CENTRALIZADA NO APP.PY: CONFIGURAÇÃO + IMPORTAÇÃO + AUDITORIA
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


def _render_aba_importacao(usuario_id: int, competencia_alvo: str) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">📥 Central de Importação de Arquivos (Tudo no app.py)</div>', unsafe_allow_html=True)
    st.caption(
        "Importe aqui seus lotes de NF-e/NFC-e (.xml ou .zip), arquivos do SPED Contribuições (.txt) "
        "ou planilhas de regras tributárias (.xlsx/.csv)."
    )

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


def _render_aba_regras_config(usuario_id: int) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">⚖️ Configuração de Regras Tributárias (IBS / CBS / PIS / COFINS)</div>', unsafe_allow_html=True)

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
                st.success("Regras atualizadas! Clique em 'Reauditar XMLs com Regras Atuais' na barra lateral para recalcular as notas.")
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


def _render_aba_auditoria_resultados(usuario_id: int, filtros: Dict[str, Any]) -> None:
    db = SessionLocal()
    try:
        q_docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id)
        if filtros["competencia"] != "TODAS":
            q_docs = q_docs.filter(DocumentoFiscal.competencia == filtros["competencia"])
        if filtros["cnpj"] != "TODOS":
            q_docs = q_docs.filter(DocumentoFiscal.cnpj_emitente == filtros["cnpj"])
        if filtros["status"] != "TODOS":
            q_docs = q_docs.filter(DocumentoFiscal.status_auditoria == filtros["status"])
        docs = q_docs.order_by(DocumentoFiscal.data_emissao.desc(), DocumentoFiscal.id.desc()).all()

        doc_ids = [d.id for d in docs]
        itens = (
            db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(doc_ids)).all()
            if doc_ids
            else []
        )
    finally:
        db.close()

    total_docs = len(docs)
    total_v_nf = sum(to_decimal(d.valor_total_nf, ZERO) for d in docs)
    total_ibs_cbs_xml = sum(
        to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)
        for d in docs
    )
    total_ibs_cbs_esp = sum(to_decimal(d.valor_ibs_cbs_esperado, ZERO) for d in docs)
    qtd_div = sum(1 for d in docs if d.status_auditoria == StatusComparacao.DIVERGENTE)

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

    if not docs:
        st.info("Nenhum documento encontrado para os filtros selecionados. Use a aba 'Importar Arquivos' para carregar XMLs.")
        return

    df_docs = pd.DataFrame(
        [
            {
                "NF": d.numero_nf,
                "Série": d.serie_nf,
                "Competência": d.competencia,
                "Emitente": d.nome_emitente,
                "CNPJ Emitente": formatar_cnpj_cpf(d.cnpj_emitente),
                "CRT": d.crt_emitente,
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
                "Chave de Acesso": d.chave_acesso,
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
                "CST IBS/CBS": it.cst_ibscbs,
                "IBS UF XML": it.valor_ibs_uf_xml,
                "IBS UF Esp.": it.valor_ibs_uf_esperado,
                "CBS XML": it.valor_cbs_xml,
                "CBS Esp.": it.valor_cbs_esperado,
                "Status Item": it.status_item,
                "Detalhe": it.detalhe_divergencia,
            }
            for it in itens
        ]
    )

    excel_bytes = gerar_excel_auditoria_bytes(df_docs, df_itens)
    st.download_button(
        label="📊 Exportar Relatório Completo (.xlsx)",
        data=excel_bytes,
        file_name=f"gadfiscal_auditoria_{filtros['competencia']}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.subheader("Documentos Fiscais Auditados")
    st.dataframe(df_docs, use_container_width=True, hide_index=True)

    st.subheader("Itens Fiscais e Detalhamento de Cálculo")
    st.dataframe(df_itens, use_container_width=True, hide_index=True)


def _render_aba_creditos_sped(usuario_id: int, competencia_filtro: str) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">💳 Controle de Créditos SPED Contribuições (M100 / M500 / 1100 / 1500)</div>', unsafe_allow_html=True)

    db = SessionLocal()
    try:
        q_ctrl = db.query(ControleCreditoMensal).filter(ControleCreditoMensal.usuario_id == usuario_id)
        q_reg = db.query(RegistroCreditoSped1100_1500).filter(RegistroCreditoSped1100_1500.usuario_id == usuario_id)
        if competencia_filtro != "TODAS":
            q_ctrl = q_ctrl.filter(ControleCreditoMensal.competencia == competencia_filtro)
            q_reg = q_reg.filter(RegistroCreditoSped1100_1500.competencia == competencia_filtro)
        controles = q_ctrl.order_by(ControleCreditoMensal.competencia.desc()).all()
        registros = q_reg.order_by(RegistroCreditoSped1100_1500.competencia.desc()).all()
    finally:
        db.close()

    if controles:
        df_ctrl = pd.DataFrame(
            [
                {
                    "Competência": c.competencia,
                    "CNPJ": formatar_cnpj_cpf(c.cnpj),
                    "Empresa": c.nome_empresa,
                    "Crédito PIS SPED": c.credito_pis_sped,
                    "Crédito COFINS SPED": c.credito_cofins_sped,
                    "Compensado/Utilizado": c.credito_utilizado_compensado,
                }
                for c in controles
            ]
        )
        st.dataframe(df_ctrl, use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum controle mensal de crédito SPED carregado para esta competência.")

    if registros:
        st.markdown("#### Registros 1100 (PIS) e 1500 (COFINS)")
        df_regs = pd.DataFrame(
            [
                {
                    "Tributo": r.tributo,
                    "Competência": r.competencia,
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

    st.markdown(
        f"""
        <div class="gadfiscal-banner" style="margin-bottom: 1.0rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">GADFISCAL • APP.PY MONOLÍTICO</span>
                <span class="gadfiscal-pill-amber">IBS / CBS / PIS / COFINS</span>
                <span class="gadfiscal-pill-dark">COMPETÊNCIA: {_html.escape(filtros['competencia'])}</span>
            </div>
            <h1 class="gadfiscal-title">Painel de Auditoria Fiscal</h1>
            <p class="gadfiscal-meta">Operador: <strong>{_html.escape(usuario_nome)}</strong> • Configuração, importação de XML/ZIP/SPED e auditoria unificadas.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    tab_auditoria, tab_importar, tab_regras, tab_creditos = st.tabs(
        [
            "📊 Auditoria & Divergências",
            "📥 Importar Arquivos (XML / ZIP / SPED)",
            "⚖️ Configurar Regras Tributárias",
            "💳 Créditos SPED (1100 / 1500)",
        ]
    )

    with tab_auditoria:
        _render_aba_auditoria_resultados(usuario_id, filtros)

    with tab_importar:
        _render_aba_importacao(usuario_id, filtros["competencia"])

    with tab_regras:
        _render_aba_regras_config(usuario_id)

    with tab_creditos:
        _render_aba_creditos_sped(usuario_id, filtros["competencia"])


if __name__ == "__main__":
    main()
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
        return len(regs), f"CNPJ {formatar_cnpj_cpf(cnpj)} | Competência {comp}"
    finally:
        db.close()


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

        for d in docs_parseados:
            existente = (
                db.query(DocumentoFiscal)
                .filter(
                    DocumentoFiscal.usuario_id == usuario_id,
                    DocumentoFiscal.chave_acesso == d["chave_acesso"],
                )
                .first()
            )
            if existente and not sobrescrever_chaves:
                ignorados += 1
                continue

            if existente:
                db.query(ItemFiscal).filter(ItemFiscal.documento_id == existente.id).delete()
                doc_orm = existente
                atualizados += 1
            else:
                doc_orm = DocumentoFiscal(usuario_id=usuario_id, chave_acesso=d["chave_acesso"])
                db.add(doc_orm)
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
            db.flush()

            for it in d.get("itens", []):
                db.add(
                    ItemFiscal(
                        documento_id=doc_orm.id,
                        usuario_id=usuario_id,
                        **it,
                    )
                )

        db.commit()
        return {
            "lote_id": lote.id,
            "inseridos": inseridos,
            "atualizados": atualizados,
            "ignorados": ignorados,
        }
    finally:
        db.close()


def reauditar_documentos_usuario(usuario_id: int, competencia_filtro: str = "TODAS") -> int:
    regras = _obter_regras_usuario(usuario_id)
    db = SessionLocal()
    try:
        q = db.query(DocumentoFiscal).filter(
            DocumentoFiscal.usuario_id == usuario_id,
            DocumentoFiscal.xml_raw != None,
            DocumentoFiscal.xml_raw != "",
        )
        if competencia_filtro and competencia_filtro != "TODAS":
            q = q.filter(DocumentoFiscal.competencia == competencia_filtro)
        docs = q.all()
        reauditados = 0
        for doc in docs:
            parsed = _parsear_xml_nfe_bytes(doc.xml_raw.encode("utf-8"), regras)
            if not parsed:
                continue
            db.query(ItemFiscal).filter(ItemFiscal.documento_id == doc.id).delete()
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
                db.add(ItemFiscal(documento_id=doc.id, usuario_id=usuario_id, **it))
            reauditados += 1
        db.commit()
        return reauditados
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
# INTERFACE CENTRALIZADA NO APP.PY: CONFIGURAÇÃO + IMPORTAÇÃO + AUDITORIA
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


def _render_aba_importacao(usuario_id: int, competencia_alvo: str) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">📥 Central de Importação de Arquivos (Tudo no app.py)</div>', unsafe_allow_html=True)
    st.caption(
        "Importe aqui seus lotes de NF-e/NFC-e (.xml ou .zip), arquivos do SPED Contribuições (.txt) "
        "ou planilhas de regras tributárias (.xlsx/.csv)."
    )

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


def _render_aba_regras_config(usuario_id: int) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">⚖️ Configuração de Regras Tributárias (IBS / CBS / PIS / COFINS)</div>', unsafe_allow_html=True)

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
                st.success("Regras atualizadas! Clique em 'Reauditar XMLs com Regras Atuais' na barra lateral para recalcular as notas.")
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


def _render_aba_auditoria_resultados(usuario_id: int, filtros: Dict[str, Any]) -> None:
    db = SessionLocal()
    try:
        q_docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id)
        if filtros["competencia"] != "TODAS":
            q_docs = q_docs.filter(DocumentoFiscal.competencia == filtros["competencia"])
        if filtros["cnpj"] != "TODOS":
            q_docs = q_docs.filter(DocumentoFiscal.cnpj_emitente == filtros["cnpj"])
        if filtros["status"] != "TODOS":
            q_docs = q_docs.filter(DocumentoFiscal.status_auditoria == filtros["status"])
        docs = q_docs.order_by(DocumentoFiscal.data_emissao.desc(), DocumentoFiscal.id.desc()).all()

        doc_ids = [d.id for d in docs]
        itens = (
            db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(doc_ids)).all()
            if doc_ids
            else []
        )
    finally:
        db.close()

    total_docs = len(docs)
    total_v_nf = sum(to_decimal(d.valor_total_nf, ZERO) for d in docs)
    total_ibs_cbs_xml = sum(
        to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)
        for d in docs
    )
    total_ibs_cbs_esp = sum(to_decimal(d.valor_ibs_cbs_esperado, ZERO) for d in docs)
    qtd_div = sum(1 for d in docs if d.status_auditoria == StatusComparacao.DIVERGENTE)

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

    if not docs:
        st.info("Nenhum documento encontrado para os filtros selecionados. Use a aba 'Importar Arquivos' para carregar XMLs.")
        return

    df_docs = pd.DataFrame(
        [
            {
                "NF": d.numero_nf,
                "Série": d.serie_nf,
                "Competência": d.competencia,
                "Emitente": d.nome_emitente,
                "CNPJ Emitente": formatar_cnpj_cpf(d.cnpj_emitente),
                "CRT": d.crt_emitente,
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
                "Chave de Acesso": d.chave_acesso,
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
                "CST IBS/CBS": it.cst_ibscbs,
                "IBS UF XML": it.valor_ibs_uf_xml,
                "IBS UF Esp.": it.valor_ibs_uf_esperado,
                "CBS XML": it.valor_cbs_xml,
                "CBS Esp.": it.valor_cbs_esperado,
                "Status Item": it.status_item,
                "Detalhe": it.detalhe_divergencia,
            }
            for it in itens
        ]
    )

    excel_bytes = gerar_excel_auditoria_bytes(df_docs, df_itens)
    st.download_button(
        label="📊 Exportar Relatório Completo (.xlsx)",
        data=excel_bytes,
        file_name=f"gadfiscal_auditoria_{filtros['competencia']}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.subheader("Documentos Fiscais Auditados")
    st.dataframe(df_docs, use_container_width=True, hide_index=True)

    st.subheader("Itens Fiscais e Detalhamento de Cálculo")
    st.dataframe(df_itens, use_container_width=True, hide_index=True)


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
    st.markdown('<div class="section-title">💳 Controle de Créditos SPED Contribuições (M100 / M500 / 1100 / 1500)</div>', unsafe_allow_html=True)

    db = SessionLocal()
    try:
        q_ctrl = db.query(ControleCreditoMensal).filter(ControleCreditoMensal.usuario_id == usuario_id)
        q_reg = db.query(RegistroCreditoSped1100_1500).filter(RegistroCreditoSped1100_1500.usuario_id == usuario_id)
        q_docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id)
        if competencia_filtro != "TODAS":
            q_ctrl = q_ctrl.filter(ControleCreditoMensal.competencia == competencia_filtro)
            q_reg = q_reg.filter(RegistroCreditoSped1100_1500.competencia == competencia_filtro)
            q_docs = q_docs.filter(DocumentoFiscal.competencia == competencia_filtro)
        controles = q_ctrl.order_by(ControleCreditoMensal.competencia.desc()).all()
        registros = q_reg.order_by(RegistroCreditoSped1100_1500.competencia.desc()).all()
        docs_usuario = q_docs.all()
    finally:
        db.close()

    df_conc = _montar_dataframe_conciliacao_sped(controles, registros, docs_usuario)
    if not df_conc.empty:
        st.markdown("#### Conciliação SPED Contribuições × Documentos Fiscais (XML)")
        st.dataframe(df_conc, use_container_width=True, hide_index=True)

    if controles:
        df_ctrl = pd.DataFrame(
            [
                {
                    "Competência": c.competencia,
                    "CNPJ": formatar_cnpj_cpf(c.cnpj),
                    "Empresa": c.nome_empresa,
                    "Crédito PIS SPED": c.credito_pis_sped,
                    "Crédito COFINS SPED": c.credito_cofins_sped,
                    "Compensado/Utilizado": c.credito_utilizado_compensado,
                }
                for c in controles
            ]
        )
        st.dataframe(df_ctrl, use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum controle mensal de crédito SPED carregado para esta competência.")

    if registros:
        st.markdown("#### Registros 1100 (PIS) e 1500 (COFINS)")
        df_regs = pd.DataFrame(
            [
                {
                    "Tributo": r.tributo,
                    "Competência": r.competencia,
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

    st.markdown(
        f"""
        <div class="gadfiscal-banner" style="margin-bottom: 1.0rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">GADFISCAL • APP.PY MONOLÍTICO</span>
                <span class="gadfiscal-pill-amber">IBS / CBS / PIS / COFINS</span>
                <span class="gadfiscal-pill-dark">COMPETÊNCIA: {_html.escape(filtros['competencia'])}</span>
            </div>
            <h1 class="gadfiscal-title">Painel de Auditoria Fiscal</h1>
            <p class="gadfiscal-meta">Operador: <strong>{_html.escape(usuario_nome)}</strong> • Configuração, importação de XML/ZIP/SPED e auditoria unificadas.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    tab_auditoria, tab_importar, tab_regras, tab_creditos = st.tabs(
        [
            "📊 Auditoria & Divergências",
            "📥 Importar Arquivos (XML / ZIP / SPED)",
            "⚖️ Configurar Regras Tributárias",
            "💳 Créditos SPED (1100 / 1500)",
        ]
    )

    with tab_auditoria:
        _render_aba_auditoria_resultados(usuario_id, filtros)

    with tab_importar:
        _render_aba_importacao(usuario_id, filtros["competencia"])

    with tab_regras:
        _render_aba_regras_config(usuario_id)

    with tab_creditos:
        _render_aba_creditos_sped(usuario_id, filtros["competencia"])


if __name__ == "__main__":
    main()
