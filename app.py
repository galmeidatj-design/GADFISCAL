import html as _html
import hashlib
import importlib.util
import io
import os
import re
import zipfile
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
)
from sqlalchemy.orm import declarative_base, sessionmaker

from escritorios import (
    criar_modelo_escritorio,
    garantir_estrutura_escritorios,
    inicializar_escritorio_padrao,
    obter_contexto_escritorio,
    renderizar_aba_escritorios_e_equipe,
    validar_escritorio_ativo,
)
from passaportes import (
    _garantir_colunas_passaporte,
    criar_modelos_passaporte,
    hash_credencial_passaporte,
    renderizar_aba_passaportes_mensalidades,
    renderizar_fluxo_acesso_cliente,
    renderizar_secao_troca_senha_cliente,
    verificar_passaporte_cliente,
)
from usuarios_cliente import (
    _garantir_tabela_usuario_cliente,
    autenticar_usuario_vinculado,
    criar_modelo_usuario_cliente,
    obter_limite_usuarios_cnpj,
    renderizar_aba_usuarios_empresa,
    sincronizar_gestor_inicial_cnpj,
)

try:
    from openpyxl import Workbook
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal IBS / CBS / PIS / COFINS",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

TOLERANCIA_DECIMAL = Decimal("0.02")
LIMITE_ARREDONDAMENTO = Decimal("0.05")
ZERO = Decimal("0.00")
CEM = Decimal("100")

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
        max-width: 1520px;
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
    }
    .kpi-value-blue { font-size: 1.40rem; font-weight: 800; color: #0284c7; line-height: 1.2; }
    .kpi-value-purple { font-size: 1.40rem; font-weight: 800; color: #6d28d9; line-height: 1.2; }
    .kpi-value-green { font-size: 1.40rem; font-weight: 800; color: #15803d; line-height: 1.2; }
    .kpi-value-amber { font-size: 1.40rem; font-weight: 800; color: #b45309; line-height: 1.2; }
    .kpi-value-red { font-size: 1.40rem; font-weight: 800; color: #dc2626; line-height: 1.2; }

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

    .resumo-grid-card-ok {
        background: #f0fdf4;
        border: 1.5px solid #86efac;
        border-radius: 10px;
        padding: 0.85rem 1.0rem;
        height: 100%;
    }
    .resumo-grid-title-ok {
        font-size: 0.82rem;
        font-weight: 800;
        color: #166534;
        margin-bottom: 0.45rem;
    }
    .resumo-grid-ok-txt {
        font-size: 0.82rem;
        font-weight: 500;
        color: #15803d;
    }
    .resumo-grid-card-div {
        background: #fef2f2;
        border: 1.5px solid #fca5a5;
        border-radius: 10px;
        padding: 0.85rem 1.0rem;
        height: 100%;
    }
    .resumo-grid-title-div {
        font-size: 0.82rem;
        font-weight: 800;
        color: #991b1b;
        margin-bottom: 0.45rem;
    }
    .resumo-grid-item-div {
        font-size: 0.76rem;
        line-height: 1.38;
        color: #334155;
        margin-bottom: 0.55rem;
    }
    .explicacao-box {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-left: 4px solid #0284c7;
        border-radius: 8px;
        padding: 0.8rem 1.0rem;
        margin-top: 0.5rem;
        margin-bottom: 0.75rem;
    }
    .explicacao-item {
        font-size: 0.80rem;
        line-height: 1.45;
        color: #1e293b;
        margin-bottom: 0.55rem;
        padding-bottom: 0.45rem;
        border-bottom: 1px dashed #e2e8f0;
    }
    .explicacao-item:last-child {
        margin-bottom: 0;
        padding-bottom: 0;
        border-bottom: none;
    }
    .badge-tipo {
        display: inline-block;
        padding: 0.12rem 0.48rem;
        border-radius: 5px;
        font-size: 0.70rem;
        font-weight: 700;
        margin-left: 0.35rem;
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


DATABASE_URL_RAW = _resolver_database_url()
DATABASE_URL = _normalizar_db_url(DATABASE_URL_RAW)
engine = create_engine(
    DATABASE_URL,
    pool_pre_ping=True,
    pool_recycle=300,
    future=True,
)
SessionLocal = sessionmaker(bind=engine, autoflush=False, autocommit=False, expire_on_commit=False)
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


LicencaPassaporte, MensalidadeFatura = criar_modelos_passaporte(Base)
UsuarioCliente = criar_modelo_usuario_cliente(Base)


def _hash_senha(senha: str) -> str:
    salt = _obter_config("GADFISCAL_AUTH_SALT", "gadfiscal_salt_v5_5")
    return hashlib.sha256(f"{salt}:{senha}".encode("utf-8")).hexdigest()


def _seed_dados_iniciais() -> None:
    Base.metadata.create_all(bind=engine)
    garantir_estrutura_escritorios(engine)
    _garantir_colunas_passaporte(engine)
    _garantir_tabela_usuario_cliente(engine)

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
            LicencaPassaporte,
        ],
    )

    db = SessionLocal()
    try:
        admin_email = _obter_config("GADFISCAL_ADMIN_EMAIL", "admin@gadfiscal.local")
        admin_username = _obter_config("GADFISCAL_ADMIN_USERNAME", "admin")
        admin_nome = _obter_config("GADFISCAL_ADMIN_NOME", "Administrador Fiscal")
        admin_senha = _obter_config("GADFISCAL_ADMIN_SENHA", "admin123")
        criar_passaporte_demo = _obter_config("GADFISCAL_CRIAR_PASSAPORTE_DEMO", "true").lower() != "false"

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

        if admin and criar_passaporte_demo and db.query(LicencaPassaporte).filter(LicencaPassaporte.escritorio_id == esc_matriz_id).count() == 0:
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
                    senha_passaporte_hash=hash_credencial_passaporte("PASS123"),
                    senha_usuario_hash=hash_credencial_passaporte("User@123"),
                    precisa_trocar_senha=True,
                    observacao="Passaporte de simulação inicial (Senha Passaporte: PASS123 | Senha Inicial Usuário: User@123)",
                )
            )
            db.commit()
    finally:
        db.close()


_seed_dados_iniciais()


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


def parse_dh_emi(dh_str: str) -> Tuple[Optional[datetime], str]:
    raw = (dh_str or "").strip()
    if not raw:
        return None, ""
    try:
        dt = datetime.fromisoformat(raw)
        if dt.tzinfo is not None:
            dt = dt.astimezone(timezone.utc).replace(tzinfo=None)
        return dt, dt.strftime("%Y-%m")
    except Exception:
        pass
    m = re.match(r"^(\d{4}-\d{2}-\d{2})", raw)
    if m:
        try:
            dt = datetime.fromisoformat(m.group(1) + "T00:00:00")
            return dt, dt.strftime("%Y-%m")
        except Exception:
            return None, m.group(1)[:7]
    return None, ""


def _local_name(tag: str) -> str:
    return tag.split("}", 1)[1] if "}" in tag else tag


def _find_child(elem: Optional[ET.Element], local_tag: str) -> Optional[ET.Element]:
    if elem is None:
        return None
    for ch in elem:
        if _local_name(ch.tag) == local_tag:
            return ch
    return None


def _find_children(elem: Optional[ET.Element], local_tag: str) -> List[ET.Element]:
    if elem is None:
        return []
    return [ch for ch in elem if _local_name(ch.tag) == local_tag]


def _find_descendant(elem: Optional[ET.Element], local_tag: str) -> Optional[ET.Element]:
    if elem is None:
        return None
    if _local_name(elem.tag) == local_tag:
        return elem
    for ch in elem:
        found = _find_descendant(ch, local_tag)
        if found is not None:
            return found
    return None


def _text_of(elem: Optional[ET.Element], local_tag: str) -> str:
    found = _find_child(elem, local_tag)
    return found.text.strip() if found is not None and found.text else ""


def _decimal_of(elem: Optional[ET.Element], local_tag: str) -> Optional[Decimal]:
    found = _find_child(elem, local_tag)
    if found is None or found.text is None or found.text.strip() == "":
        return None
    return to_decimal(found.text.strip(), ZERO)


def _selecionar_regra(regras: List[RegraTributaria], crt_emit: str, cfop: str, ncm: str, cnpj_emit: str = "") -> Optional[RegraTributaria]:
    ativas = [r for r in regras if r.ativa]
    ativas.sort(key=lambda r: (r.prioridade or 100, r.id or 0))
    for r in ativas:
        if r.cnpj_emitente and somente_digitos(r.cnpj_emitente) != somente_digitos(cnpj_emit):
            continue
        if r.crt_emitente and somente_digitos(r.crt_emitente) != somente_digitos(crt_emit):
            continue
        if r.cfop and somente_digitos(r.cfop) != somente_digitos(cfop):
            continue
        if r.ncm_prefixo and not somente_digitos(ncm).startswith(somente_digitos(r.ncm_prefixo)):
            continue
        return r
    return ativas[-1] if ativas else None


def _explicar_diferencas_documento(
    doc: DocumentoFiscal,
    itens_doc: List[ItemFiscal],
    regras: Optional[List[RegraTributaria]] = None,
) -> List[Dict[str, str]]:
    explicacoes: List[Dict[str, str]] = []
    regras_ativas = regras or []

    for it in itens_doc:
        regra = _selecionar_regra(
            regras_ativas,
            doc.crt_emitente or "",
            it.cfop or "",
            it.ncm or "",
            doc.cnpj_emitente or "",
        )
        nome_regra = regra.nome_regra if regra else "Regra padrão ativa"
        v_bruto = q2(to_decimal(it.valor_bruto, ZERO))
        v_base = q2(to_decimal(it.base_calculo_esperada, v_bruto))
        item_rotulo = f"Item {it.n_item} (Cód. {it.codigo_produto or '--'} | NCM {it.ncm or '--'} | CFOP {it.cfop or '--'})"

        cheques_tributo = [
            (
                "IBS_UF",
                q2(to_decimal(it.valor_ibs_uf_xml, ZERO)),
                q2(to_decimal(it.valor_ibs_uf_esperado, ZERO)),
                to_decimal(regra.aliq_ibs_uf_esperada if regra else 0, ZERO),
                "<det><imposto>...<gIBSUF><vIBSUF> / <pIBSUF>",
            ),
            (
                "IBS_Mun",
                q2(to_decimal(it.valor_ibs_mun_xml, ZERO)),
                q2(to_decimal(it.valor_ibs_mun_esperado, ZERO)),
                to_decimal(regra.aliq_ibs_mun_esperada if regra else 0, ZERO),
                "<det><imposto>...<gIBSMun><vIBSMun>",
            ),
            (
                "CBS",
                q2(to_decimal(it.valor_cbs_xml, ZERO)),
                q2(to_decimal(it.valor_cbs_esperado, ZERO)),
                to_decimal(regra.aliq_cbs_esperada if regra else 0, ZERO),
                "<det><imposto>...<gCBS><vCBS> / <pCBS>",
            ),
            (
                "PIS",
                q2(to_decimal(it.valor_pis_xml, ZERO)),
                q2(to_decimal(it.valor_pis_esperado, ZERO)),
                to_decimal(regra.aliq_pis_esperada if regra else 0, ZERO),
                "<det><imposto><PIS>...<vPIS> / <pPIS> / <CST>",
            ),
            (
                "COFINS",
                q2(to_decimal(it.valor_cofins_xml, ZERO)),
                q2(to_decimal(it.valor_cofins_esperado, ZERO)),
                to_decimal(regra.aliq_cofins_esperada if regra else 0, ZERO),
                "<det><imposto><COFINS>...<vCOFINS> / <pCOFINS> / <CST>",
            ),
        ]

        for trib, v_xml, v_esp, aliq_reg, tag_xml in cheques_tributo:
            dif = q2(v_xml - v_esp)
            abs_dif = abs(dif)
            if abs_dif > TOLERANCIA_DECIMAL or (v_esp == ZERO and v_xml > ZERO):
                base_calc = v_base if v_base > ZERO else v_bruto

                if v_esp == ZERO and v_xml > ZERO:
                    categoria_classe = "Destaque Indevido"
                    badge_css = "badge-material"
                    porque = (
                        f"A regra '{nome_regra}' espera R$ 0,00 para {trib} neste item, "
                        f"mas o XML destacou {fmt_brl(v_xml)} (possível tributação indevida ou regra diferente da aplicada no emissor)."
                    )
                elif v_xml == ZERO and v_esp > ZERO:
                    categoria_classe = "Imposto Não Destacado"
                    badge_css = "badge-sem-destaque"
                    porque = (
                        f"Imposto não destacado no XML (R$ 0,00), enquanto a regra '{nome_regra}' espera {fmt_brl(v_esp)} "
                        f"({aliq_reg:.2f}% sobre {fmt_brl(base_calc)}) — verificar CST, isenção/suspensão ou falta de destaque no item."
                    )
                elif abs_dif <= LIMITE_ARREDONDAMENTO:
                    categoria_classe = "Arredondamento (Centavos)"
                    badge_css = "badge-arred"
                    direcao = "abaixo" if dif < ZERO else "acima"
                    porque = (
                        f"Diferença de {fmt_brl(abs_dif)} ({direcao} do esperado) compatível com arredondamento decimal na emissão do XML "
                        f"frente ao cálculo exato de {aliq_reg:.2f}% sobre {fmt_brl(base_calc)}."
                    )
                else:
                    categoria_classe = "Divergência Material"
                    badge_css = "badge-material"
                    if dif < ZERO:
                        porque = (
                            f"O valor destacado no XML ({fmt_brl(v_xml)}) ficou {fmt_brl(abs_dif)} ABAIXO do esperado ({fmt_brl(v_esp)}). "
                            f"Indica alíquota efetiva menor que {aliq_reg:.2f}% no XML, base de cálculo menor que {fmt_brl(base_calc)} ou enquadramento divergente da regra '{nome_regra}'."
                        )
                    else:
                        porque = (
                            f"O valor destacado no XML ({fmt_brl(v_xml)}) ficou {fmt_brl(dif)} ACIMA do esperado ({fmt_brl(v_esp)}). "
                            f"Indica alíquota efetiva maior que {aliq_reg:.2f}% no XML, base de cálculo maior que {fmt_brl(base_calc)} ou enquadramento divergente da regra '{nome_regra}'."
                        )

                explicacoes.append(
                    {
                        "item": item_rotulo,
                        "tributo": trib,
                        "categoria_classe": categoria_classe,
                        "badge_css": badge_css,
                        "xml": fmt_brl(v_xml),
                        "esperado": fmt_brl(v_esp),
                        "diferenca": fmt_brl(dif),
                        "formula": f"{fmt_brl(base_calc)} × {aliq_reg:.2f}% = {fmt_brl(v_esp)} (Regra: {nome_regra})",
                        "onde": f"{tag_xml} e <det><prod><vProd> ({fmt_brl(v_bruto)})",
                        "porque": porque,
                    }
                )

    if not explicacoes and doc.status_auditoria == "DIVERGENTE":
        explicacoes.append(
            {
                "item": f"NF {doc.numero_nf or doc.id}",
                "tributo": "Documento / Totais",
                "categoria_classe": "Divergência Material",
                "badge_css": "badge-material",
                "xml": fmt_brl(to_decimal(doc.valor_ibs_uf, ZERO) + to_decimal(doc.valor_ibs_mun, ZERO) + to_decimal(doc.valor_cbs, ZERO)),
                "esperado": fmt_brl(doc.valor_ibs_cbs_esperado),
                "diferenca": fmt_brl(doc.diferenca_ibs_cbs),
                "formula": "Soma dos itens vs. Totais da NF-e",
                "onde": "<total><IBSCBSTot> / <ICMSTot> vs. <det>",
                "porque": doc.resumo_auditoria or "Divergência identificada nos totais do documento.",
            }
        )

    return explicacoes


def _renderizar_explicacao_diferencas(
    doc: DocumentoFiscal,
    itens_doc: List[ItemFiscal],
    regras: Optional[List[RegraTributaria]] = None,
) -> None:
    explicacoes = _explicar_diferencas_documento(doc, itens_doc, regras)
    if not explicacoes:
        return

    st.markdown("**📌 Por que e onde ocorreram as diferenças (Detalhamento por Item e Tributo)**")
    blocos_html: List[str] = []
    for exp in explicacoes:
        blocos_html.append(
            f'<div class="explicacao-item">'
            f'<strong>{_html.escape(exp["item"])} — {_html.escape(exp["tributo"])}</strong>'
            f'<span class="badge-tipo {_html.escape(exp["badge_css"])}">{_html.escape(exp["categoria_classe"])}</span><br>'
            f'XML <strong>{_html.escape(exp["xml"])}</strong> vs. Esperado <strong>{_html.escape(exp["esperado"])}</strong> '
            f'(Dif. <strong>{_html.escape(exp["diferenca"])}</strong>)<br>'
            f'• <em>Como calculado o esperado:</em> {_html.escape(exp["formula"])}<br>'
            f'• <em>Onde ocorreu:</em> {_html.escape(exp["onde"])}<br>'
            f'• <em>Motivo / Causa:</em> {_html.escape(exp["porque"])}'
            f'</div>'
        )
    st.markdown(
        f'<div class="explicacao-box">{"".join(blocos_html)}</div>',
        unsafe_allow_html=True,
    )


def _parsear_xml_nfe(xml_bytes: bytes, regras: List[RegraTributaria]) -> Optional[Dict[str, Any]]:
    try:
        texto_xml = xml_bytes.decode("utf-8-sig", errors="replace").strip()
        if not texto_xml:
            return None
        root = ET.fromstring(texto_xml.encode("utf-8"))
    except Exception:
        return None

    inf_nfe = _find_descendant(root, "infNFe")
    if inf_nfe is None:
        return None

    chave = somente_digitos(inf_nfe.attrib.get("Id", "")) or hashlib.sha256(xml_bytes).hexdigest()[:44]
    ide = _find_child(inf_nfe, "ide")
    emit = _find_child(inf_nfe, "emit")
    dest = _find_child(inf_nfe, "dest")
    total = _find_child(inf_nfe, "total")
    icms_tot = _find_child(total, "ICMSTot")
    ibscbs_tot = _find_descendant(total, "IBSCBSTot") or _find_descendant(total, "gIBSCBSTot")

    dt_emi, comp = parse_dh_emi(_text_of(ide, "dhEmi") or _text_of(ide, "dEmi"))
    cnpj_emit = somente_digitos(_text_of(emit, "CNPJ")) or somente_digitos(_text_of(emit, "CPF"))
    nome_emit = _text_of(emit, "xNome")
    uf_emit = _text_of(_find_child(emit, "enderEmit"), "UF")
    crt_emit = _text_of(emit, "CRT")
    uf_dest = _text_of(_find_child(dest, "enderDest"), "UF")

    v_prod_tot = _decimal_of(icms_tot, "vProd") or ZERO
    v_pis_tot = _decimal_of(icms_tot, "vPIS") or ZERO
    v_cofins_tot = _decimal_of(icms_tot, "vCOFINS") or ZERO
    v_nf_tot = _decimal_of(icms_tot, "vNF") or ZERO

    v_ibs_uf_doc = _decimal_of(_find_descendant(ibscbs_tot, "gIBSUF"), "vIBSUF") or ZERO
    v_ibs_mun_doc = _decimal_of(_find_descendant(ibscbs_tot, "gIBSMun"), "vIBSMun") or ZERO
    v_cbs_doc = _decimal_of(_find_descendant(ibscbs_tot, "gCBS"), "vCBS") or ZERO

    itens_out: List[Dict[str, Any]] = []
    divergencias_doc: List[str] = []
    ibs_cbs_esp_doc = ZERO

    for idx, det in enumerate(_find_children(inf_nfe, "det"), start=1):
        n_item = det.attrib.get("nItem") or str(idx)
        prod = _find_child(det, "prod")
        imposto = _find_child(det, "imposto")

        c_prod = _text_of(prod, "cProd")
        x_prod = _text_of(prod, "xProd")
        ncm = somente_digitos(_text_of(prod, "NCM"))
        cfop = somente_digitos(_text_of(prod, "CFOP"))
        v_bruto = _decimal_of(prod, "vProd") or ZERO

        pis_elem = _find_child(imposto, "PIS")
        pis_sub = next((ch for ch in pis_elem), None) if pis_elem is not None else None
        cst_pis = _text_of(pis_sub, "CST")
        aliq_pis_x = _decimal_of(pis_sub, "pPIS") or ZERO
        v_pis_x = _decimal_of(pis_sub, "vPIS") or ZERO

        cofins_elem = _find_child(imposto, "COFINS")
        cofins_sub = next((ch for ch in cofins_elem), None) if cofins_elem is not None else None
        cst_cofins = _text_of(cofins_sub, "CST")
        aliq_cofins_x = _decimal_of(cofins_sub, "pCOFINS") or ZERO
        v_cofins_x = _decimal_of(cofins_sub, "vCOFINS") or ZERO

        ibscbs_elem = _find_descendant(imposto, "IBSCBS") or _find_descendant(imposto, "gIBSCBS")
        cst_ibs = _text_of(ibscbs_elem, "CST")
        c_class = _text_of(ibscbs_elem, "cClassTrib")
        aliq_ibs_uf_x = _decimal_of(_find_descendant(ibscbs_elem, "gIBSUF"), "pIBSUF") or ZERO
        v_ibs_uf_x = _decimal_of(_find_descendant(ibscbs_elem, "gIBSUF"), "vIBSUF") or ZERO
        v_ibs_mun_x = _decimal_of(_find_descendant(ibscbs_elem, "gIBSMun"), "vIBSMun") or ZERO
        aliq_cbs_x = _decimal_of(_find_descendant(ibscbs_elem, "gCBS"), "pCBS") or ZERO
        v_cbs_x = _decimal_of(_find_descendant(ibscbs_elem, "gCBS"), "vCBS") or ZERO

        regra = _selecionar_regra(regras, crt_emit, cfop, ncm, cnpj_emit)
        a_ibs_uf_e = to_decimal(regra.aliq_ibs_uf_esperada if regra else 0, ZERO)
        a_ibs_mun_e = to_decimal(regra.aliq_ibs_mun_esperada if regra else 0, ZERO)
        a_cbs_e = to_decimal(regra.aliq_cbs_esperada if regra else 0, ZERO)
        a_pis_e = to_decimal(regra.aliq_pis_esperada if regra else 0, ZERO)
        a_cof_e = to_decimal(regra.aliq_cofins_esperada if regra else 0, ZERO)

        v_ibs_uf_e = q2((v_bruto * a_ibs_uf_e) / CEM) if a_ibs_uf_e > ZERO else ZERO
        v_ibs_mun_e = q2((v_bruto * a_ibs_mun_e) / CEM) if a_ibs_mun_e > ZERO else ZERO
        v_cbs_e = q2((v_bruto * a_cbs_e) / CEM) if a_cbs_e > ZERO else ZERO
        v_pis_e = q2((v_bruto * a_pis_e) / CEM) if a_pis_e > ZERO else ZERO
        v_cof_e = q2((v_bruto * a_cof_e) / CEM) if a_cof_e > ZERO else ZERO

        ibs_cbs_esp_doc = q2(ibs_cbs_esp_doc + v_ibs_uf_e + v_ibs_mun_e + v_cbs_e)

        motivos_it: List[str] = []
        if abs(q2(v_pis_x - v_pis_e)) > TOLERANCIA_DECIMAL or (v_pis_e == ZERO and v_pis_x > ZERO):
            motivos_it.append(f"PIS divergente: XML {fmt_brl(v_pis_x)} vs Esp. {fmt_brl(v_pis_e)}")
        if abs(q2(v_cofins_x - v_cof_e)) > TOLERANCIA_DECIMAL or (v_cof_e == ZERO and v_cofins_x > ZERO):
            motivos_it.append(f"COFINS divergente: XML {fmt_brl(v_cofins_x)} vs Esp. {fmt_brl(v_cof_e)}")
        if abs(q2(v_ibs_uf_x - v_ibs_uf_e)) > TOLERANCIA_DECIMAL or (v_ibs_uf_e == ZERO and v_ibs_uf_x > ZERO):
            motivos_it.append(f"IBS_UF divergente: XML {fmt_brl(v_ibs_uf_x)} vs Esp. {fmt_brl(v_ibs_uf_e)}")
        if abs(q2(v_ibs_mun_x - v_ibs_mun_e)) > TOLERANCIA_DECIMAL or (v_ibs_mun_e == ZERO and v_ibs_mun_x > ZERO):
            motivos_it.append(f"IBS_Mun divergente: XML {fmt_brl(v_ibs_mun_x)} vs Esp. {fmt_brl(v_ibs_mun_e)}")
        if abs(q2(v_cbs_x - v_cbs_e)) > TOLERANCIA_DECIMAL or (v_cbs_e == ZERO and v_cbs_x > ZERO):
            motivos_it.append(f"CBS divergente: XML {fmt_brl(v_cbs_x)} vs Esp. {fmt_brl(v_cbs_e)}")

        status_it = "DIVERGENTE" if motivos_it else "CONFORME"
        detalhe_it = f"Item {n_item} ({c_prod or ncm}): " + " | ".join(motivos_it) if motivos_it else ""
        if detalhe_it:
            divergencias_doc.append(detalhe_it)

        itens_out.append(
            {
                "n_item": n_item,
                "codigo_produto": c_prod,
                "descricao": x_prod,
                "ncm": ncm,
                "cfop": cfop,
                "valor_bruto": float(q2(v_bruto)),
                "base_calculo_esperada": float(q2(v_bruto)),
                "cst_pis": cst_pis,
                "aliq_pis_xml": float(q2(aliq_pis_x)),
                "valor_pis_xml": float(q2(v_pis_x)),
                "valor_pis_esperado": float(v_pis_e),
                "cst_cofins": cst_cofins,
                "aliq_cofins_xml": float(q2(aliq_cofins_x)),
                "valor_cofins_xml": float(q2(v_cofins_x)),
                "valor_cofins_esperado": float(v_cof_e),
                "cst_ibscbs": cst_ibs,
                "c_class_trib": c_class,
                "aliq_ibs_uf_xml": float(q2(aliq_ibs_uf_x)),
                "valor_ibs_uf_xml": float(q2(v_ibs_uf_x)),
                "valor_ibs_uf_esperado": float(v_ibs_uf_e),
                "valor_ibs_mun_xml": float(q2(v_ibs_mun_x)),
                "valor_ibs_mun_esperado": float(v_ibs_mun_e),
                "aliq_cbs_xml": float(q2(aliq_cbs_x)),
                "valor_cbs_xml": float(q2(v_cbs_x)),
                "valor_cbs_esperado": float(v_cbs_e),
                "status_item": status_it,
                "detalhe_divergencia": detalhe_it,
            }
        )

    ibs_cbs_xml_doc = q2(v_ibs_uf_doc + v_ibs_mun_doc + v_cbs_doc)
    if ibs_cbs_xml_doc == ZERO and itens_out:
        ibs_cbs_xml_doc = q2(
            sum(
                to_decimal(it["valor_ibs_uf_xml"], ZERO)
                + to_decimal(it["valor_ibs_mun_xml"], ZERO)
                + to_decimal(it["valor_cbs_xml"], ZERO)
                for it in itens_out
            )
        )

    status_doc = "DIVERGENTE" if divergencias_doc else "CONFORME"
    resumo_doc = " | ".join(divergencias_doc[:5]) if divergencias_doc else "Sem divergências na regra ativa."

    return {
        "chave_acesso": chave,
        "numero_nf": _text_of(ide, "nNF"),
        "serie_nf": _text_of(ide, "serie"),
        "data_emissao": dt_emi,
        "competencia": comp,
        "cnpj_emitente": cnpj_emit,
        "nome_emitente": nome_emit,
        "uf_emitente": uf_emit,
        "crt_emitente": crt_emit,
        "uf_destinatario": uf_dest,
        "valor_produtos": float(q2(v_prod_tot)),
        "valor_pis": float(q2(v_pis_tot)),
        "valor_cofins": float(q2(v_cofins_tot)),
        "valor_ibs_uf": float(q2(v_ibs_uf_doc)),
        "valor_ibs_mun": float(q2(v_ibs_mun_doc)),
        "valor_cbs": float(q2(v_cbs_doc)),
        "valor_total_nf": float(q2(v_nf_tot)),
        "valor_ibs_cbs_esperado": float(ibs_cbs_esp_doc),
        "diferenca_ibs_cbs": float(q2(ibs_cbs_xml_doc - ibs_cbs_esp_doc)),
        "status_auditoria": status_doc,
        "qtd_divergencias": len(divergencias_doc),
        "resumo_auditoria": resumo_doc,
        "xml_raw": texto_xml,
        "itens": itens_out,
    }


def _parsear_sped_efd_contribuicoes(txt_bytes: bytes) -> Dict[str, Any]:
    texto = txt_bytes.decode("latin-1", errors="replace")
    cnpj_0000 = ""
    nome_0000 = ""
    comp_0000 = ""
    cred_pis_m200 = ZERO
    cred_cofins_m200 = ZERO
    qtd_c100 = 0
    valor_c100 = ZERO

    for linha in texto.splitlines():
        partes = linha.split("|")
        if len(partes) < 3:
            continue
        reg = partes[1].strip()
        if reg == "0000":
            dt_ini = somente_digitos(partes[5] if len(partes) > 5 else "")
            if len(dt_ini) == 8:
                comp_0000 = f"{dt_ini[4:8]}-{dt_ini[2:4]}"
            nome_0000 = (partes[6] if len(partes) > 6 else "").strip()
            cnpj_0000 = somente_digitos(partes[7] if len(partes) > 7 else "")
        elif reg == "C100":
            qtd_c100 += 1
            valor_c100 = q2(valor_c100 + to_decimal(partes[12] if len(partes) > 12 else 0, ZERO))
        elif reg == "M200":
            cred_pis_m200 = q2(cred_pis_m200 + to_decimal(partes[12] if len(partes) > 12 else (partes[2] if len(partes) > 2 else 0), ZERO))
        elif reg == "M600":
            cred_cofins_m200 = q2(cred_cofins_m200 + to_decimal(partes[12] if len(partes) > 12 else (partes[2] if len(partes) > 2 else 0), ZERO))

    return {
        "cnpj": cnpj_0000,
        "nome_empresa": nome_0000,
        "competencia": comp_0000,
        "credito_pis_sped": float(cred_pis_m200),
        "credito_cofins_sped": float(cred_cofins_m200),
        "qtd_c100": qtd_c100,
        "valor_c100": float(valor_c100),
    }


def _extrair_xmls_upload(uploaded_files: List[Any]) -> List[Tuple[str, bytes]]:
    extraidos: List[Tuple[str, bytes]] = []

    def _ler_zip(nome_z: str, zbytes: bytes) -> None:
        try:
            with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    fname = info.filename
                    data = zf.read(info)
                    if fname.lower().endswith(".xml"):
                        extraidos.append((f"{nome_z}::{fname}", data))
                    elif fname.lower().endswith(".zip"):
                        _ler_zip(f"{nome_z}::{fname}", data)
        except zipfile.BadZipFile:
            pass

    for up in uploaded_files or []:
        nome = getattr(up, "name", "arquivo")
        dados = up.getvalue()
        if nome.lower().endswith(".xml"):
            extraidos.append((nome, dados))
        elif nome.lower().endswith(".zip"):
            _ler_zip(nome, dados)
    return extraidos


def _persistir_xmls(escritorio_id: int, usuario_id: int, nome_lote: str, docs_parseados: List[Dict[str, Any]]) -> Tuple[int, int]:
    db = SessionLocal()
    try:
        comps_doc = sorted({d["competencia"] for d in docs_parseados if d.get("competencia")})
        lote = LoteImportacao(
            escritorio_id=escritorio_id,
            usuario_id=usuario_id,
            nome_arquivo=nome_lote[:255],
            hash_lote=hashlib.sha256(f"{escritorio_id}:{usuario_id}:{nome_lote}:{len(docs_parseados)}:{_utcnow().isoformat()}".encode("utf-8")).hexdigest(),
            competencia_alvo=comps_doc[0] if len(comps_doc) == 1 else None,
            total_arquivos_xml=len(docs_parseados),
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
        for d in docs_parseados:
            existente = (
                db.query(DocumentoFiscal)
                .filter(
                    DocumentoFiscal.escritorio_id == escritorio_id,
                    DocumentoFiscal.chave_acesso == d["chave_acesso"],
                )
                .first()
            )
            if existente:
                doc_orm = existente
                db.query(ItemFiscal).filter(ItemFiscal.documento_id == doc_orm.id).delete(synchronize_session=False)
                atualizados += 1
            else:
                doc_orm = DocumentoFiscal(
                    escritorio_id=escritorio_id,
                    usuario_id=usuario_id,
                    chave_acesso=d["chave_acesso"],
                )
                db.add(doc_orm)
                db.flush()
                inseridos += 1

            doc_orm.usuario_id = usuario_id
            doc_orm.lote_id = lote.id
            doc_orm.numero_nf = d["numero_nf"]
            doc_orm.serie_nf = d["serie_nf"]
            doc_orm.data_emissao = d["data_emissao"]
            doc_orm.competencia = d["competencia"]
            doc_orm.cnpj_emitente = d["cnpj_emitente"]
            doc_orm.nome_emitente = d["nome_emitente"]
            doc_orm.uf_emitente = d["uf_emitente"]
            doc_orm.crt_emitente = d["crt_emitente"]
            doc_orm.uf_destinatario = d["uf_destinatario"]
            doc_orm.valor_produtos = d["valor_produtos"]
            doc_orm.valor_pis = d["valor_pis"]
            doc_orm.valor_cofins = d["valor_cofins"]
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

            for it in d.get("itens", []):
                db.add(
                    ItemFiscal(
                        escritorio_id=escritorio_id,
                        documento_id=doc_orm.id,
                        usuario_id=usuario_id,
                        **it,
                    )
                )

        db.commit()
        return inseridos, atualizados
    finally:
        db.close()


def _recalcular_auditoria_escritorio(escritorio_id: int, usuario_id: int) -> Tuple[int, List[str]]:
    db = SessionLocal()
    try:
        regras = db.query(RegraTributaria).filter(RegraTributaria.escritorio_id == escritorio_id).all()
        docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.escritorio_id == escritorio_id).all()
        alterados = 0
        bloqueios: List[str] = []
        for d in docs:
            if not d.xml_raw:
                continue
            check_p = verificar_passaporte_cliente(
                session_factory=SessionLocal,
                licenca_model=LicencaPassaporte,
                fatura_model=MensalidadeFatura,
                doc_cliente=d.cnpj_emitente or "",
                somente_digitos_fn=somente_digitos,
                formatar_doc_fn=formatar_cnpj_cpf,
                dias_tolerancia=5,
                exigir_cadastro=False,
                escritorio_id=escritorio_id,
            )
            if not check_p["permitido_operar"]:
                bloqueios.append(check_p["motivo"])
                continue
            p = _parsear_xml_nfe(d.xml_raw.encode("utf-8"), regras)
            if not p:
                continue
            d.valor_ibs_cbs_esperado = p["valor_ibs_cbs_esperado"]
            d.diferenca_ibs_cbs = p["diferenca_ibs_cbs"]
            d.status_auditoria = p["status_auditoria"]
            d.qtd_divergencias = p["qtd_divergencias"]
            d.resumo_auditoria = p["resumo_auditoria"]
            db.query(ItemFiscal).filter(ItemFiscal.documento_id == d.id).delete(synchronize_session=False)
            for it in p.get("itens", []):
                db.add(
                    ItemFiscal(
                        escritorio_id=escritorio_id,
                        documento_id=d.id,
                        usuario_id=usuario_id,
                        **it,
                    )
                )
            alterados += 1
        db.commit()
        return alterados, list(dict.fromkeys(bloqueios))
    finally:
        db.close()


def _excluir_lote_escritorio(escritorio_id: int, lote_id: int) -> None:
    db = SessionLocal()
    try:
        doc_ids = [
            r[0]
            for r in db.query(DocumentoFiscal.id).filter(
                DocumentoFiscal.escritorio_id == escritorio_id,
                DocumentoFiscal.lote_id == lote_id,
            ).all()
        ]
        if doc_ids:
            db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(doc_ids)).delete(synchronize_session=False)
        db.query(DocumentoFiscal).filter(
            DocumentoFiscal.escritorio_id == escritorio_id,
            DocumentoFiscal.lote_id == lote_id,
        ).delete(synchronize_session=False)
        db.query(LoteImportacao).filter(
            LoteImportacao.escritorio_id == escritorio_id,
            LoteImportacao.id == lote_id,
        ).delete(synchronize_session=False)
        db.commit()
    finally:
        db.close()


def _limpar_dados_escritorio(escritorio_id: int, doc_cliente_alvo: Optional[str] = None) -> int:
    db = SessionLocal()
    try:
        cnpj_limpo = somente_digitos(doc_cliente_alvo) if doc_cliente_alvo and doc_cliente_alvo != "TODOS" else ""
        if cnpj_limpo:
            docs_alvo = (
                db.query(DocumentoFiscal)
                .filter(
                    DocumentoFiscal.escritorio_id == escritorio_id,
                    DocumentoFiscal.cnpj_emitente == cnpj_limpo,
                )
                .all()
            )
            doc_ids = [d.id for d in docs_alvo]
            lote_ids = {d.lote_id for d in docs_alvo if d.lote_id}
            if doc_ids:
                db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(doc_ids)).delete(synchronize_session=False)
                db.query(DocumentoFiscal).filter(DocumentoFiscal.id.in_(doc_ids)).delete(synchronize_session=False)
            for lid in lote_ids:
                restantes = db.query(DocumentoFiscal).filter(DocumentoFiscal.lote_id == lid).count()
                if restantes == 0:
                    db.query(LoteImportacao).filter(LoteImportacao.id == lid).delete(synchronize_session=False)
            db.commit()
            return len(doc_ids)

        qtd_total = db.query(DocumentoFiscal).filter(DocumentoFiscal.escritorio_id == escritorio_id).count()
        db.query(ItemFiscal).filter(ItemFiscal.escritorio_id == escritorio_id).delete(synchronize_session=False)
        db.query(DocumentoFiscal).filter(DocumentoFiscal.escritorio_id == escritorio_id).delete(synchronize_session=False)
        db.query(LoteImportacao).filter(DocumentoFiscal.escritorio_id == escritorio_id).delete(synchronize_session=False)
        db.commit()
        return qtd_total
    finally:
        db.close()


def _renderizar_resumo_cst_aliq_motivo(docs_list: List[DocumentoFiscal], itens_list: List[ItemFiscal]) -> None:
    st.markdown("### 🔍 Itens com Divergência (Resumo por CST + Alíquota + Motivo)")
    mapa_doc = {d.id: d for d in docs_list}

    grupos_cst_cfop: Dict[str, Dict[str, Any]] = {}
    grupos_ncm: Dict[str, Dict[str, Any]] = {}
    grupos_pis: Dict[str, Dict[str, Any]] = {}
    grupos_cofins: Dict[str, Dict[str, Any]] = {}
    grupos_ibscbs: Dict[str, Dict[str, Any]] = {}

    for it in itens_list:
        doc = mapa_doc.get(it.documento_id)
        nf_lbl = f"NF {doc.numero_nf}" if doc and doc.numero_nf else (f"Doc #{it.documento_id}")
        v_bruto = to_decimal(it.valor_bruto, ZERO)
        v_pis_x = q2(to_decimal(it.valor_pis_xml, ZERO))
        v_pis_e = q2(to_decimal(it.valor_pis_esperado, ZERO))
        v_cof_x = q2(to_decimal(it.valor_cofins_xml, ZERO))
        v_cof_e = q2(to_decimal(it.valor_cofins_esperado, ZERO))

        v_ibs_uf_x = q2(to_decimal(it.valor_ibs_uf_xml, ZERO))
        v_ibs_uf_e = q2(to_decimal(it.valor_ibs_uf_esperado, ZERO))
        v_ibs_mun_x = q2(to_decimal(it.valor_ibs_mun_xml, ZERO))
        v_ibs_mun_e = q2(to_decimal(it.valor_ibs_mun_esperado, ZERO))
        v_cbs_x = q2(to_decimal(it.valor_cbs_xml, ZERO))
        v_cbs_e = q2(to_decimal(it.valor_cbs_esperado, ZERO))

        ncm_limpo = somente_digitos(it.ncm)
        if not ncm_limpo or len(ncm_limpo) != 8:
            chave_ncm = f"NCM {it.ncm or 'Vazio'} • Item {it.n_item}"
            if chave_ncm not in grupos_ncm:
                grupos_ncm[chave_ncm] = {"qtd": 0, "nfs": [], "xml": ZERO, "esp": ZERO, "dif": ZERO}
            gn = grupos_ncm[chave_ncm]
            gn["qtd"] += 1
            if nf_lbl not in gn["nfs"]:
                gn["nfs"].append(nf_lbl)
            gn["xml"] = q2(gn["xml"] + v_bruto)
            gn["esp"] = q2(gn["esp"] + v_bruto)

        cfop_limpo = somente_digitos(it.cfop)
        if not cfop_limpo or len(cfop_limpo) != 4:
            chave_cc = f"CFOP {it.cfop or 'Vazio'} • CST PIS {it.cst_pis or '--'}"
            if chave_cc not in grupos_cst_cfop:
                grupos_cst_cfop[chave_cc] = {"qtd": 0, "nfs": [], "xml": ZERO, "esp": ZERO, "dif": ZERO}
            gcc = grupos_cst_cfop[chave_cc]
            gcc["qtd"] += 1
            if nf_lbl not in gcc["nfs"]:
                gcc["nfs"].append(nf_lbl)

        if abs(q2(v_pis_x - v_pis_e)) > TOLERANCIA_DECIMAL or (v_pis_e == ZERO and v_pis_x > ZERO):
            aliq_p = q2(to_decimal(it.aliq_pis_xml, ZERO))
            cst_p = (it.cst_pis or "--").strip() or "--"
            chave_p = f"CST {cst_p} • Alíq. {aliq_p:.2f}% • Valor divergente do esperado"
            if chave_p not in grupos_pis:
                grupos_pis[chave_p] = {"qtd": 0, "nfs": [], "xml": ZERO, "esp": ZERO, "dif": ZERO}
            gp = grupos_pis[chave_p]
            gp["qtd"] += 1
            if nf_lbl not in gp["nfs"]:
                gp["nfs"].append(nf_lbl)
            gp["xml"] = q2(gp["xml"] + v_pis_x)
            gp["esp"] = q2(gp["esp"] + v_pis_e)
            gp["dif"] = q2(gp["dif"] + (v_pis_x - v_pis_e))

        if abs(q2(v_cof_x - v_cof_e)) > TOLERANCIA_DECIMAL or (v_cof_e == ZERO and v_cof_x > ZERO):
            aliq_c = q2(to_decimal(it.aliq_cofins_xml, ZERO))
            cst_c = (it.cst_cofins or "--").strip() or "--"
            chave_c = f"CST {cst_c} • Alíq. {aliq_c:.2f}% • Valor divergente do esperado"
            if chave_c not in grupos_cofins:
                grupos_cofins[chave_c] = {"qtd": 0, "nfs": [], "xml": ZERO, "esp": ZERO, "dif": ZERO}
            gc = grupos_cofins[chave_c]
            gc["qtd"] += 1
            if nf_lbl not in gc["nfs"]:
                gc["nfs"].append(nf_lbl)
            gc["xml"] = q2(gc["xml"] + v_cof_x)
            gc["esp"] = q2(gc["esp"] + v_cof_e)
            gc["dif"] = q2(gc["dif"] + (v_cof_x - v_cof_e))

        cst_i = (it.cst_ibscbs or "000").strip() or "000"
        c_cls = (it.c_class_trib or "").strip()
        c_cls_txt = f" (cClassTrib {c_cls})" if c_cls else ""

        if abs(q2(v_cbs_x - v_cbs_e)) > TOLERANCIA_DECIMAL or (v_cbs_e == ZERO and v_cbs_x > ZERO):
            aliq_cbs_i = q2(to_decimal(it.aliq_cbs_xml, ZERO))
            chave_cbs = f"CST {cst_i} • Alíq. {aliq_cbs_i:.2f}% • CBS divergente{c_cls_txt}"
            if chave_cbs not in grupos_ibscbs:
                grupos_ibscbs[chave_cbs] = {"qtd": 0, "nfs": [], "xml": ZERO, "esp": ZERO, "dif": ZERO}
            gib = grupos_ibscbs[chave_cbs]
            gib["qtd"] += 1
            if nf_lbl not in gib["nfs"]:
                gib["nfs"].append(nf_lbl)
            gib["xml"] = q2(gib["xml"] + v_cbs_x)
            gib["esp"] = q2(gib["esp"] + v_cbs_e)
            gib["dif"] = q2(gib["dif"] + (v_cbs_x - v_cbs_e))

        if abs(q2(v_ibs_uf_x - v_ibs_uf_e)) > TOLERANCIA_DECIMAL or (v_ibs_uf_e == ZERO and v_ibs_uf_x > ZERO):
            aliq_ibs_i = q2(to_decimal(it.aliq_ibs_uf_xml, ZERO))
            chave_ibs = f"CST {cst_i} • Alíq. {aliq_ibs_i:.2f}% • IBS UF divergente{c_cls_txt}"
            if chave_ibs not in grupos_ibscbs:
                grupos_ibscbs[chave_ibs] = {"qtd": 0, "nfs": [], "xml": ZERO, "esp": ZERO, "dif": ZERO}
            gib = grupos_ibscbs[chave_ibs]
            gib["qtd"] += 1
            if nf_lbl not in gib["nfs"]:
                gib["nfs"].append(nf_lbl)
            gib["xml"] = q2(gib["xml"] + v_ibs_uf_x)
            gib["esp"] = q2(gib["esp"] + v_ibs_uf_e)
            gib["dif"] = q2(gib["dif"] + (v_ibs_uf_x - v_ibs_uf_e))

        if abs(q2(v_ibs_mun_x - v_ibs_mun_e)) > TOLERANCIA_DECIMAL or (v_ibs_mun_e == ZERO and v_ibs_mun_x > ZERO):
            chave_ibsm = f"CST {cst_i} • Alíq. 0.00% • IBS Mun divergente{c_cls_txt}"
            if chave_ibsm not in grupos_ibscbs:
                grupos_ibscbs[chave_ibsm] = {"qtd": 0, "nfs": [], "xml": ZERO, "esp": ZERO, "dif": ZERO}
            gib = grupos_ibscbs[chave_ibsm]
            gib["qtd"] += 1
            if nf_lbl not in gib["nfs"]:
                gib["nfs"].append(nf_lbl)
            gib["xml"] = q2(gib["xml"] + v_ibs_mun_x)
            gib["esp"] = q2(gib["esp"] + v_ibs_mun_e)
            gib["dif"] = q2(gib["dif"] + (v_ibs_mun_x - v_ibs_mun_e))

    def _montar_card(titulo: str, dados_map: Dict[str, Dict[str, Any]]) -> str:
        t_esc = _html.escape(titulo)
        if not dados_map:
            return (
                f'<div class="resumo-grid-card-ok">'
                f'<div class="resumo-grid-title-ok">{t_esc}</div>'
                f'<div class="resumo-grid-ok-txt">Sem divergência</div>'
                f'</div>'
            )
        blocos = []
        for desc_chave, info in dados_map.items():
            nfs_str = ", ".join(info["nfs"][:4])
            if len(info["nfs"]) > 4:
                nfs_str += f" (+{len(info['nfs']) - 4})"
            linha = (
                f'<div class="resumo-grid-item-div">'
                f'{_html.escape(desc_chave)} ({info["qtd"]}x [{_html.escape(nfs_str)}]): '
                f'XML {fmt_brl(info["xml"])} | Esp. {fmt_brl(info["esp"])} | Dif. {fmt_brl(info["dif"])}'
                f'</div>'
            )
            blocos.append(linha)
        return (
            f'<div class="resumo-grid-card-div">'
            f'<div class="resumo-grid-title-div">{t_esc}</div>'
            f'{"".join(blocos)}'
            f'</div>'
        )

    c1, c2, c3, c4, c5 = st.columns(5)
    with c1:
        st.markdown(_montar_card("CST / CFOP", grupos_cst_cfop), unsafe_allow_html=True)
    with c2:
        st.markdown(_montar_card("NCM", grupos_ncm), unsafe_allow_html=True)
    with c3:
        st.markdown(_montar_card("PIS", grupos_pis), unsafe_allow_html=True)
    with c4:
        st.markdown(_montar_card("COFINS", grupos_cofins), unsafe_allow_html=True)
    with c5:
        st.markdown(_montar_card("IBS / CBS / TOTAIS", grupos_ibscbs), unsafe_allow_html=True)


def cruzar_e_agrupar_xml_sped(
    df_itens: pd.DataFrame,
    df_conciliacao_sped: pd.DataFrame,
    tolerancia_rs: float = 0.05,
) -> Dict[str, pd.DataFrame]:
    tol = to_decimal(tolerancia_rs, Decimal("0.05"))
    grupos: Dict[Tuple[str, str, str, str, str], Dict[str, Any]] = {}

    if df_itens is not None and not df_itens.empty:
        for _, it in df_itens.iterrows():
            v_pis_x = to_decimal(it.get("valor_pis_xml", 0.0), ZERO)
            v_pis_e = to_decimal(it.get("valor_pis_esperado", 0.0), ZERO)
            v_cof_x = to_decimal(it.get("valor_cofins_xml", 0.0), ZERO)
            v_cof_e = to_decimal(it.get("valor_cofins_esperado", 0.0), ZERO)
            dif_pis = q2(v_pis_x - v_pis_e)
            dif_cof = q2(v_cof_x - v_cof_e)
            impacto = q2(abs(dif_pis) + abs(dif_cof))

            motivos: List[str] = []
            if abs(dif_pis) > tol or (v_pis_e == ZERO and v_pis_x > ZERO):
                motivos.append("PIS")
            if abs(dif_cof) > tol or (v_cof_e == ZERO and v_cof_x > ZERO):
                motivos.append("COFINS")
            if not motivos:
                continue

            forn = str(it.get("fornecedor") or it.get("cnpj_emitente") or "Não informado").strip()
            chave = (
                " + ".join(motivos),
                forn,
                str(it.get("cst_pis") or "--").strip() or "--",
                str(it.get("cst_cofins") or "--").strip() or "--",
                str(it.get("cfop") or "--").strip() or "--",
            )
            if chave not in grupos:
                grupos[chave] = {
                    "Tipo Divergência": chave[0],
                    "Fornecedor / Emitente": chave[1],
                    "CST PIS": chave[2],
                    "CST COFINS": chave[3],
                    "CFOP": chave[4],
                    "Qtd. Ocorrências": 0,
                    "Dif. PIS (R$)": ZERO,
                    "Dif. COFINS (R$)": ZERO,
                    "Impacto Total (R$)": ZERO,
                }
            g = grupos[chave]
            g["Qtd. Ocorrências"] += 1
            g["Dif. PIS (R$)"] = q2(g["Dif. PIS (R$)"] + dif_pis)
            g["Dif. COFINS (R$)"] = q2(g["Dif. COFINS (R$)"] + dif_cof)
            g["Impacto Total (R$)"] = q2(g["Impacto Total (R$)"] + impacto)

    df_agrup = (
        pd.DataFrame(
            [
                {
                    **{k: v for k, v in val.items() if not isinstance(v, Decimal)},
                    "Dif. PIS (R$)": float(val["Dif. PIS (R$)"]),
                    "Dif. COFINS (R$)": float(val["Dif. COFINS (R$)"]),
                    "Impacto Total (R$)": float(val["Impacto Total (R$)"]),
                }
                for val in grupos.values()
            ]
        ).sort_values(by=["Qtd. Ocorrências", "Impacto Total (R$)"], ascending=False)
        if grupos
        else pd.DataFrame()
    )

    df_cruz = pd.DataFrame()
    if df_conciliacao_sped is not None and not df_conciliacao_sped.empty:
        df_cruz = df_conciliacao_sped.copy()
        if "Dif. (SPED - XML)" in df_cruz.columns:
            df_cruz["Abs. Dif. (R$)"] = df_cruz["Dif. (SPED - XML)"].apply(lambda x: abs(float(to_decimal(x, ZERO))))
            df_cruz = df_cruz.sort_values(by="Abs. Dif. (R$)", ascending=False).drop(columns=["Abs. Dif. (R$)"])

    return {"agrupamento_itens": df_agrup, "cruzamento_xml_sped": df_cruz}


def gerar_cobranca_cliente(
    df_pendencias: pd.DataFrame,
    nome_cliente: str,
    cnpj: str,
    competencia: str,
    prazo_envio: str = "até amanhã às 17h",
) -> Dict[str, Any]:
    cnpj_fmt = formatar_cnpj_cpf(cnpj) if cnpj and cnpj != "TODOS" else "Todos os CNPJs"
    comp_fmt = competencia if competencia and competencia != "TODAS" else "Período atual"

    if df_pendencias is None or df_pendencias.empty:
        return {
            "tem_pendencia": False,
            "msg_whatsapp": f"Olá {nome_cliente}, conferimos a competência {comp_fmt} ({cnpj_fmt}) e não há pendências abertas.",
            "msg_email": f"Assunto: Fechamento Fiscal {comp_fmt} - {nome_cliente}\n\nSem pendências abertas para {cnpj_fmt}.",
            "df_exportacao": pd.DataFrame(),
        }

    contagem = df_pendencias["categoria"].value_counts().to_dict() if "categoria" in df_pendencias.columns else {}
    impacto_total = q2(sum(to_decimal(v, ZERO) for v in df_pendencias.get("impacto_rs", pd.Series(dtype=float))))
    resumo_curto = ", ".join(f"{qtd}x {cat}" for cat, qtd in contagem.items()) or f"{len(df_pendencias)} pendência(s)"

    linhas_det = [
        f"- [{r.get('categoria', 'Pendência')}] Doc {r.get('numero_doc') or '--'} | {r.get('cliente_fornecedor') or 'N/I'}: {r.get('resumo_pendencia') or ''}"
        for _, r in df_pendencias.iterrows()
    ]
    bloco = "\n".join(linhas_det[:40])

    msg_whatsapp = (
        f"Olá {nome_cliente}, estamos no fechamento fiscal da competência {comp_fmt} ({cnpj_fmt}).\n"
        f"Precisamos do retorno {prazo_envio}:\n"
        f"• Pendências: {resumo_curto}\n"
        f"• Impacto mapeado: {fmt_brl(impacto_total)}"
    )
    msg_email = (
        f"Assunto: Pendências de Fechamento Fiscal - {nome_cliente} ({comp_fmt})\n\n"
        f"Olá {nome_cliente},\n\n"
        f"Identificamos pendências para o fechamento da competência {comp_fmt} ({cnpj_fmt}):\n"
        f"- Resumo: {resumo_curto}\n"
        f"- Impacto mapeado: {fmt_brl(impacto_total)}\n\n"
        f"Itens:\n{bloco}\n\n"
        f"Retorno {prazo_envio}."
    )
    return {
        "tem_pendencia": True,
        "msg_whatsapp": msg_whatsapp,
        "msg_email": msg_email,
        "df_exportacao": df_pendencias.copy(),
    }


def _exportar_xlsx(abas: Dict[str, pd.DataFrame]) -> bytes:
    buf = io.BytesIO()
    if OPENPYXL_AVAILABLE:
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            for nome_aba, df in abas.items():
                seguro = re.sub(r"[\\/*?:\[\]]", "_", nome_aba)[:31] or "Dados"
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


def _autenticar(login_txt: str, senha_txt: str) -> Optional[Usuario]:
    l = (login_txt or "").strip().lower()
    if not l or not senha_txt:
        return None
    db = SessionLocal()
    try:
        u = db.query(Usuario).filter(((Usuario.username == l) | (Usuario.email == l)), Usuario.ativo == True).first()
        return u if u and u.senha_hash == _hash_senha(senha_txt) else None
    finally:
        db.close()


def _ativar_sessao_cliente(dados_passaporte: Dict[str, Any]) -> None:
    db = SessionLocal()
    try:
        esc_id_cli = int(dados_passaporte.get("escritorio_id") or 1)
        admin = (
            db.query(Usuario)
            .filter(Usuario.escritorio_id == esc_id_cli, Usuario.papel == "ADMIN")
            .order_by(Usuario.id.asc())
            .first()
        )
        if not admin:
            admin = db.query(Usuario).filter(Usuario.papel == "ADMIN").order_by(Usuario.id.asc()).first()
        uid = admin.id if admin else 1
    finally:
        db.close()

    st.session_state["usuario_id"] = uid
    st.session_state["escritorio_id"] = esc_id_cli
    st.session_state["usuario_nome"] = f"{dados_passaporte.get('nome_cliente', 'Cliente')} ({formatar_cnpj_cpf(dados_passaporte.get('doc_cliente', ''))})"
    st.session_state["usuario_papel"] = "CLIENTE"
    st.session_state["cliente_doc_autenticado"] = dados_passaporte.get("doc_cliente", "")
    st.session_state["cliente_passaporte_codigo"] = dados_passaporte.get("codigo_passaporte", "")
    _doc_cli_sess = somente_digitos(dados_passaporte.get("doc_cliente", ""))
    if _doc_cli_sess:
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
            nome_cliente=str(dados_passaporte.get("nome_cliente") or "Gestor da Empresa"),
            somente_digitos_fn=somente_digitos,
            limite_usuarios=_lim_cli_sess,
        )
    st.rerun()


def _tela_login() -> None:
    st.markdown(
        """
        <div class="gadfiscal-banner" style="margin-bottom: 1.2rem;">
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

    qp_modo = str(st.query_params.get("modo", "")).strip().lower()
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
                        usr_cli = autenticar_usuario_vinculado(
                            session_factory=SessionLocal,
                            usuario_cliente_model=UsuarioCliente,
                            login_ou_email=login_usr_in,
                            senha=senha_usr_in,
                        )
                        if not usr_cli:
                            st.error("Usuário ou senha inválidos (ou usuário inativo).")
                        else:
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
                                if not check_p["permitido_operar"]:
                                    st.error(check_p["motivo"])
                                else:
                                    db_a = SessionLocal()
                                    try:
                                        adm = (
                                            db_a.query(Usuario)
                                            .filter(Usuario.escritorio_id == esc_u, Usuario.papel == "ADMIN")
                                            .order_by(Usuario.id.asc())
                                            .first()
                                        )
                                        if not adm:
                                            adm = db_a.query(Usuario).filter(Usuario.papel == "ADMIN").order_by(Usuario.id.asc()).first()
                                        uid_base = adm.id if adm else 1
                                    finally:
                                        db_a.close()
                                    st.session_state["usuario_id"] = uid_base
                                    st.session_state["escritorio_id"] = esc_u
                                    st.session_state["usuario_nome"] = f"{usr_cli.nome} ({formatar_cnpj_cpf(doc_u)})"
                                    st.session_state["usuario_papel"] = "CLIENTE"
                                    st.session_state["cliente_doc_autenticado"] = doc_u
                                    st.session_state["cliente_papel_empresa"] = usr_cli.papel_empresa
                                    st.rerun()


def main() -> None:
    if "usuario_id" not in st.session_state:
        _tela_login()
        return

    usuario_id = int(st.session_state["usuario_id"])
    escritorio_id = int(st.session_state.get("escritorio_id") or 1)
    usuario_nome = st.session_state.get("usuario_nome", "Auditor")
    usuario_papel = st.session_state.get("usuario_papel", "AUDITOR")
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

    db = SessionLocal()
    try:
        q_docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.escritorio_id == escritorio_id)
        if cliente_doc_restrito:
            q_docs = q_docs.filter(DocumentoFiscal.cnpj_emitente == cliente_doc_restrito)
        docs = q_docs.order_by(DocumentoFiscal.id.desc()).all()

        doc_ids = [d.id for d in docs]
        itens = db.query(ItemFiscal).filter(ItemFiscal.escritorio_id == escritorio_id, ItemFiscal.documento_id.in_(doc_ids)).all() if doc_ids else []

        q_ctrl = db.query(ControleCreditoMensal).filter(ControleCreditoMensal.escritorio_id == escritorio_id)
        if cliente_doc_restrito:
            q_ctrl = q_ctrl.filter(ControleCreditoMensal.cnpj == cliente_doc_restrito)
        controles = q_ctrl.order_by(ControleCreditoMensal.id.desc()).all()

        regras = (
            db.query(RegraTributaria)
            .filter(RegraTributaria.escritorio_id == escritorio_id)
            .order_by(RegraTributaria.prioridade.asc())
            .all()
        )
        lotes = (
            db.query(LoteImportacao)
            .filter(LoteImportacao.escritorio_id == escritorio_id)
            .order_by(LoteImportacao.id.desc())
            .all()
        )
        q_emp = db.query(EmpresaCadastro).filter(EmpresaCadastro.escritorio_id == escritorio_id)
        if cliente_doc_restrito:
            q_emp = q_emp.filter(EmpresaCadastro.cnpj == cliente_doc_restrito)
        empresas_cad = q_emp.order_by(EmpresaCadastro.id.desc()).all()

        q_r11 = db.query(RegistroCredito1100_1500).filter(RegistroCredito1100_1500.escritorio_id == escritorio_id)
        if cliente_doc_restrito:
            q_r11 = q_r11.filter(RegistroCredito1100_1500.cnpj == cliente_doc_restrito)
        regs_1100_1500 = q_r11.order_by(RegistroCredito1100_1500.id.desc()).all()
    finally:
        db.close()

    with st.sidebar:
        st.markdown("### ⚙️ Filtros e Sessão")
        st.caption(f"🏢 {ctx_escritorio.get('razao_social')} ({ctx_escritorio.get('codigo_escritorio')})")
        comps = ["TODAS"] + sorted({d.competencia for d in docs if d.competencia}, reverse=True)
        comp_sel = st.selectbox("Competência", comps)

        cnpjs_carteira = sorted(
            {somente_digitos(d.cnpj_emitente) for d in docs if somente_digitos(d.cnpj_emitente)}
            | {somente_digitos(e.cnpj) for e in empresas_cad if somente_digitos(e.cnpj)}
        )
        cnpjs_opcoes = [cliente_doc_restrito] if cliente_doc_restrito else (["TODOS"] + cnpjs_carteira)
        cnpj_sel = st.selectbox(
            "Cliente (CPF / CNPJ)",
            cnpjs_opcoes,
            format_func=lambda x: "TODOS" if x == "TODOS" else formatar_cnpj_cpf(x),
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
            if st_cli_side["tem_passaporte"]:
                if st_cli_side["permitido_operar"]:
                    st.success(st_cli_side["motivo"])
                else:
                    st.warning(st_cli_side["motivo"])
        status_sel = st.selectbox("Status Auditoria", ["TODOS", "CONFORME", "DIVERGENTE"])
        busca_txt = st.text_input("Buscar NF / Emitente / NCM / CFOP", value="").strip().lower()
        st.divider()
        if st.button("🔄 Recalcular Auditoria", use_container_width=True):
            qtd_rec, bloq_rec = _recalcular_auditoria_escritorio(escritorio_id, usuario_id)
            if bloq_rec:
                st.warning("Alguns documentos não foram recalculados por passaporte/mensalidade:\n- " + "\n- ".join(bloq_rec))
            st.success(f"Auditoria recalculada em {qtd_rec} documento(s).")
            st.rerun()
        with st.expander("🧹 Manutenção de Dados"):
            alvo_limpeza = st.selectbox(
                "Escopo da Limpeza",
                ["TODOS"] + cnpjs_carteira,
                format_func=lambda x: "Todo o Escritório" if x == "TODOS" else f"Apenas {formatar_cnpj_cpf(x)}",
                key="escopo_limpeza_cpf_cnpj",
            )
            if st.button("Limpar Docs e Lotes", use_container_width=True):
                qtd_rem = _limpar_dados_escritorio(escritorio_id, doc_cliente_alvo=alvo_limpeza)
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
                "cli_etapa",
                "cli_passaporte_ctx",
            ]:
                st.session_state.pop(k, None)
            st.rerun()

    docs_f = docs
    if comp_sel != "TODAS":
        docs_f = [d for d in docs_f if d.competencia == comp_sel]
    if cnpj_sel != "TODOS":
        docs_f = [d for d in docs_f if somente_digitos(d.cnpj_emitente) == somente_digitos(cnpj_sel)]
    if status_sel != "TODOS":
        docs_f = [d for d in docs_f if d.status_auditoria == status_sel]
    if busca_txt:
        docs_f = [
            d
            for d in docs_f
            if busca_txt in (d.numero_nf or "").lower()
            or busca_txt in (d.nome_emitente or "").lower()
            or busca_txt in (d.cnpj_emitente or "").lower()
            or busca_txt in (d.chave_acesso or "").lower()
        ]

    ids_f = {d.id for d in docs_f}
    itens_f = [it for it in itens if it.documento_id in ids_f]
    if busca_txt and not docs_f:
        itens_f = [
            it
            for it in itens
            if busca_txt in (it.descricao or "").lower()
            or busca_txt in (it.ncm or "").lower()
            or busca_txt in (it.cfop or "").lower()
        ]

    total_docs = len(docs_f)
    total_nf = sum(to_decimal(d.valor_total_nf, ZERO) for d in docs_f)
    total_ibs_cbs_xml = sum(
        to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)
        for d in docs_f
    )
    total_ibs_cbs_esp = sum(to_decimal(d.valor_ibs_cbs_esperado, ZERO) for d in docs_f)
    qtd_div = sum(1 for d in docs_f if d.status_auditoria == "DIVERGENTE")

    esc_pill = f"{ctx_escritorio.get('codigo_escritorio')} • {ctx_escritorio.get('razao_social')}"
    st.markdown(
        f"""
        <div class="gadfiscal-banner" style="margin-bottom: 0.9rem;">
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

    st.markdown("<br>", unsafe_allow_html=True)

    nomes_abas = [
        "📊 Visão Geral",
        "🧾 Auditoria de Itens",
        "⚠️ Divergências e Checklist",
        "💳 Cruzamento XML × SPED",
        "📣 Cobrança e Causa Raiz",
        "📂 Importar XMLs / SPED",
        "📌 Regras Tributárias",
        "📦 Lotes e Exportação",
    ]
    mostrar_aba_usuarios_cli = usuario_papel == "CLIENTE" and bool(cliente_doc_restrito)
    if mostrar_aba_usuarios_cli:
        nomes_abas.append("👤 Usuários da Empresa")
    if usuario_papel == "ADMIN":
        nomes_abas.append("🏢 Escritórios e Equipe" if is_super_admin else "👥 Equipe do Escritório")
        nomes_abas.append("🎟️ Passaportes e Mensalidades")

    abas = st.tabs(nomes_abas)
    idx_aba_extra = 8
    if mostrar_aba_usuarios_cli:
        with abas[idx_aba_extra]:
            renderizar_aba_usuarios_empresa(
                session_factory=SessionLocal,
                usuario_cliente_model=UsuarioCliente,
                escritorio_id=escritorio_id,
                doc_cliente=cliente_doc_restrito,
                nome_empresa=usuario_nome,
                licenca_model=LicencaPassaporte,
                somente_digitos_fn=somente_digitos,
                formatar_doc_fn=formatar_cnpj_cpf,
            )
        idx_aba_extra += 1

    with abas[0]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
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

            opcoes_doc = {f"NF {d.numero_nf or d.id} — {d.nome_emitente or formatar_cnpj_cpf(d.cnpj_emitente)} ({d.status_auditoria})": d for d in docs_f}
            sel_doc_lbl = st.selectbox("Inspecionar Documento Selecionado", list(opcoes_doc.keys()))
            doc_ins = opcoes_doc[sel_doc_lbl]
            itens_doc = [it for it in itens if it.documento_id == doc_ins.id]
            with st.expander(f"🔍 Detalhes e Itens da NF {doc_ins.numero_nf} (Chave: {doc_ins.chave_acesso})", expanded=doc_ins.status_auditoria == "DIVERGENTE"):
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
                if doc_ins.xml_raw:
                    st.code(doc_ins.xml_raw[:4000], language="xml")
        else:
            st.info("Nenhum documento encontrado para o filtro atual.")
        st.markdown("</div>", unsafe_allow_html=True)

    with abas[1]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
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
        st.markdown("</div>", unsafe_allow_html=True)

    with abas[2]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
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
        st.markdown("<br>", unsafe_allow_html=True)
        _renderizar_resumo_cst_aliq_motivo(docs_f, itens_f)
        st.markdown("<br>", unsafe_allow_html=True)
        st.info("Dica: utilize a aba **📣 Cobrança e Causa Raiz** para agrupar ocorrências por causa raiz e gerar mensagens de cobrança via WhatsApp ou E-mail.")
        st.markdown("</div>", unsafe_allow_html=True)

    with abas[3]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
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

        with st.expander("🏢 Carteira de Clientes / Empresas do Escritório", expanded=False):
            if empresas_cad:
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "ID": e.id,
                                "CPF/CNPJ": formatar_cnpj_cpf(e.cnpj),
                                "Razão Social / Nome": e.razao_social,
                                "Regime": e.regime,
                                "Observação": e.observacao,
                            }
                            for e in empresas_cad
                        ]
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
            with st.form("form_cad_empresa_v412"):
                ce1, ce2, ce3 = st.columns(3)
                emp_cnpj_in = ce1.text_input("CPF / CNPJ do Cliente", value="")
                emp_razao_in = ce2.text_input("Razão Social / Nome", value="")
                emp_regime_in = ce3.text_input("Regime Tributário", value="Lucro Real")
                emp_obs_in = st.text_input("Observação do Cliente", value="")
                if st.form_submit_button("Salvar Cliente na Carteira", type="primary"):
                    cnpj_limpo_e = somente_digitos(emp_cnpj_in)
                    if cnpj_limpo_e and emp_razao_in.strip():
                        db_ec = SessionLocal()
                        try:
                            existente_ec = (
                                db_ec.query(EmpresaCadastro)
                                .filter(EmpresaCadastro.escritorio_id == escritorio_id, EmpresaCadastro.cnpj == cnpj_limpo_e)
                                .first()
                            )
                            if existente_ec:
                                existente_ec.razao_social = emp_razao_in.strip()
                                existente_ec.regime = emp_regime_in.strip()
                                existente_ec.observacao = emp_obs_in.strip()
                            else:
                                db_ec.add(
                                    EmpresaCadastro(
                                        escritorio_id=escritorio_id,
                                        usuario_id=usuario_id,
                                        cnpj=cnpj_limpo_e,
                                        razao_social=emp_razao_in.strip(),
                                        regime=emp_regime_in.strip(),
                                        observacao=emp_obs_in.strip(),
                                    )
                                )
                            db_ec.commit()
                        finally:
                            db_ec.close()
                        st.success("Cliente salvo na carteira do escritório.")
                        st.rerun()
                    else:
                        st.warning("Informe o CPF/CNPJ e a Razão Social do cliente.")

        with st.expander("➕ Lançar / Atualizar Controle Mensal de Crédito (PIS / COFINS)", expanded=False):
            with st.form("form_ctrl_sped"):
                fc1, fc2, fc3 = st.columns(3)
                c_comp = fc1.text_input("Competência (AAAA-MM)", value=comp_sel if comp_sel != "TODAS" else "2026-09")
                c_cnpj = fc2.text_input("CNPJ / CPF", value=cnpj_sel if cnpj_sel != "TODOS" else "")
                c_emp = fc3.text_input("Empresa", value=mapa_empresas_nome.get(somente_digitos(cnpj_sel), ""))
                fc4, fc5, fc6 = st.columns(3)
                c_pis = fc4.number_input("Crédito PIS SPED (R$)", min_value=0.0, step=10.0, format="%.2f")
                c_cof = fc5.number_input("Crédito COFINS SPED (R$)", min_value=0.0, step=10.0, format="%.2f")
                c_uti = fc6.number_input("Crédito Utilizado / Compensado (R$)", min_value=0.0, step=10.0, format="%.2f")
                c_obs = st.text_input("Observação", value="")
                if st.form_submit_button("Salvar Controle SPED", type="primary"):
                    cnpj_c = somente_digitos(c_cnpj)
                    comp_c = c_comp.strip()
                    if comp_c and cnpj_c:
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
                reg_cnpj = r11_3.text_input("CNPJ", value=cnpj_sel if cnpj_sel != "TODOS" else "", key="r11_cnpj")
                reg_per = r11_4.text_input("Per. Apuração (MMAAAA)", value="", key="r11_per")
                r11_5, r11_6, r11_7, r11_8 = st.columns(4)
                reg_orig = r11_5.text_input("Origem Crédito (01/02)", value="01", key="r11_orig")
                reg_apur = r11_6.number_input("Crédito Apurado (R$)", min_value=0.0, step=10.0, format="%.2f", key="r11_apur")
                reg_util = r11_7.number_input("Crédito Utilizado (R$)", min_value=0.0, step=10.0, format="%.2f", key="r11_util")
                reg_obs = r11_8.text_input("Observação", value="", key="r11_obs")
                if st.form_submit_button("Salvar Registro 1100 / 1500", type="primary"):
                    cnpj_r11 = somente_digitos(reg_cnpj)
                    if reg_comp.strip() and cnpj_r11:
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

        st.markdown("</div>", unsafe_allow_html=True)

    with abas[4]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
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
                st.code(pacote_cr["msg_whatsapp"], language=None)
            with c_em:
                st.markdown("**Mensagem E-mail**")
                st.code(pacote_cr["msg_email"], language=None)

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
        res_cr = cruzar_e_agrupar_xml_sped(df_it_cr, pd.DataFrame(), tolerancia_rs=float(tol_cruz_cr))
        if not res_cr["agrupamento_itens"].empty:
            st.markdown("**Agrupamento por Causa Raiz (Fornecedor × CST PIS/COFINS × CFOP)**")
            st.dataframe(res_cr["agrupamento_itens"], use_container_width=True, hide_index=True)
        else:
            st.info("Sem divergências de PIS/COFINS nos itens para agrupar por causa raiz neste recorte.")

        if divs_cr:
            resumo_motivos: Dict[str, Dict[str, Any]] = {}
            for d in divs_cr:
                motivo = (d.resumo_auditoria or "Divergência não especificada").strip()
                if motivo not in resumo_motivos:
                    resumo_motivos[motivo] = {"Motivo / Resumo": motivo, "Qtd. Docs": 0, "Impacto IBS/CBS (R$)": ZERO}
                resumo_motivos[motivo]["Qtd. Docs"] += 1
                resumo_motivos[motivo]["Impacto IBS/CBS (R$)"] = q2(resumo_motivos[motivo]["Impacto IBS/CBS (R$)"] + abs(to_decimal(d.diferenca_ibs_cbs, ZERO)))
            df_mot = pd.DataFrame(
                [
                    {
                        "Motivo / Resumo": v["Motivo / Resumo"],
                        "Qtd. Docs": v["Qtd. Docs"],
                        "Impacto IBS/CBS (R$)": float(v["Impacto IBS/CBS (R$)"]),
                    }
                    for v in resumo_motivos.values()
                ]
            ).sort_values(by=["Qtd. Docs", "Impacto IBS/CBS (R$)"], ascending=False)
            st.markdown("**Agrupamento por Resumo de Divergência nos Documentos**")
            st.dataframe(df_mot, use_container_width=True, hide_index=True)

        st.markdown("</div>", unsafe_allow_html=True)

    with abas[5]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Importar XMLs / ZIPs e SPED EFD-Contribuições</div>', unsafe_allow_html=True)
        col_u1, col_u2 = st.columns(2)
        with col_u1:
            st.markdown("#### XML / ZIP de NF-e ou NFC-e")
            ups = st.file_uploader("Selecione arquivos .xml ou .zip", type=["xml", "zip"], accept_multiple_files=True, key="up_xml_zip")
            if st.button("Importar e Auditar XMLs", type="primary", disabled=not ups):
                extraidos = _extrair_xmls_upload(ups)
                parsed_ok = []
                bloqueados_xml = []
                for _, b in extraidos:
                    p = _parsear_xml_nfe(b, regras)
                    if p:
                        check_doc = verificar_passaporte_cliente(
                            session_factory=SessionLocal,
                            licenca_model=LicencaPassaporte,
                            fatura_model=MensalidadeFatura,
                            doc_cliente=p.get("cnpj_emitente") or "",
                            somente_digitos_fn=somente_digitos,
                            formatar_doc_fn=formatar_cnpj_cpf,
                            dias_tolerancia=5,
                            exigir_cadastro=False,
                            escritorio_id=escritorio_id,
                        )
                        if not check_doc["permitido_operar"]:
                            bloqueados_xml.append(check_doc["motivo"])
                        else:
                            parsed_ok.append(p)
                if bloqueados_xml:
                    st.error("Documentos bloqueados por passaporte/mensalidade:\n- " + "\n- ".join(dict.fromkeys(bloqueados_xml)))
                if parsed_ok:
                    ins, upd = _persistir_xmls(
                        escritorio_id,
                        usuario_id,
                        ups[0].name if len(ups) == 1 else f"Lote ({len(ups)} arq.)",
                        parsed_ok,
                    )
                    st.success(f"Importado com sucesso! Novas: {ins} | Atualizadas: {upd}")
                    st.rerun()
                elif not bloqueados_xml:
                    st.warning("Nenhum XML de NF-e/NFC-e válido encontrado.")
        with col_u2:
            st.markdown("#### Arquivo SPED EFD-Contribuições (.txt)")
            sped_up = st.file_uploader("Selecione arquivo SPED (.txt)", type=["txt"], accept_multiple_files=False, key="up_sped_txt")
            if st.button("Processar SPED e Salvar Controle", disabled=not sped_up):
                info_s = _parsear_sped_efd_contribuicoes(sped_up.getvalue())
                st.json(info_s)
                if info_s.get("cnpj") and info_s.get("competencia"):
                    check_sp = verificar_passaporte_cliente(
                        session_factory=SessionLocal,
                        licenca_model=LicencaPassaporte,
                        fatura_model=MensalidadeFatura,
                        doc_cliente=info_s["cnpj"],
                        somente_digitos_fn=somente_digitos,
                        formatar_doc_fn=formatar_cnpj_cpf,
                        dias_tolerancia=5,
                        exigir_cadastro=False,
                        escritorio_id=escritorio_id,
                    )
                    if not check_sp["permitido_operar"]:
                        st.error(check_sp["motivo"])
                    else:
                        db_sp = SessionLocal()
                        try:
                            db_sp.add(
                                ControleCreditoMensal(
                                    escritorio_id=escritorio_id,
                                    usuario_id=usuario_id,
                                    competencia=info_s["competencia"],
                                    cnpj=info_s["cnpj"],
                                    nome_empresa=info_s.get("nome_empresa") or sped_up.name,
                                    credito_pis_sped=float(info_s.get("credito_pis_sped", 0.0)),
                                    credito_cofins_sped=float(info_s.get("credito_cofins_sped", 0.0)),
                                    observacao=f"Importado de {sped_up.name} (C100: {info_s.get('qtd_c100', 0)})",
                                )
                            )
                            db_sp.commit()
                        finally:
                            db_sp.close()
                        st.success("Créditos do SPED salvos no controle mensal.")
                        st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

    with abas[6]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Regras Tributárias do Escritório</div>', unsafe_allow_html=True)
        if regras:
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "ID": r.id,
                            "Nome": r.nome_regra,
                            "Ativa": r.ativa,
                            "Prioridade": r.prioridade,
                            "CNPJ": formatar_cnpj_cpf(r.cnpj_emitente),
                            "CRT": r.crt_emitente,
                            "CFOP": r.cfop,
                            "NCM Prefixo": r.ncm_prefixo,
                            "IBS UF (%)": r.aliq_ibs_uf_esperada,
                            "IBS Mun (%)": r.aliq_ibs_mun_esperada,
                            "CBS (%)": r.aliq_cbs_esperada,
                            "PIS (%)": r.aliq_pis_esperada,
                            "COFINS (%)": r.aliq_cofins_esperada,
                        }
                        for r in regras
                    ]
                ),
                use_container_width=True,
                hide_index=True,
            )

            reg_map = {f"#{r.id} — {r.nome_regra}": r for r in regras}
            reg_sel_lbl = st.selectbox("Selecionar Regra para Alternar Status ou Excluir", list(reg_map.keys()))
            reg_sel = reg_map[reg_sel_lbl]
            ra1, ra2 = st.columns(2)
            if ra1.button("Ativar / Desativar Regra", use_container_width=True):
                db_re = SessionLocal()
                try:
                    obj = db_re.query(RegraTributaria).filter(RegraTributaria.id == reg_sel.id, RegraTributaria.escritorio_id == escritorio_id).first()
                    if obj:
                        obj.ativa = not bool(obj.ativa)
                        db_re.commit()
                finally:
                    db_re.close()
                st.rerun()
            if ra2.button("Excluir Regra", use_container_width=True):
                db_rd = SessionLocal()
                try:
                    db_rd.query(RegraTributaria).filter(RegraTributaria.id == reg_sel.id, RegraTributaria.escritorio_id == escritorio_id).delete(synchronize_session=False)
                    db_rd.commit()
                finally:
                    db_rd.close()
                st.rerun()

        st.divider()
        st.markdown("#### Nova Regra Tributária")
        with st.form("form_nova_regra"):
            r1, r2, r3 = st.columns(3)
            nome_r = r1.text_input("Nome da Regra", value="")
            prio_r = r2.number_input("Prioridade", min_value=1, max_value=999, value=50)
            crt_r = r3.text_input("CRT Emitente (opcional)", value="")
            r4, r5, r6 = st.columns(3)
            cfop_r = r4.text_input("CFOP (opcional)", value="")
            ncm_r = r5.text_input("Prefixo NCM (opcional)", value="")
            cnpj_r = r6.text_input("CNPJ Emitente (opcional)", value="")
            r7, r8, r9, r10 = st.columns(4)
            ibs_r = r7.number_input("IBS UF (%)", min_value=0.0, max_value=100.0, step=0.05, format="%.2f")
            cbs_r = r8.number_input("CBS (%)", min_value=0.0, max_value=100.0, step=0.05, format="%.2f")
            pis_r = r9.number_input("PIS (%)", min_value=0.0, max_value=100.0, step=0.05, format="%.2f")
            cof_r = r10.number_input("COFINS (%)", min_value=0.0, max_value=100.0, step=0.05, format="%.2f")
            if st.form_submit_button("Adicionar Regra", type="primary"):
                if nome_r.strip():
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
                                cfop=cfop_r.strip(),
                                ncm_prefixo=ncm_r.strip(),
                                cnpj_emitente=somente_digitos(cnpj_r),
                                aliq_ibs_uf_esperada=float(ibs_r),
                                aliq_cbs_esperada=float(cbs_r),
                                aliq_pis_esperada=float(pis_r),
                                aliq_cofins_esperada=float(cof_r),
                            )
                        )
                        db_r.commit()
                    finally:
                        db_r.close()
                    st.success("Regra salva.")
                    st.rerun()
                else:
                    st.warning("Informe o nome da regra.")
        st.markdown("</div>", unsafe_allow_html=True)

    with abas[7]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Lotes Importados e Exportação</div>', unsafe_allow_html=True)
        if lotes:
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "ID": l.id,
                            "Arquivo": l.nome_arquivo,
                            "Competência": l.competencia_alvo or "",
                            "Documentos": l.total_documentos,
                            "Itens": l.total_itens,
                            "Divergências": l.total_divergencias,
                            "Valor Total NF": l.valor_total_nf,
                            "Status": l.status,
                            "Data": l.criado_em.strftime("%d/%m/%Y %H:%M") if l.criado_em else "",
                        }
                        for l in lotes
                    ]
                ),
                use_container_width=True,
                hide_index=True,
            )
            lote_map = {f"Lote #{l.id} — {l.nome_arquivo}": l.id for l in lotes}
            lote_del_lbl = st.selectbox("Selecionar Lote para Excluir", list(lote_map.keys()))
            if st.button("🗑️ Excluir Lote Selecionado"):
                _excluir_lote_escritorio(escritorio_id, lote_map[lote_del_lbl])
                st.success("Lote removido.")
                st.rerun()

        df_exp_docs = pd.DataFrame(
            [
                {
                    "NF": d.numero_nf,
                    "Competência": d.competencia,
                    "CNPJ/CPF": formatar_cnpj_cpf(d.cnpj_emitente),
                    "Emitente": d.nome_emitente,
                    "Valor NF": d.valor_total_nf,
                    "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                    "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                    "Status": d.status_auditoria,
                    "Resumo": d.resumo_auditoria,
                }
                for d in docs_f
            ]
        )
        df_exp_itens = pd.DataFrame(
            [
                {
                    "Item": it.n_item,
                    "Produto": it.descricao,
                    "NCM": it.ncm,
                    "CFOP": it.cfop,
                    "Valor": it.valor_bruto,
                    "PIS XML": it.valor_pis_xml,
                    "PIS Esp.": it.valor_pis_esperado,
                    "COFINS XML": it.valor_cofins_xml,
                    "COFINS Esp.": it.valor_cofins_esperado,
                    "Status": it.status_item,
                }
                for it in itens_f
            ]
        )
        xlsx_bytes = _exportar_xlsx({"Documentos": df_exp_docs, "Itens": df_exp_itens})
        st.download_button(
            "⬇️ Exportar Relatório Consolidado",
            data=xlsx_bytes,
            file_name="gadfiscal_auditoria_v4_12.xlsx" if OPENPYXL_AVAILABLE else "gadfiscal_auditoria_v4_12.csv",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if OPENPYXL_AVAILABLE else "text/csv",
        )
        st.markdown("</div>", unsafe_allow_html=True)

    if usuario_papel == "ADMIN" and len(abas) > idx_aba_extra:
        with abas[idx_aba_extra]:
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

        with abas[idx_aba_extra + 1]:
            renderizar_aba_passaportes_mensalidades(
                session_factory=SessionLocal,
                licenca_model=LicencaPassaporte,
                fatura_model=MensalidadeFatura,
                usuario_id=usuario_id,
                somente_digitos_fn=somente_digitos,
                formatar_doc_fn=formatar_cnpj_cpf,
                fmt_brl_fn=fmt_brl,
                escritorio_id=None if is_super_admin else escritorio_id,
            )


if __name__ == "__main__":
    main()
