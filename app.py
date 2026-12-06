import html as _html
import hashlib
import importlib.util
import io
import os
import re
from datetime import datetime, timezone
from decimal import Decimal
from typing import Optional, Dict, Any, List, Tuple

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

from cadastro_clientes_passaporte_3_2_5 import (
    identificar_e_validar_xml_por_cadastro,
    renderizar_cadastro_clientes_e_passaporte,
)
from auditoria_5_2_3 import (
    ZERO,
    auditar_lote_ou_escritorio,
    cruzar_e_agrupar_xml_sped,
    excluir_lote_escritorio,
    explicar_diferencas_documento,
    extrair_xmls_upload,
    fmt_brl,
    formatar_cnpj_cpf,
    gerar_cobranca_cliente,
    limpar_dados_escritorio,
    parsear_sped_efd_contribuicoes,
    parsear_xml_nfe,
    persistir_lote_e_documentos,
    q2,
    somente_digitos,
    to_decimal,
)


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


def _hash_senha(senha: str) -> str:
    salt = _obter_config("GADFISCAL_AUTH_SALT", "")
    if not salt:
        salt = hashlib.sha256(f"gadfiscal_local_salt:{DATABASE_URL_RAW}".encode("utf-8")).hexdigest()
    return hashlib.sha256(f"{salt}:{senha}".encode("utf-8")).hexdigest()


@st.cache_resource(show_spinner="Inicializando banco e estrutura do GADFISCAL...")
def _seed_dados_iniciais() -> bool:
    Base.metadata.create_all(bind=engine)
    garantir_estrutura_escritorios(engine)
    _garantir_colunas_passaporte(engine)
    _garantir_tabela_usuario_cliente(engine)
    try:
        from sqlalchemy import text as _sa_text
        with engine.begin() as _conn_mig:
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


_seed_dados_iniciais()


def _parsear_registros_1100_1500_arquivo(raw_bytes: bytes) -> List[Dict[str, Any]]:
    import csv
    import io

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

    # Caso 1: linhas pipe-delimited (ex: SPED EFD-Contribuições |1100|...| ou |1500|...|)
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
                comp_derivada = ""
                if len(per_ap) == 6:
                    comp_derivada = f"{per_ap[2:6]}-{per_ap[0:2]}"
                else:
                    comp_derivada = comp_0000
                orig_cred = (partes[3] if len(partes) > 3 else "01")[:10]
                vl_apur = _to_float_br(partes[5] if len(partes) > 5 else 0)
                vl_util = _to_float_br(partes[7] if len(partes) > 7 else (_to_float_br(partes[6]) if len(partes) > 6 else 0))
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

    # Caso 2: CSV / TXT delimitado por ; , ou tab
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


def _renderizar_resumo_cst_aliq_motivo(docs_f: List[Any], itens_f: List[Any]) -> None:
    st.markdown("#### Resumo por CST / Alíquota / Motivo de Divergência")
    if not itens_f:
        st.info("Nenhum item disponível para o resumo neste recorte.")
        return

    agrupado: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    for it in itens_f:
        detalhe = (getattr(it, "detalhe_divergencia", "") or "").strip()
        status_it = (getattr(it, "status_item", "") or "CONFORME").strip()
        if status_it != "DIVERGENTE" and not detalhe:
            continue
        cst_ref = (getattr(it, "cst_ibscbs", "") or getattr(it, "cst_pis", "") or getattr(it, "cst_cofins", "") or "N/I").strip()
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



def _registrar_log_auditoria(
    escritorio_id: int,
    usuario_id: Optional[int],
    usuario_nome: str,
    acao: str,
    detalhes: str = "",
    doc_cliente: str = "",
) -> None:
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
            .main .block-container {
                padding-top: 0.5rem !important;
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
                                    )
                                    st.rerun()


def main() -> None:
    if "usuario_id" not in st.session_state:
        _tela_login()
        return

    usuario_id = int(st.session_state["usuario_id"])
    escritorio_id = int(st.session_state.get("escritorio_id") or 1)
    usuario_nome = st.session_state.get("usuario_nome", "Auditor")
    usuario_papel = st.session_state.get("usuario_papel", "AUDITOR")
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

    db = SessionLocal()
    try:
        from sqlalchemy.orm import defer
        q_docs = (
            db.query(DocumentoFiscal)
            .options(defer(DocumentoFiscal.xml_raw))
            .filter(DocumentoFiscal.escritorio_id == escritorio_id)
        )
        if cliente_doc_restrito:
            q_docs = q_docs.filter(DocumentoFiscal.cnpj_emitente == cliente_doc_restrito)
        docs = q_docs.order_by(DocumentoFiscal.id.desc()).all()

        doc_ids = [d.id for d in docs]
        q_itens = db.query(ItemFiscal).filter(ItemFiscal.escritorio_id == escritorio_id)
        if cliente_doc_restrito:
            itens = q_itens.filter(ItemFiscal.documento_id.in_(doc_ids)).all() if doc_ids else []
        else:
            itens = q_itens.filter(ItemFiscal.documento_id.in_(doc_ids)).all() if doc_ids else []

        q_ctrl = db.query(ControleCreditoMensal).filter(ControleCreditoMensal.escritorio_id == escritorio_id)
        if cliente_doc_restrito:
            q_ctrl = q_ctrl.filter(ControleCreditoMensal.cnpj == cliente_doc_restrito)
        controles = q_ctrl.order_by(ControleCreditoMensal.id.desc()).all()

        regras = _carregar_regras_escritorio(db, escritorio_id)
        if cliente_doc_restrito:
            lote_ids_cli = [
                row[0]
                for row in db.query(DocumentoFiscal.lote_id)
                .filter(
                    DocumentoFiscal.escritorio_id == escritorio_id,
                    DocumentoFiscal.cnpj_emitente == cliente_doc_restrito,
                    DocumentoFiscal.lote_id.isnot(None),
                )
                .distinct()
                .all()
            ]
            lotes = (
                db.query(LoteImportacao)
                .filter(
                    LoteImportacao.escritorio_id == escritorio_id,
                    LoteImportacao.id.in_(lote_ids_cli) if lote_ids_cli else False,
                )
                .order_by(LoteImportacao.id.desc())
                .all()
            )
        else:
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
        if cliente_doc_restrito:
            cnpjs_opcoes = [cliente_doc_restrito]
            cnpj_sel = st.selectbox(
                "Cliente (CPF / CNPJ)",
                cnpjs_opcoes,
                format_func=lambda x: formatar_cnpj_cpf(x),
                disabled=True,
            )
        else:
            cnpjs_opcoes = ["TODOS"] + cnpjs_carteira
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
        "👥 Cadastro de Clientes",
    ]
    _papel_emp_cli = str(st.session_state.get("cliente_papel_empresa") or "GESTOR").upper()
    _eh_gestor_empresa = (
        usuario_papel == "CLIENTE"
        and bool(cliente_doc_restrito)
        and (
            _papel_emp_cli == "GESTOR"
            or bool(st.session_state.get("cliente_passaporte_codigo"))
        )
    )
    mostrar_aba_usuarios_cli = _eh_gestor_empresa
    if mostrar_aba_usuarios_cli:
        nomes_abas.append("👤 Usuários da Empresa")
    if usuario_papel == "ADMIN":
        nomes_abas.append("🏢 Escritórios e Equipe" if is_super_admin else "👥 Equipe do Escritório")
        nomes_abas.append("🎟️ Passaportes e Mensalidades")

    _mapa_aba_perm = {
        0: "visao_geral",
        1: "auditoria_itens",
        2: "divergencias_checklist",
        3: "cruzamento_xml_sped",
        4: "cobranca_causa_raiz",
        5: "importar_xml_sped",
        6: "regras_tributarias",
        7: "lotes_exportacao",
        8: "cadastro_clientes",
    }
    def _tem_permissao_aba(idx_aba: int) -> bool:
        if usuario_papel != "CLIENTE" or _eh_gestor_empresa:
            return True
        perms_lista = st.session_state.get("cliente_permissoes_func")
        if not isinstance(perms_lista, list) or not perms_lista:
            return True
        chave_perm = _mapa_aba_perm.get(idx_aba)
        return True if not chave_perm else (chave_perm in perms_lista)

    abas = st.tabs(nomes_abas)
    idx_aba_extra = 9
    with abas[8]:
        if not _tem_permissao_aba(8):
            st.warning('Seu perfil de usuário não possui permissão para acessar esta seção.')
        else:
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">👥 Cadastro de Clientes (CNPJ / CPF)</div>', unsafe_allow_html=True)
            st.caption(
                "Apenas CNPJs/CPFs cadastrados nesta tabela são aceitos na importação de XMLs. "
                "Você também pode gerenciar o cadastro de clientes na seção abaixo ou na aba Cruzamento XML × SPED."
            )

            busca_cli_tab = st.text_input(
                "Filtrar clientes por CPF/CNPJ, Razão Social ou Regime",
                value="",
                key="filtro_aba_cadastro_clientes",
            ).strip().lower()

            emp_filtradas = empresas_cad
            if busca_cli_tab:
                emp_filtradas = [
                    e for e in emp_filtradas
                    if busca_cli_tab in (e.cnpj or "").lower()
                    or busca_cli_tab in formatar_cnpj_cpf(e.cnpj).lower()
                    or busca_cli_tab in (e.razao_social or "").lower()
                    or busca_cli_tab in (e.regime or "").lower()
                    or busca_cli_tab in (e.observacao or "").lower()
                ]

            if emp_filtradas:
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "ID": e.id,
                                "CPF / CNPJ": formatar_cnpj_cpf(e.cnpj),
                                "Razão Social / Nome": e.razao_social,
                                "Regime": e.regime,
                                "Observação": e.observacao,
                                "Cadastrado em": e.criado_em.strftime("%d/%m/%Y %H:%M") if e.criado_em else "",
                            }
                            for e in emp_filtradas
                        ]
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Nenhum cliente cadastrado neste filtro.")

            st.divider()
            st.markdown("#### Novo Cliente / Atualizar Cadastro")
            with st.form("form_aba_cad_cliente_direto"):
                fc_a1, fc_a2, fc_a3 = st.columns(3)
                in_doc_cli = fc_a1.text_input("CPF ou CNPJ (11 ou 14 dígitos)", value="")
                in_raz_cli = fc_a2.text_input("Razão Social / Nome Completo", value="")
                in_reg_cli = fc_a3.selectbox("Regime Tributário", ["Lucro Real", "Lucro Presumido", "Simples Nacional", "MEI / PF", "Outro"])
                in_obs_cli = st.text_input("Observação / Contato / Responsável", value="")
                if st.form_submit_button("Salvar Cliente", type="primary"):
                    doc_limpo_a = somente_digitos(in_doc_cli)
                    if len(doc_limpo_a) not in (11, 14):
                        st.error("Informe um CPF válido (11 dígitos) ou CNPJ válido (14 dígitos).")
                    elif not in_raz_cli.strip():
                        st.error("Informe a Razão Social ou Nome do cliente.")
                    else:
                        db_ca = SessionLocal()
                        try:
                            existente_ca = (
                                db_ca.query(EmpresaCadastro)
                                .filter(EmpresaCadastro.escritorio_id == escritorio_id, EmpresaCadastro.cnpj == doc_limpo_a)
                                .first()
                            )
                            if existente_ca:
                                existente_ca.razao_social = in_raz_cli.strip()
                                existente_ca.regime = in_reg_cli
                                existente_ca.observacao = in_obs_cli.strip()
                            else:
                                db_ca.add(
                                    EmpresaCadastro(
                                        escritorio_id=escritorio_id,
                                        usuario_id=usuario_id,
                                        cnpj=doc_limpo_a,
                                        razao_social=in_raz_cli.strip(),
                                        regime=in_reg_cli,
                                        observacao=in_obs_cli.strip(),
                                    )
                                )
                            db_ca.commit()
                        finally:
                            db_ca.close()
                        st.success(f"Cliente {formatar_cnpj_cpf(doc_limpo_a)} salvo com sucesso.")
                        st.rerun()

            if empresas_cad and usuario_papel != "CLIENTE":
                with st.expander("🗑️ Excluir Cliente Cadastrado", expanded=False):
                    mapa_del_cli = {
                        f"#{e.id} — {formatar_cnpj_cpf(e.cnpj)} • {e.razao_social}": e.id
                        for e in empresas_cad
                    }
                    sel_del_cli = st.selectbox("Selecione o cliente para remover", list(mapa_del_cli.keys()), key="sel_del_cli_tab")
                    confirmar_del_cli = st.checkbox(
                        "Confirmo que desejo remover este cliente do cadastro do escritório",
                        value=False,
                        key="chk_confirmar_del_cli_tab",
                    )
                    senha_gestor_cli = st.text_input(
                        "Senha do Gestor / Admin (quando exigida ou para confirmar)",
                        type="password",
                        value="",
                        key="pwd_gestor_del_cli_tab",
                    )
                    if st.button("Remover Cliente Selecionado", key="btn_del_cli_tab", disabled=not confirmar_del_cli):
                        if not _validar_senha_gestor_escritorio(escritorio_id, senha_gestor_cli):
                            st.error("Senha do gestor/admin inválida para remover cliente.")
                        else:
                            db_cd = SessionLocal()
                            try:
                                db_cd.query(EmpresaCadastro).filter(
                                    EmpresaCadastro.id == mapa_del_cli[sel_del_cli],
                                    EmpresaCadastro.escritorio_id == escritorio_id,
                                ).delete(synchronize_session=False)
                                db_cd.commit()
                            finally:
                                db_cd.close()
                            _registrar_log_auditoria(
                                escritorio_id,
                                usuario_id,
                                usuario_nome,
                                "REMOVER_CLIENTE",
                                f"Cliente: {sel_del_cli}",
                            )
                            st.success("Cliente removido da tabela.")
                            st.rerun()

            with st.expander("🎟️ Cadastro Modular de Clientes (CNPJ / CPF)", expanded=False):
                renderizar_cadastro_clientes_e_passaporte(
                    session_factory=SessionLocal,
                    empresa_model=EmpresaCadastro,
                    escritorio_id=escritorio_id,
                    usuario_id=usuario_id,
                    somente_digitos_fn=somente_digitos,
                    formatar_doc_fn=formatar_cnpj_cpf,
                    key_prefix="aba_clientes",
                    permitir_exclusao=(usuario_papel != "CLIENTE"),
                )
            st.markdown("</div>", unsafe_allow_html=True)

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
            st.divider()
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">🔐 Cadastro de Funcionário e Permissões de Acesso</div>', unsafe_allow_html=True)
            st.caption("Defina quais áreas e ações do sistema o funcionário cadastrado poderá acessar.")

            permissoes_opcoes = [
                ("visao_geral", "Visão Geral e Inspeção de Documentos"),
                ("auditoria_itens", "Auditoria de Itens"),
                ("divergencias_checklist", "Divergências e Checklist"),
                ("cruzamento_xml_sped", "Cruzamento XML × SPED"),
                ("cobranca_causa_raiz", "Cobrança e Causa Raiz"),
                ("importar_xml_sped", "Importar XMLs / SPED"),
                ("regras_tributarias", "Regras Tributárias"),
                ("lotes_exportacao", "Lotes e Exportação"),
                ("cadastro_clientes", "Cadastro de Clientes"),
                ("acoes_exclusao", "Executar Exclusões / Limpeza"),
            ]
            chaves_perm = [p[0] for p in permissoes_opcoes]
            rotulos_perm = {p[0]: p[1] for p in permissoes_opcoes}

            sel_tudo_perm = st.checkbox(
                "Selecionar tudo (conceder todas as permissões do sistema)",
                value=False,
                key="chk_perm_selecionar_tudo",
            )
            perms_selecionadas = st.multiselect(
                "Opções de acesso permitidas para o funcionário",
                options=chaves_perm,
                default=chaves_perm if sel_tudo_perm else ["visao_geral", "auditoria_itens"],
                format_func=lambda k: rotulos_perm.get(k, k),
                key="ms_permissoes_funcionario",
            )
            perms_efetivas = chaves_perm if sel_tudo_perm else perms_selecionadas

            with st.form("form_cadastro_funcionario_permissoes"):
                cf1, cf2, cf3 = st.columns(3)
                nome_func = cf1.text_input("Nome do Funcionário", value="")
                login_func = cf2.text_input("Usuário / E-mail de Acesso", value="")
                senha_func = cf3.text_input("Senha Inicial", type="password", value="")
                papel_func = st.selectbox("Perfil do Funcionário", ["OPERADOR", "VISUALIZADOR", "GESTOR"])
                if st.form_submit_button("Cadastrar Funcionário com Permissões", type="primary"):
                    if not nome_func.strip() or not login_func.strip() or not senha_func.strip():
                        st.error("Preencha Nome, Usuário/E-mail e Senha Inicial do funcionário.")
                    else:
                        db_fu = SessionLocal()
                        try:
                            novo_fu = UsuarioCliente(
                                escritorio_id=escritorio_id,
                                doc_cliente=cliente_doc_restrito,
                                nome=nome_func.strip(),
                                email=login_func.strip().lower(),
                                senha_hash=hash_credencial_passaporte(senha_func.strip()),
                                papel_empresa=papel_func,
                                ativo=True,
                            )
                            if hasattr(novo_fu, "permissoes"):
                                novo_fu.permissoes = ",".join(perms_efetivas)
                            db_fu.add(novo_fu)
                            db_fu.commit()
                        finally:
                            db_fu.close()
                        _registrar_log_auditoria(
                            escritorio_id,
                            usuario_id,
                            usuario_nome,
                            "CADASTRAR_FUNCIONARIO_EMPRESA",
                            f"Funcionário: {nome_func.strip()} ({login_func.strip().lower()}) | Perfil: {papel_func} | Permissões: {', '.join(perms_efetivas) or 'Nenhuma'}",
                            doc_cliente=cliente_doc_restrito,
                        )
                        st.session_state["ultimo_func_permissoes"] = {
                            "nome": nome_func.strip(),
                            "usuario": login_func.strip().lower(),
                            "perfil": papel_func,
                            "permissoes": [rotulos_perm[k] for k in perms_efetivas],
                        }
                        st.success(f"Funcionário '{nome_func.strip()}' cadastrado com {len(perms_efetivas)} permissão(ões).")
                        st.rerun()

            ultimo_fp = st.session_state.get("ultimo_func_permissoes")
            if isinstance(ultimo_fp, dict):
                st.info(
                    f"Último cadastro: **{ultimo_fp.get('nome')}** ({ultimo_fp.get('perfil')}) — "
                    f"Acessos: {', '.join(ultimo_fp.get('permissoes') or ['Nenhum'])}"
                )

            st.divider()
            st.markdown("#### ✏️ Editar Funcionário Cadastrado e Gerenciar Permissões")
            db_list_fu = SessionLocal()
            try:
                funcs_cnpj = (
                    db_list_fu.query(UsuarioCliente)
                    .filter(
                        UsuarioCliente.escritorio_id == escritorio_id,
                        UsuarioCliente.doc_cliente == cliente_doc_restrito,
                    )
                    .order_by(UsuarioCliente.id.asc())
                    .all()
                )
                funcs_dados = [
                    {
                        "id": int(fu.id),
                        "nome": str(fu.nome or ""),
                        "email": str(fu.email or ""),
                        "papel_empresa": str(fu.papel_empresa or "OPERADOR").upper(),
                        "ativo": bool(fu.ativo),
                        "permissoes": [
                            p.strip()
                            for p in str(getattr(fu, "permissoes", "") or "").split(",")
                            if p.strip() in chaves_perm
                        ],
                    }
                    for fu in funcs_cnpj
                ]
            finally:
                db_list_fu.close()

            if not funcs_dados:
                st.info("Nenhum funcionário cadastrado para esta empresa até o momento.")
            else:
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "ID": fd["id"],
                                "Nome": fd["nome"],
                                "Usuário / E-mail": fd["email"],
                                "Perfil": fd["papel_empresa"],
                                "Ativo": "Sim" if fd["ativo"] else "Não",
                                "Permissões Ativas": (
                                    ", ".join(rotulos_perm.get(p, p) for p in fd["permissoes"])
                                    if fd["permissoes"]
                                    else "Nenhuma"
                                ),
                            }
                            for fd in funcs_dados
                        ]
                    ),
                    use_container_width=True,
                    hide_index=True,
                )

                mapa_funcs_edit = {
                    f"#{fd['id']} — {fd['nome']} ({fd['email']})": fd
                    for fd in funcs_dados
                }
                sel_func_lbl = st.selectbox(
                    "Selecione o funcionário para editar",
                    options=list(mapa_funcs_edit.keys()),
                    key="sb_editar_funcionario_cnpj",
                )
                func_atual = mapa_funcs_edit[sel_func_lbl]
                func_id_sel = func_atual["id"]

                marcar_tudo_ed = st.checkbox(
                    "Conceder todas as permissões a este funcionário",
                    value=(len(func_atual["permissoes"]) == len(chaves_perm)),
                    key=f"chk_edit_perm_tudo_{func_id_sel}",
                )
                perms_edit_sel = st.multiselect(
                    "Permissões do funcionário (marque para dar ou desmarque para retirar)",
                    options=chaves_perm,
                    default=chaves_perm if marcar_tudo_ed else func_atual["permissoes"],
                    format_func=lambda k: rotulos_perm.get(k, k),
                    key=f"ms_edit_perm_func_{func_id_sel}",
                )
                perms_edit_efetivas = chaves_perm if marcar_tudo_ed else perms_edit_sel

                with st.form(f"form_editar_funcionario_{func_id_sel}"):
                    ef1, ef2, ef3 = st.columns(3)
                    ed_nome = ef1.text_input("Nome do Funcionário", value=func_atual["nome"])
                    ed_login = ef2.text_input("Usuário / E-mail de Acesso", value=func_atual["email"])
                    perfis_opcoes = ["OPERADOR", "VISUALIZADOR", "GESTOR"]
                    idx_perfil = perfis_opcoes.index(func_atual["papel_empresa"]) if func_atual["papel_empresa"] in perfis_opcoes else 0
                    ed_papel = ef3.selectbox("Perfil do Funcionário", perfis_opcoes, index=idx_perfil)

                    ef4, ef5 = st.columns(2)
                    ed_ativo = ef4.checkbox("Funcionário ativo", value=func_atual["ativo"])
                    ed_nova_senha = ef5.text_input(
                        "Nova Senha (opcional — deixe em branco para manter)",
                        type="password",
                        value="",
                    )

                    if st.form_submit_button("💾 Salvar Alterações e Permissões", type="primary"):
                        if not ed_nome.strip() or not ed_login.strip():
                            st.error("Nome e Usuário/E-mail são obrigatórios.")
                        else:
                            db_ed_fu = SessionLocal()
                            try:
                                alvo_fu = (
                                    db_ed_fu.query(UsuarioCliente)
                                    .filter(
                                        UsuarioCliente.id == func_id_sel,
                                        UsuarioCliente.escritorio_id == escritorio_id,
                                        UsuarioCliente.doc_cliente == cliente_doc_restrito,
                                    )
                                    .first()
                                )
                                if alvo_fu:
                                    alvo_fu.nome = ed_nome.strip()
                                    alvo_fu.email = ed_login.strip().lower()
                                    alvo_fu.papel_empresa = ed_papel
                                    alvo_fu.ativo = bool(ed_ativo)
                                    if hasattr(alvo_fu, "permissoes"):
                                        alvo_fu.permissoes = ",".join(perms_edit_efetivas)
                                    if ed_nova_senha.strip():
                                        alvo_fu.senha_hash = hash_credencial_passaporte(ed_nova_senha.strip())
                                    db_ed_fu.commit()
                            finally:
                                db_ed_fu.close()
                            _registrar_log_auditoria(
                                escritorio_id,
                                usuario_id,
                                usuario_nome,
                                "EDITAR_FUNCIONARIO_PERMISSOES",
                                f"Funcionário ID #{func_id_sel} ({ed_nome.strip()}) | Perfil: {ed_papel} | Ativo: {ed_ativo} | Permissões: {', '.join(perms_edit_efetivas) or 'Nenhuma'}",
                                doc_cliente=cliente_doc_restrito,
                            )
                            st.success(
                                f"Cadastro e permissões de '{ed_nome.strip()}' atualizados com sucesso "
                                f"({len(perms_edit_efetivas)} permissão(ões) ativa(s))."
                            )
                            st.rerun()

            st.divider()
            st.markdown("#### 🕵️ Auditoria de Ações da Empresa (Quem fez o quê)")
            st.caption(f"Histórico de acessos, cadastros e alterações vinculadas ao CNPJ/CPF {formatar_cnpj_cpf(cliente_doc_restrito)}.")
            db_logs_emp = SessionLocal()
            try:
                logs_emp_rows = (
                    db_logs_emp.query(LogAuditoria)
                    .filter(
                        LogAuditoria.escritorio_id == escritorio_id,
                        LogAuditoria.doc_cliente == cliente_doc_restrito,
                    )
                    .order_by(LogAuditoria.id.desc())
                    .limit(100)
                    .all()
                )
            finally:
                db_logs_emp.close()
            if logs_emp_rows:
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "Data/Hora": lg.criado_em.strftime("%d/%m/%Y %H:%M:%S") if lg.criado_em else "",
                                "Usuário / Responsável": lg.usuario_nome,
                                "Ação": lg.acao,
                                "Detalhes": lg.detalhes,
                            }
                            for lg in logs_emp_rows
                        ]
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Ainda não há registros de auditoria para esta empresa.")

            st.markdown("</div>", unsafe_allow_html=True)
        if not _tem_permissao_aba(0):
            st.warning('Seu perfil de usuário não possui permissão para acessar esta seção.')
        else:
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
                    if xml_raw_doc:
                        st.code(xml_raw_doc[:4000], language="xml")
            else:
                pass
            st.info("Nenhum documento encontrado para o filtro atual.")
        if not _tem_permissao_aba(1):
            st.warning('Seu perfil de usuário não possui permissão para acessar esta seção.')
        else:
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
                pass
            st.info("Nenhum item disponível para o filtro atual.")
        if not _tem_permissao_aba(2):
            st.warning('Seu perfil de usuário não possui permissão para acessar esta seção.')
        else:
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
        if not _tem_permissao_aba(3):
            st.warning('Seu perfil de usuário não possui permissão para acessar esta seção.')
        else:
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
                    value=cnpj_sel if cnpj_sel != "TODOS" else "",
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

        if not _tem_permissao_aba(4):
            st.warning('Seu perfil de usuário não possui permissão para acessar esta seção.')
        else:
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

        if not _tem_permissao_aba(5):
            st.warning('Seu perfil de usuário não possui permissão para acessar esta seção.')
        else:
            st.markdown("</div>", unsafe_allow_html=True)

        with abas[5]:
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">Importar XMLs / ZIPs e SPED EFD-Contribuições</div>', unsafe_allow_html=True)
            col_u1, col_u2 = st.columns(2)
            with col_u1:
                st.markdown("#### XML / ZIP de NF-e ou NFC-e")
                ups = st.file_uploader("Selecione arquivos .xml ou .zip", type=["xml", "zip"], accept_multiple_files=True, key="up_xml_zip")
                if st.button("Importar e Auditar XMLs", type="primary", disabled=not ups):
                    extraidos = extrair_xmls_upload(ups)
                    parsed_ok = []
                    bloqueados_xml = []
                    fora_contexto_cliente = 0
                    sem_parse = 0
                    for _, b in extraidos:
                        p = parsear_xml_nfe(b, regras)
                        if p:
                            id_val = identificar_e_validar_xml_por_cadastro(
                                doc_parseado=p,
                                session_factory=SessionLocal,
                                empresa_model=EmpresaCadastro,
                                licenca_model=LicencaPassaporte,
                                fatura_model=MensalidadeFatura,
                                escritorio_id=escritorio_id,
                                somente_digitos_fn=somente_digitos,
                                formatar_doc_fn=formatar_cnpj_cpf,
                                verificar_passaporte_fn=verificar_passaporte_cliente,
                                exigir_cadastro_cliente=True,
                                doc_cliente_restrito=cliente_doc_restrito,
                            )
                            if not id_val["permitido"]:
                                if "fora do CNPJ/CPF autenticado" in id_val["motivo"]:
                                    fora_contexto_cliente += 1
                                else:
                                    bloqueados_xml.append(id_val["motivo"])
                            else:
                                p["_cliente_identificado_doc"] = id_val["doc_identificado"]
                                p["_cliente_identificado_nome"] = id_val["nome_cliente"]
                                p["_passaporte_codigo"] = id_val["codigo_passaporte"]
                                parsed_ok.append(p)
                        else:
                            sem_parse += 1
                    if bloqueados_xml:
                        st.error("Documentos bloqueados por cadastro/passaporte:\n- " + "\n- ".join(dict.fromkeys(bloqueados_xml)))
                    if parsed_ok:
                        res_pers = persistir_lote_e_documentos(
                            session_factory=SessionLocal,
                            lote_model=LoteImportacao,
                            documento_model=DocumentoFiscal,
                            item_model=ItemFiscal,
                            escritorio_id=escritorio_id,
                            usuario_id=usuario_id,
                            nome_lote=ups[0].name if len(ups) == 1 else f"Lote ({len(ups)} arq.)",
                            docs_parseados=parsed_ok,
                            doc_cliente_contexto=cliente_doc_restrito,
                        )

                        ins = res_pers.get("inseridos", 0)
                        upd = res_pers.get("atualizados", 0)
                        ign = res_pers.get("ignorados", 0) + fora_contexto_cliente
                        auditar_lote_ou_escritorio(
                            session_factory=SessionLocal,
                            documento_model=DocumentoFiscal,
                            item_model=ItemFiscal,
                            regra_model=RegraTributaria,
                            escritorio_id=escritorio_id,
                            usuario_id=usuario_id,
                            lote_id=res_pers.get("lote_id"),
                            doc_cliente_restrito=cliente_doc_restrito,
                            verificar_passaporte_fn=verificar_passaporte_cliente,
                            licenca_model=LicencaPassaporte,
                            fatura_model=MensalidadeFatura,
                            formatar_doc_fn=formatar_cnpj_cpf,
                        )
                        if (ins + upd) > 0:
                            resumo_cnpjs: Dict[str, Dict[str, Any]] = {}
                            for d_item in parsed_ok:
                                c_ref = somente_digitos(d_item.get("cnpj_emitente")) or somente_digitos(d_item.get("cnpj_destinatario")) or "SEM_CNPJ"
                                nome_ref = (d_item.get("nome_emitente") or formatar_cnpj_cpf(c_ref))
                                if c_ref not in resumo_cnpjs:
                                    resumo_cnpjs[c_ref] = {"nome": nome_ref, "qtd": 0}
                                resumo_cnpjs[c_ref]["qtd"] += 1
                            detalhe_cli = " | ".join(
                                f"{formatar_cnpj_cpf(k)} ({v['nome']}): {v['qtd']} XML(s)"
                                for k, v in resumo_cnpjs.items()
                            )
                            st.session_state["ultimo_resumo_importacao"] = (
                                f"Importado com sucesso! Novas: {ins} | Atualizadas: {upd} | Ignoradas: {ign}"
                                + (f" — {detalhe_cli}" if detalhe_cli else "")
                            )
                            st.rerun()
                        else:
                            st.warning(
                                f"XMLs lidos ({len(parsed_ok)}), mas 0 documento(s) gravado(s) para o contexto atual "
                                f"(Ignorados: {ign}). Verifique se o CNPJ do emitente corresponde ao seu CNPJ."
                            )
                    elif not bloqueados_xml:
                        st.warning(
                            f"Nenhum XML válido para o contexto atual ({len(extraidos)} arquivo(s) XML extraído(s), "
                            f"{fora_contexto_cliente} fora do CNPJ do cliente, {sem_parse} sem parse)."
                        )
                if st.session_state.get("ultimo_resumo_importacao"):
                    st.success(st.session_state["ultimo_resumo_importacao"])
            with col_u2:
                st.markdown("#### Arquivo SPED EFD-Contribuições (.txt)")
                sped_up = st.file_uploader("Selecione arquivo SPED (.txt)", type=["txt"], accept_multiple_files=False, key="up_sped_txt")
                if st.button("Processar SPED e Salvar Controle", disabled=not sped_up):
                    info_s = parsear_sped_efd_contribuicoes(sped_up.getvalue())
                    st.json(info_s)
                    if info_s.get("cnpj") and info_s.get("competencia"):
                        cnpj_sp = somente_digitos(info_s["cnpj"])
                        if usuario_papel == "CLIENTE" and cliente_doc_restrito and cnpj_sp != cliente_doc_restrito:
                            st.error(
                                f"O CNPJ do arquivo SPED ({formatar_cnpj_cpf(cnpj_sp)}) não corresponde ao CNPJ "
                                f"autenticado ({formatar_cnpj_cpf(cliente_doc_restrito)})."
                            )
                        else:
                            check_sp = verificar_passaporte_cliente(
                                session_factory=SessionLocal,
                                licenca_model=LicencaPassaporte,
                                fatura_model=MensalidadeFatura,
                                doc_cliente=cnpj_sp,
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
                                            cnpj=cnpj_sp,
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
        if not _tem_permissao_aba(6):
            st.warning('Seu perfil de usuário não possui permissão para acessar esta seção.')
        else:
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
                pode_gerir_regras = usuario_papel in ("ADMIN", "GESTOR")
                confirmar_del_regra = st.checkbox(
                    "Confirmo a exclusão da regra tributária selecionada",
                    value=False,
                    key="chk_confirmar_del_regra",
                    disabled=not pode_gerir_regras,
                )
                ra1, ra2 = st.columns(2)
                if ra1.button("Ativar / Desativar Regra", use_container_width=True, disabled=not pode_gerir_regras):
                    db_re = SessionLocal()
                    try:
                        obj = db_re.query(RegraTributaria).filter(RegraTributaria.id == reg_sel.id, RegraTributaria.escritorio_id == escritorio_id).first()
                        if obj:
                            obj.ativa = not bool(obj.ativa)
                            db_re.commit()
                    finally:
                        db_re.close()
                    st.rerun()
                if ra2.button("Excluir Regra", use_container_width=True, disabled=(not pode_gerir_regras or not confirmar_del_regra)):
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
                        pass
                    st.warning("Informe o nome da regra.")
        if not _tem_permissao_aba(7):
            st.warning('Seu perfil de usuário não possui permissão para acessar esta seção.')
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
            todas_lotes_lbls = list(lote_map.keys())
            marcar_todos_lotes = st.checkbox("Selecionar todos os lotes", value=False, key="chk_todos_lotes_del")
            lotes_selecionados_lbls = st.multiselect(
                "Selecionar Lotes para Excluir",
                options=todas_lotes_lbls,
                default=todas_lotes_lbls if marcar_todos_lotes else [],
                key="ms_lotes_del",
            )
            lotes_alvo_lbls = todas_lotes_lbls if marcar_todos_lotes else lotes_selecionados_lbls
            confirmar_del_lote = st.checkbox(
                "Confirmo a exclusão definitiva do(s) lote(s) selecionado(s) e seus documentos/itens",
                value=False,
                key="chk_confirmar_del_lote",
            )
            senha_gestor_lote = st.text_input(
                "Senha do Gestor / Admin (obrigatória quando GADFISCAL_EXIGIR_SENHA_GESTOR_LOTE estiver ativo)",
                type="password",
                value="",
                key="pwd_gestor_excluir_lote",
            )
            if st.button("🗑️ Excluir Lote(s) Selecionado(s)", disabled=(not lotes_alvo_lbls or not confirmar_del_lote)):
                exigir_senha_gestor = _obter_config("GADFISCAL_EXIGIR_SENHA_GESTOR_LOTE", "false").lower() == "true"
                senha_valida = True
                if exigir_senha_gestor or senha_gestor_lote.strip():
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
                        hash_in = _hash_senha(senha_gestor_lote.strip()) if senha_gestor_lote.strip() else ""
                        senha_valida = bool(hash_in and any(g.senha_hash == hash_in for g in gestores))
                    finally:
                        db_g.close()
                if not senha_valida:
                    st.error("Senha do gestor/admin inválida para excluir lote(s).")
                else:
                    for lbl_item in lotes_alvo_lbls:
                        excluir_lote_escritorio(
                            session_factory=SessionLocal,
                            lote_model=LoteImportacao,
                            documento_model=DocumentoFiscal,
                            item_model=ItemFiscal,
                            escritorio_id=escritorio_id,
                            lote_id=lote_map[lbl_item],
                        )
                    _registrar_log_auditoria(
                        escritorio_id,
                        usuario_id,
                        usuario_nome,
                        "EXCLUIR_LOTES",
                        f"Lotes removidos ({len(lotes_alvo_lbls)}): {', '.join(lotes_alvo_lbls)}",
                    )
                    st.success(f"{len(lotes_alvo_lbls)} lote(s) removido(s).")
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
        @st.cache_data(show_spinner=False)
        def _gerar_arquivo_exportacao_cached(docs_json: str, itens_json: str) -> bytes:
            d_df = pd.read_json(io.StringIO(docs_json)) if docs_json else pd.DataFrame()
            i_df = pd.read_json(io.StringIO(itens_json)) if itens_json else pd.DataFrame()
            return _exportar_xlsx({"Documentos": d_df, "Itens": i_df})

        xlsx_bytes = _gerar_arquivo_exportacao_cached(
            df_exp_docs.to_json(orient="records") if not df_exp_docs.empty else "",
            df_exp_itens.to_json(orient="records") if not df_exp_itens.empty else "",
        )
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

        with abas[idx_aba_extra]:
            st.divider()
            st.markdown('<div class="section-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">🕵️ Log de Auditoria e Segurança</div>', unsafe_allow_html=True)
            db_logs = SessionLocal()
            try:
                q_logs = db_logs.query(LogAuditoria)
                if not is_super_admin:
                    q_logs = q_logs.filter(LogAuditoria.escritorio_id == escritorio_id)
                logs_rows = q_logs.order_by(LogAuditoria.id.desc()).limit(100).all()
            finally:
                db_logs.close()
            if logs_rows:
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "ID": lg.id,
                                "Data/Hora": lg.criado_em.strftime("%d/%m/%Y %H:%M:%S") if lg.criado_em else "",
                                "Escritório ID": lg.escritorio_id,
                                "Usuário": lg.usuario_nome,
                                "Ação": lg.acao,
                                "Detalhes": lg.detalhes,
                            }
                            for lg in logs_rows
                        ]
                    ),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Nenhum registro de auditoria registrado ainda.")

            st.divider()
            st.markdown("#### 👥 Clientes e Funcionários com Acesso (Visão Separada por Empresa)")
            st.caption(
                "Visualize cada empresa (ex.: Empresa A, Empresa B) separadamente, veja todos os funcionários "
                "cadastrados/vinculados a ela e audite exatamente o que cada funcionário fez no sistema."
            )

            db_vis = SessionLocal()
            try:
                q_emp_vis = db_vis.query(EmpresaCadastro)
                q_uc_vis = db_vis.query(UsuarioCliente)
                q_lic_vis = db_vis.query(LicencaPassaporte)
                q_all_logs_vis = db_vis.query(LogAuditoria)
                if not is_super_admin:
                    q_emp_vis = q_emp_vis.filter(EmpresaCadastro.escritorio_id == escritorio_id)
                    q_uc_vis = q_uc_vis.filter(UsuarioCliente.escritorio_id == escritorio_id)
                    q_lic_vis = q_lic_vis.filter(LicencaPassaporte.escritorio_id == escritorio_id)
                    q_all_logs_vis = q_all_logs_vis.filter(LogAuditoria.escritorio_id == escritorio_id)

                emps_vis = q_emp_vis.order_by(EmpresaCadastro.razao_social.asc(), EmpresaCadastro.id.asc()).all()
                ucs_vis = q_uc_vis.order_by(UsuarioCliente.nome.asc(), UsuarioCliente.id.asc()).all()
                lics_vis = q_lic_vis.order_by(LicencaPassaporte.nome_cliente.asc(), LicencaPassaporte.id.asc()).all()
                todos_logs_vis = q_all_logs_vis.order_by(LogAuditoria.id.desc()).limit(1000).all()
            finally:
                db_vis.close()

            mapa_docs_emp: Dict[str, Dict[str, Any]] = {}
            for e_obj in emps_vis:
                d_lim = somente_digitos(e_obj.cnpj)
                if d_lim:
                    mapa_docs_emp[d_lim] = {
                        "doc": d_lim,
                        "nome": e_obj.razao_social or formatar_cnpj_cpf(d_lim),
                        "regime": e_obj.regime or "Não informado",
                        "escritorio_id": int(e_obj.escritorio_id or 1),
                    }
            for l_obj in lics_vis:
                d_lim = somente_digitos(l_obj.doc_cliente)
                if d_lim and d_lim not in mapa_docs_emp:
                    mapa_docs_emp[d_lim] = {
                        "doc": d_lim,
                        "nome": l_obj.nome_cliente or formatar_cnpj_cpf(d_lim),
                        "regime": l_obj.plano or "Passaporte",
                        "escritorio_id": int(l_obj.escritorio_id or 1),
                    }
            for u_obj in ucs_vis:
                d_lim = somente_digitos(u_obj.doc_cliente)
                if d_lim and d_lim not in mapa_docs_emp:
                    mapa_docs_emp[d_lim] = {
                        "doc": d_lim,
                        "nome": formatar_cnpj_cpf(d_lim),
                        "regime": "Vinculado",
                        "escritorio_id": int(u_obj.escritorio_id or 1),
                    }
            for lg_obj in todos_logs_vis:
                d_lim = somente_digitos(getattr(lg_obj, "doc_cliente", "") or "")
                if d_lim and d_lim not in mapa_docs_emp:
                    mapa_docs_emp[d_lim] = {
                        "doc": d_lim,
                        "nome": formatar_cnpj_cpf(d_lim),
                        "regime": "Histórico de Log",
                        "escritorio_id": int(lg_obj.escritorio_id or 1),
                    }

            if not mapa_docs_emp:
                st.info("Nenhuma empresa com funcionários ou registros de auditoria encontrada até o momento.")
            else:
                lista_docs_ordenada = sorted(
                    mapa_docs_emp.values(),
                    key=lambda item: (item["nome"].lower(), item["doc"]),
                )
                rotulos_empresas_vis: Dict[str, str] = {}
                for item_e in lista_docs_ordenada:
                    d_cod = item_e["doc"]
                    qtd_func_emp = sum(1 for u in ucs_vis if somente_digitos(u.doc_cliente) == d_cod)
                    qtd_ev_emp = sum(1 for lg in todos_logs_vis if somente_digitos(getattr(lg, "doc_cliente", "") or "") == d_cod)
                    rotulos_empresas_vis[d_cod] = (
                        f"{item_e['nome']} ({formatar_cnpj_cpf(d_cod)}) — "
                        f"{qtd_func_emp} funcionário(s) | {qtd_ev_emp} evento(s)"
                    )

                doc_empresa_sel = st.selectbox(
                    "Selecione a Empresa para inspecionar separadamente",
                    options=[x["doc"] for x in lista_docs_ordenada],
                    format_func=lambda c: rotulos_empresas_vis.get(c, formatar_cnpj_cpf(c)),
                    key="sb_auditoria_interno_empresa_separada",
                )

                info_emp_sel = mapa_docs_emp[doc_empresa_sel]
                funcs_emp_sel = [u for u in ucs_vis if somente_digitos(u.doc_cliente) == doc_empresa_sel]
                logs_emp_sel = [
                    lg for lg in todos_logs_vis
                    if somente_digitos(getattr(lg, "doc_cliente", "") or "") == doc_empresa_sel
                ]

                m_e1, m_e2, m_e3 = st.columns(3)
                m_e1.metric("Empresa Selecionada", info_emp_sel["nome"])
                m_e2.metric("Funcionários Cadastrados", len(funcs_emp_sel))
                m_e3.metric("Ações Registradas", len(logs_emp_sel))

                st.markdown(f"##### 1. Funcionários com Acesso — {info_emp_sel['nome']}")
                if funcs_emp_sel:
                    st.dataframe(
                        pd.DataFrame(
                            [
                                {
                                    "ID": u.id,
                                    "Funcionário": u.nome,
                                    "Usuário / E-mail": u.email,
                                    "Perfil na Empresa": u.papel_empresa,
                                    "Status": "Ativo" if u.ativo else "Inativo",
                                    "Permissões": getattr(u, "permissoes", "") or "Padrão",
                                }
                                for u in funcs_emp_sel
                            ]
                        ),
                        use_container_width=True,
                        hide_index=True,
                    )
                else:
                    st.info("Nenhum funcionário vinculado explicitamente a este CNPJ/CPF.")

                st.markdown(f"##### 2. O que Cada Funcionário Fez — {info_emp_sel['nome']}")
                opcoes_func_filtro = ["TODOS"] + sorted(
                    {
                        f"{u.nome} ({formatar_cnpj_cpf(doc_empresa_sel)})"
                        for u in funcs_emp_sel
                    }
                    | {
                        lg.usuario_nome
                        for lg in logs_emp_sel
                        if (lg.usuario_nome or "").strip()
                    }
                )
                func_filtro_sel = st.selectbox(
                    "Filtrar ações por funcionário específico da empresa",
                    options=opcoes_func_filtro,
                    format_func=lambda v: "Todos os funcionários da empresa" if v == "TODOS" else v,
                    key="sb_filtro_funcionario_empresa_interno",
                )

                logs_func_filtrados = (
                    logs_emp_sel
                    if func_filtro_sel == "TODOS"
                    else [lg for lg in logs_emp_sel if (lg.usuario_nome or "").strip() == func_filtro_sel]
                )

                if logs_func_filtrados:
                    st.dataframe(
                        pd.DataFrame(
                            [
                                {
                                    "Data/Hora": lg.criado_em.strftime("%d/%m/%Y %H:%M:%S") if lg.criado_em else "",
                                    "Funcionário / Usuário": lg.usuario_nome,
                                    "Ação": lg.acao,
                                    "Detalhes": lg.detalhes,
                                }
                                for lg in logs_func_filtrados
                            ]
                        ),
                        use_container_width=True,
                        hide_index=True,
                    )
                else:
                    st.info("Nenhuma ação registrada para o funcionário/empresa selecionado.")

                st.divider()
                st.markdown("##### 3. Resumo Consolidado de Todas as Empresas e Quantidade de Funcionários")
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "Empresa": item_e["nome"],
                                "CNPJ / CPF": formatar_cnpj_cpf(item_e["doc"]),
                                "Regime / Origem": item_e["regime"],
                                "Qtd. Funcionários": sum(
                                    1 for u in ucs_vis if somente_digitos(u.doc_cliente) == item_e["doc"]
                                ),
                                "Qtd. Eventos no Log": sum(
                                    1 for lg in todos_logs_vis
                                    if somente_digitos(getattr(lg, "doc_cliente", "") or "") == item_e["doc"]
                                ),
                            }
                            for item_e in lista_docs_ordenada
                        ]
                    ),
                    use_container_width=True,
                    hide_index=True,
                )

            st.markdown("</div>", unsafe_allow_html=True)


if __name__ == "__main__":
    main()
