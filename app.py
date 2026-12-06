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
)
from sqlalchemy.orm import declarative_base, defer, sessionmaker

from auditoria_interna_empresa import (
    construir_resumo_executivo_clientes,
    formatar_diff_permissoes,
    renderizar_painel_auditoria_por_empresa,
    usuario_tem_permissao_acao,
    verificar_duplicidade_sped_ou_1100,
)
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
from portal_cliente_melhorias import (
    obter_abas_visiveis_cliente,
    renderizar_resumo_rapido_cliente,
    renderizar_reset_senha_funcionario_gestor,
    resumir_diagnostico_xmls,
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
    from auditoria_ibs_cbs_48h_2 import (
        TABELA_CLASS_TRIB_PADRAO,
        ZERO,
        auditar_lote_ou_escritorio,
        avaliar_classificacao_item_ibs_cbs,
        consultar_classificacao_ibs_cbs,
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
except ImportError:
    from auditoria_ibs_cbs_48h import (  # type: ignore[no-redef]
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
    TABELA_CLASS_TRIB_PADRAO = []  # type: ignore[no-redef]

    def consultar_classificacao_ibs_cbs(*args: Any, **kwargs: Any) -> Optional[Dict[str, Any]]:  # type: ignore[no-redef]
        return None

    def avaliar_classificacao_item_ibs_cbs(*args: Any, **kwargs: Any) -> Dict[str, Any]:  # type: ignore[no-redef]
        return {"status_class": "NAO_INFORMADO", "valida": True, "classificacao": None, "motivo": ""}

try:
    from ibs_cbs_monitor_48h_2 import (
        renderizar_painel_ibscbs_48h,
        sincronizacao_automatica_48h_silenciosa,
    )
except ImportError:
    from ibs_cbs_monitor_48h import (  # type: ignore[no-redef]
        renderizar_painel_ibscbs_48h,
        sincronizacao_automatica_48h_silenciosa,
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
    return {"permitido": True, "motivo": "OK"}


def _fallback_renderizar_cadastro_clientes_e_passaporte(**kwargs: Any) -> None:
    st.warning(
        "Módulo `cadastro_clientes_passaporte_3.py` não encontrado na pasta do aplicativo. "
        "Envie `cadastro_clientes_passaporte_3.py` para `/mount/src/gadfiscal/` para habilitar o cadastro completo."
    )


try:
    from cadastro_clientes_passaporte_3_2_5 import (
        identificar_e_validar_xml_por_cadastro,
        renderizar_cadastro_clientes_e_passaporte,
    )
except ImportError:
    try:
        from cadastro_clientes_passaporte_3 import (  # type: ignore[no-redef]
            identificar_e_validar_xml_por_cadastro,
            renderizar_cadastro_clientes_e_passaporte,
        )
    except ImportError:
        try:
            from cadastro_clientes_passaporte import (  # type: ignore[no-redef]
                identificar_e_validar_xml_por_cadastro,
                renderizar_cadastro_clientes_e_passaporte,
            )
        except ImportError:
            identificar_e_validar_xml_por_cadastro = _fallback_identificar_e_validar_xml_por_cadastro  # type: ignore[no-redef]
            renderizar_cadastro_clientes_e_passaporte = _fallback_renderizar_cadastro_clientes_e_passaporte  # type: ignore[no-redef]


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

    lista_perms: List[str]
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
            res = usuario_tem_permissao_acao(**kwargs_validos)
            return bool(res)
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


def _renderizar_resumo_cst_aliq_motivo(itens_f: List[Any]) -> None:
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
        _class_info = consultar_classificacao_ibs_cbs(c_class_trib=_cclass_val, cst_ibscbs=(getattr(it, "cst_ibscbs", "") or "")) if _cclass_val else None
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
            sincronizacao_automatica_48h_silenciosa(
                session_factory=SessionLocal,
                fonte_model=FonteAtualizacaoTributaria,
                escritorio_id=escritorio_id,
                usuario_id=usuario_id,
                registrar_log_fn=_registrar_log_auditoria,
                usuario_nome=usuario_nome,
            )

    db = SessionLocal()
    try:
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
        itens = q_itens.filter(ItemFiscal.documento_id.in_(doc_ids)).all() if doc_ids else []

        q_ctrl = db.query(ControleCreditoMensal).filter(ControleCreditoMensal.escritorio_id == escritorio_id)
        if cliente_doc_restrito:
            q_ctrl = q_ctrl.filter(ControleCreditoMensal.cnpj == cliente_doc_restrito)
        controles = q_ctrl.order_by(ControleCreditoMensal.id.desc()).all()

        regras = _carregar_regras_escritorio(db, escritorio_id)
        tabela_class_trib = _obter_tabela_class_trib_escritorio(db, escritorio_id)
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
                        qtd_rem = limpar_dados_
