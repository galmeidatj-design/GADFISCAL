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

from ibs_cbs_monitor_48h import (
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
    from cadastro_clientes_passaporte_3 import (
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
