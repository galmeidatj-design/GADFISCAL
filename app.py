from datetime import datetime, timezone
from decimal import Decimal
import hashlib
import hmac
import html as _html
import importlib
import inspect
import io
import os
import re
import unicodedata
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd
from sqlalchemy import (
    Boolean,
    Column,
    DateTime,
    Float,
    ForeignKey,
    Index,
    Integer,
    String,
    Text,
    create_engine,
    inspect as sa_inspect,
    or_,
    text,
)
from sqlalchemy.orm import declarative_base, defer, sessionmaker
import streamlit as st

import auditoria_ibs_cbs_48h_2_3 as engine_mod
from auditoria_ibs_cbs_48h_2_3 import (
    TOLERANCIA_DECIMAL,
    URLS_PADRAO_IBSCBS,
    avaliar_classificacao_item_ibs_cbs,
    cruzar_e_agrupar_xml_sped,
    executar_verificacao_automatica_48h,
    excluir_lote_escritorio,
    explicar_diferencas_documento,
    extrair_xmls_upload_com_erros,
    fmt_brl,
    formatar_cnpj_cpf,
    gerar_cobranca_cliente,
    limpar_dados_escritorio,
    parsear_sped_efd_contribuicoes,
    parsear_xml_nfe,
    persistir_lote_e_documentos,
    q2,
    selecionar_regra,
    somente_digitos,
    to_decimal,
)

try:
    from openpyxl import Workbook  # noqa: F401
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

ZERO = Decimal("0.00")

ABAS_APENAS_MODO_INTERNO = {
    "🎟️ Passaportes e Mensalidades",
    "Passaportes e Mensalidades",
    "🎟️ Passaporte e Mensalidades",
    "Passaporte e Mensalidades",
}
ABAS_APENAS_GESTOR = {"👥 Cadastro de Funcionários", "🕵️ Auditoria do Sistema"}

PERMISSOES_PADRAO_FALLBACK: Dict[str, str] = {
    "importar_xml": "Importar XMLs / SPED",
    "auditar_lote": "Recalcular / Auditar Lotes",
    "gerenciar_regras": "Criar / Editar Regras Tributárias",
    "gerenciar_clientes": "Cadastrar / Editar Clientes",
    "gerenciar_1100_1500": "Conciliar Registros 1100 / 1500",
    "gerenciar_pendencias": "Gerenciar Pendências e Cobrança",
    "exportar_relatorios": "Exportar Relatórios",
    "excluir_lote": "Excluir Lotes / Limpar Dados",
}


def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _normalizar_nome_login(texto: str) -> str:
    txt = " ".join(str(texto or "").strip().lower().split())
    sem_acento = "".join(
        ch for ch in unicodedata.normalize("NFD", txt) if unicodedata.category(ch) != "Mn"
    )
    return sem_acento


def _normalizar_chave_login(login_val: str) -> str:
    limpo = _normalizar_nome_login(login_val).replace(" ", "")
    return re.sub(r"[^a-z0-9._@-]", "", limpo)


def _env_bool(nome: str, padrao: bool = False) -> bool:
    raw = str(os.getenv(nome, "")).strip().lower()
    if not raw:
        return padrao
    return raw in {"1", "true", "sim", "yes", "on"}


def _obter_config(chave: str, padrao: str = "") -> str:
    try:
        if hasattr(st, "secrets") and chave in st.secrets and st.secrets[chave] is not None:
            val = str(st.secrets[chave]).strip()
            if val:
                return val
    except Exception:
        pass
    env_val = os.getenv(chave, "").strip()
    return env_val if env_val else padrao


def _ler_modo_url() -> str:
    try:
        raw = str(st.query_params.get("modo", "") or "").strip().lower()
        if raw in {"interno", "cliente"}:
            return raw
    except Exception:
        pass
    return "cliente"


def _usuario_eh_cliente(usuario: Optional[Dict[str, Any]]) -> bool:
    if not isinstance(usuario, dict):
        return False
    papel = str(usuario.get("papel") or "").strip().upper()
    if papel == "CLIENTE":
        return True
    if str(usuario.get("codigo_passaporte") or "").strip():
        return True
    if bool(usuario.get("acesso_passaporte")):
        return True
    return False


def _modo_interno_ativo(papel: str, usuario: Optional[Dict[str, Any]] = None) -> bool:
    if _usuario_eh_cliente(usuario):
        return False
    papel_norm = str(papel or "").strip().upper()
    if papel_norm not in {"ADMIN", "GESTOR"}:
        return False
    modo_url = _ler_modo_url()
    if modo_url == "cliente":
        return False
    if modo_url == "interno":
        return True
    if "modo_interno" in st.session_state:
        return bool(st.session_state.get("modo_interno"))
    cfg_interno = _obter_config("GADFISCAL_MODO_INTERNO", "").strip().lower()
    if cfg_interno:
        return cfg_interno in {"1", "true", "sim", "yes", "on"}
    return False


def _aba_eh_passaporte_ou_mensalidade(nome_aba: str) -> bool:
    if nome_aba in ABAS_APENAS_MODO_INTERNO:
        return True
    nome_low = str(nome_aba or "").strip().lower()
    return ("passaport" in nome_low) or ("mensalidad" in nome_low)


def _resolver_database_url() -> str:
    url = ""
    try:
        if hasattr(st, "secrets"):
            if "connections" in st.secrets and "postgres" in st.secrets["connections"]:
                url = str(st.secrets["connections"]["postgres"].get("url", "") or "").strip()
            if not url and "DATABASE_URL" in st.secrets:
                url = str(st.secrets["DATABASE_URL"] or "").strip()
    except Exception:
        url = ""
    if not url:
        url = str(os.getenv("DATABASE_URL", "") or "").strip()
    if not url:
        raise RuntimeError(
            "DATABASE_URL não configurada. Defina DATABASE_URL apontando para PostgreSQL."
        )
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://") :]
    if "sqlite" in url.lower():
        raise RuntimeError("SQLite não é permitido no GADFISCAL. Configure DATABASE_URL com PostgreSQL.")
    return url


def _resolver_auth_salt() -> str:
    salt = ""
    try:
        if hasattr(st, "secrets") and "GADFISCAL_AUTH_SALT" in st.secrets:
            salt = str(st.secrets["GADFISCAL_AUTH_SALT"] or "").strip()
    except Exception:
        salt = ""
    if not salt:
        salt = str(os.getenv("GADFISCAL_AUTH_SALT", "") or "").strip()
    if salt:
        return salt
    if _env_bool("GADFISCAL_ALLOW_EPHEMERAL_SALT", False):
        return hashlib.sha256(f"ephemeral:{os.getpid()}:{_utc_now().strftime('%Y-%m-%d')}".encode("utf-8")).hexdigest()
    raise RuntimeError(
        "GADFISCAL_AUTH_SALT não configurada. Defina GADFISCAL_AUTH_SALT nos Secrets ou variáveis de ambiente."
    )


DATABASE_URL = _resolver_database_url()
AUTH_SALT = _resolver_auth_salt()

engine = create_engine(
    DATABASE_URL,
    pool_pre_ping=True,
    pool_size=int(os.getenv("DB_POOL_SIZE", "8")),
    max_overflow=int(os.getenv("DB_MAX_OVERFLOW", "16")),
)
SessionLocal = sessionmaker(bind=engine, autoflush=False, autocommit=False, expire_on_commit=False)
Base = declarative_base()


def _hash_senha(senha: str) -> str:
    raw = f"{AUTH_SALT}:{senha or ''}".encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def _verificar_hash_senha(senha_digitada: str, hash_armazenado: str) -> bool:
    if not senha_digitada or not hash_armazenado:
        return False
    calculado = _hash_senha(senha_digitada)
    return hmac.compare_digest(calculado, str(hash_armazenado).strip())


class Escritorio(Base):
    __tablename__ = "escritorios"
    id = Column(Integer, primary_key=True)
    nome = Column(String(200), nullable=False)
    cnpj = Column(String(18), unique=True, nullable=False, index=True)
    ativo = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


class Usuario(Base):
    __tablename__ = "usuarios"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    nome = Column(String(160), nullable=False)
    login = Column(String(120), unique=True, nullable=True, index=True)
    email = Column(String(180), unique=True, nullable=False, index=True)
    senha_hash = Column(String(255), nullable=False)
    papel = Column(String(30), default="ANALISTA", nullable=False)
    doc_cliente_restrito = Column(String(20), nullable=True, index=True)
    ativo = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


class EmpresaCadastro(Base):
    __tablename__ = "empresas_cadastro"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    doc_cliente = Column(String(20), nullable=False, index=True)
    razao_social = Column(String(220), nullable=False)
    nome_fantasia = Column(String(220), nullable=True)
    crt = Column(String(5), default="3", nullable=False)
    uf = Column(String(2), default="RJ", nullable=False)
    ativo = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)
    __table_args__ = (Index("ix_emp_esc_doc", "escritorio_id", "doc_cliente"),)


class RegraTributaria(Base):
    __tablename__ = "regras_tributarias"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    usuario_id = Column(Integer, nullable=True)
    nome_regra = Column(String(160), nullable=False)
    cnpj_emitente = Column(String(20), nullable=True, index=True)
    regime_tributario = Column(String(40), nullable=True)
    crt_emitente = Column(String(5), nullable=True)
    cfop = Column(String(10), nullable=True)
    ncm_prefixo = Column(String(12), nullable=True)
    cst_ibscbs = Column(String(10), nullable=True)
    c_class_trib = Column(String(20), nullable=True)
    aliq_ibs_uf_esperada = Column(Float, default=0.0, nullable=False)
    aliq_ibs_mun_esperada = Column(Float, default=0.0, nullable=False)
    aliq_cbs_esperada = Column(Float, default=0.0, nullable=False)
    aliq_pis_esperada = Column(Float, default=0.0, nullable=False)
    aliq_cofins_esperada = Column(Float, default=0.0, nullable=False)
    prioridade = Column(Integer, default=100, nullable=False)
    ativa = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


class LoteImportacao(Base):
    __tablename__ = "lotes_importacao"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    nome_arquivo = Column(String(255), nullable=False)
    hash_lote = Column(String(128), nullable=False, index=True)
    competencia_alvo = Column(String(7), nullable=True)
    total_arquivos_xml = Column(Integer, default=0, nullable=False)
    total_documentos = Column(Integer, default=0, nullable=False)
    total_itens = Column(Integer, default=0, nullable=False)
    total_divergencias = Column(Integer, default=0, nullable=False)
    valor_total_nf = Column(Float, default=0.0, nullable=False)
    status = Column(String(30), default="CONCLUIDO", nullable=False)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


class DocumentoFiscal(Base):
    __tablename__ = "documentos_fiscais"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    lote_id = Column(Integer, ForeignKey("lotes_importacao.id"), nullable=True, index=True)
    chave_acesso = Column(String(50), nullable=False, index=True)
    numero_nf = Column(String(25), nullable=True)
    serie_nf = Column(String(10), nullable=True)
    data_emissao = Column(DateTime, nullable=True)
    competencia = Column(String(7), nullable=True, index=True)
    cnpj_emitente = Column(String(20), nullable=True, index=True)
    cnpj_destinatario = Column(String(20), nullable=True, index=True)
    nome_emitente = Column(String(220), nullable=True)
    uf_emitente = Column(String(2), nullable=True)
    crt_emitente = Column(String(5), nullable=True)
    uf_destinatario = Column(String(2), nullable=True)
    valor_produtos = Column(Float, default=0.0, nullable=False)
    valor_pis = Column(Float, default=0.0, nullable=False)
    valor_cofins = Column(Float, default=0.0, nullable=False)
    valor_ibs_uf = Column(Float, default=0.0, nullable=False)
    valor_ibs_mun = Column(Float, default=0.0, nullable=False)
    valor_cbs = Column(Float, default=0.0, nullable=False)
    valor_total_nf = Column(Float, default=0.0, nullable=False)
    valor_ibs_cbs_esperado = Column(Float, default=0.0, nullable=False)
    diferenca_ibs_cbs = Column(Float, default=0.0, nullable=False)
    status_auditoria = Column(String(30), default="PENDENTE", nullable=False, index=True)
    qtd_divergencias = Column(Integer, default=0, nullable=False)
    resumo_auditoria = Column(Text, nullable=True)
    xml_raw = Column(Text, nullable=True)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)
    __table_args__ = (Index("ix_doc_esc_chave", "escritorio_id", "chave_acesso"),)


class ItemFiscal(Base):
    __tablename__ = "itens_fiscais"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    documento_id = Column(Integer, ForeignKey("documentos_fiscais.id"), nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    n_item = Column(String(10), nullable=True)
    codigo_produto = Column(String(60), nullable=True)
    descricao = Column(Text, nullable=True)
    ncm = Column(String(12), nullable=True, index=True)
    cfop = Column(String(10), nullable=True, index=True)
    valor_bruto = Column(Float, default=0.0, nullable=False)
    base_calculo_esperada = Column(Float, default=0.0, nullable=False)
    cst_pis = Column(String(10), nullable=True)
    aliq_pis_xml = Column(Float, default=0.0, nullable=False)
    valor_pis_xml = Column(Float, default=0.0, nullable=False)
    valor_pis_esperado = Column(Float, default=0.0, nullable=False)
    cst_cofins = Column(String(10), nullable=True)
    aliq_cofins_xml = Column(Float, default=0.0, nullable=False)
    valor_cofins_xml = Column(Float, default=0.0, nullable=False)
    valor_cofins_esperado = Column(Float, default=0.0, nullable=False)
    cst_ibscbs = Column(String(10), nullable=True)
    c_class_trib = Column(String(20), nullable=True)
    aliq_ibs_uf_xml = Column(Float, default=0.0, nullable=False)
    valor_ibs_uf_xml = Column(Float, default=0.0, nullable=False)
    valor_ibs_uf_esperado = Column(Float, default=0.0, nullable=False)
    valor_ibs_mun_xml = Column(Float, default=0.0, nullable=False)
    valor_ibs_mun_esperado = Column(Float, default=0.0, nullable=False)
    aliq_cbs_xml = Column(Float, default=0.0, nullable=False)
    valor_cbs_xml = Column(Float, default=0.0, nullable=False)
    valor_cbs_esperado = Column(Float, default=0.0, nullable=False)
    status_item = Column(String(30), default="PENDENTE", nullable=False)
    detalhe_divergencia = Column(Text, nullable=True)


class LogAuditoria(Base):
    __tablename__ = "logs_auditoria"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=True, index=True)
    acao = Column(String(80), nullable=False)
    detalhe = Column(Text, nullable=True)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


class RegistroCredito11001500(Base):
    __tablename__ = "registros_credito_1100_1500"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    doc_cliente = Column(String(20), nullable=False, index=True)
    competencia = Column(String(7), nullable=False, index=True)
    tipo_registro = Column(String(10), nullable=False)
    tributo = Column(String(20), nullable=False)
    origem_credito = Column(String(40), nullable=True)
    valor_credito = Column(Float, default=0.0, nullable=False)
    valor_utilizado = Column(Float, default=0.0, nullable=False)
    saldo_disponivel = Column(Float, default=0.0, nullable=False)
    observacao = Column(Text, nullable=True)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


class PendenciaFechamento(Base):
    __tablename__ = "pendencias_fechamento"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    doc_cliente = Column(String(20), nullable=False, index=True)
    competencia = Column(String(7), nullable=False, index=True)
    categoria = Column(String(60), nullable=False)
    numero_doc = Column(String(60), nullable=True)
    cliente_fornecedor = Column(String(200), nullable=True)
    resumo_pendencia = Column(Text, nullable=False)
    impacto_rs = Column(Float, default=0.0, nullable=False)
    status = Column(String(30), default="ABERTA", nullable=False, index=True)
    resolvido_em = Column(DateTime, nullable=True)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


class FonteTributariaIBSCBS(Base):
    __tablename__ = "fontes_tributarias_ibscbs"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    nome_fonte = Column(String(200), nullable=False)
    tipo_dado = Column(String(40), default="cClassTrib", nullable=False)
    url_endpoint = Column(String(500), nullable=False)
    intervalo_horas = Column(Integer, default=48, nullable=False)
    ativa = Column(Boolean, default=True, nullable=False)
    ultima_sync_em = Column(DateTime, nullable=True)
    ultimo_status = Column(String(40), nullable=True)
    ultimo_resumo = Column(Text, nullable=True)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


class ClassificacaoIBSCBSItem(Base):
    __tablename__ = "classificacoes_ibscbs_itens"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    codigo = Column(String(30), nullable=False, index=True)
    cst = Column(String(15), nullable=True, index=True)
    descricao = Column(Text, nullable=False)
    aliq_ibs_uf_ref = Column(String(20), nullable=True)
    aliq_ibs_mun_ref = Column(String(20), nullable=True)
    aliq_cbs_ref = Column(String(20), nullable=True)
    vigencia_inicio = Column(String(15), nullable=True)
    vigencia_fim = Column(String(15), nullable=True)
    origem = Column(String(300), nullable=True)
    atualizado_em = Column(DateTime, default=_utc_now, nullable=False)


class PermissaoGestor(Base):
    __tablename__ = "permissoes_gestor"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    chave_permissao = Column(String(80), nullable=False)
    permitido = Column(Boolean, default=False, nullable=False)
    atualizado_em = Column(DateTime, default=_utc_now, nullable=False)
    __table_args__ = (Index("ix_perm_esc_usr_chave", "escritorio_id", "usuario_id", "chave_permissao", unique=True),)


def _carregar_modulo_opcional(nome_modulo: str) -> Optional[Any]:
    try:
        return importlib.import_module(nome_modulo)
    except Exception:
        return None


_MOD_ESC = _carregar_modulo_opcional("escritorios_2") or _carregar_modulo_opcional("escritorios")
_MOD_PASS = _carregar_modulo_opcional("passaportes_3") or _carregar_modulo_opcional("passaportes_2") or _carregar_modulo_opcional("passaportes")
_MOD_MON_48H = _carregar_modulo_opcional("ibs_cbs_monitor_48h")
_MOD_AUD_INT = _carregar_modulo_opcional("auditoria_interna_empresa_3") or _carregar_modulo_opcional("auditoria_interna_empresa")
_MOD_PORTAL = _carregar_modulo_opcional("portal_cliente_melhorias_2") or _carregar_modulo_opcional("portal_cliente_melhorias")
_MOD_USR_CLI = _carregar_modulo_opcional("usuarios_cliente_3") or _carregar_modulo_opcional("usuarios_cliente_2") or _carregar_modulo_opcional("usuarios_cliente")

if _MOD_PASS and hasattr(_MOD_PASS, "criar_modelos_passaporte"):
    LicencaPassaporte, FaturaMensalidade = _MOD_PASS.criar_modelos_passaporte(Base)
else:
    class LicencaPassaporte(Base):  # type: ignore[no-redef]
        __tablename__ = "licencas_passaporte"
        id = Column(Integer, primary_key=True)
        escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
        usuario_id = Column(Integer, nullable=False, index=True)
        codigo_passaporte = Column(String(64), unique=True, nullable=False, index=True)
        doc_cliente = Column(String(20), nullable=False, index=True)
        tipo_pessoa = Column(String(10), default="PJ")
        nome_cliente = Column(String(220), nullable=False)
        plano = Column(String(60), default="MENSAL_PRO")
        valor_mensalidade = Column(Float, default=299.0, nullable=False)
        dia_vencimento = Column(Integer, default=10, nullable=False)
        status = Column(String(30), default="ATIVA", nullable=False, index=True)
        data_validade = Column(DateTime, nullable=True)
        observacao = Column(Text, nullable=True)
        criado_em = Column(DateTime, default=_utc_now, nullable=False)

    class FaturaMensalidade(Base):  # type: ignore[no-redef]
        __tablename__ = "mensalidades_faturas"
        id = Column(Integer, primary_key=True)
        passaporte_id = Column(Integer, ForeignKey("licencas_passaporte.id"), nullable=False, index=True)
        doc_cliente = Column(String(20), nullable=False, index=True)
        competencia = Column(String(7), nullable=False, index=True)
        valor = Column(Float, default=299.0, nullable=False)
        data_vencimento = Column(DateTime, nullable=True)
        data_pagamento = Column(DateTime, nullable=True)
        status = Column(String(30), default="EM_ABERTO", nullable=False, index=True)
        observacao = Column(Text, default="")
        criado_em = Column(DateTime, default=_utc_now, nullable=False)


def _buscar_logs_auditoria_seguro(
    session_factory: Callable[[], Any],
    escritorio_id: int,
    limite: int = 500,
) -> List[Dict[str, Any]]:
    db = session_factory()
    try:
        bind = db.get_bind()
        insp = sa_inspect(bind)
        if not insp.has_table("logs_auditoria"):
            return []
        cols_existentes = {c["name"] for c in insp.get_columns("logs_auditoria")}
        if not cols_existentes:
            return []

        candidatas = ["id", "escritorio_id", "usuario_id", "acao", "detalhe", "detalhes", "criado_em"]
        cols_select = [c for c in candidatas if c in cols_existentes]
        if not cols_select:
            return []

        sql = f"SELECT {', '.join(cols_select)} FROM logs_auditoria"
        params: Dict[str, Any] = {}
        if "escritorio_id" in cols_existentes:
            sql += " WHERE escritorio_id = :esc_id"
            params["esc_id"] = int(escritorio_id)
        order_col = "id" if "id" in cols_existentes else cols_select[0]
        sql += f" ORDER BY {order_col} DESC LIMIT :lim"
        params["lim"] = int(limite)

        rows = db.execute(text(sql), params).mappings().all()
        return [dict(r) for r in rows]
    except Exception:
        return []
    finally:
        db.close()


def _filtrar_abas_visiveis(
    abas_candidatas: List[str],
    usuario_papel: str,
    eh_gestor_empresa: bool = False,
    permissoes_func: Optional[List[str]] = None,
    modo_interno: bool = False,
    usuario: Optional[Dict[str, Any]] = None,
) -> List[str]:
    papel = str(usuario_papel or "").strip().upper()
    eh_cliente = (papel == "CLIENTE") or _usuario_eh_cliente(usuario)
    modo_interno_efetivo = (not eh_cliente) and bool(modo_interno) and (papel in {"ADMIN", "GESTOR"})
    eh_gestor = bool(eh_gestor_empresa) or (papel in {"GESTOR", "ADMIN", "CLIENTE"})

    visiveis: List[str] = []
    for nome_aba in abas_candidatas:
        if _aba_eh_passaporte_ou_mensalidade(nome_aba):
            if eh_cliente or not modo_interno_efetivo:
                continue
        if nome_aba == "🕵️ Auditoria do Sistema" and (eh_cliente or not modo_interno_efetivo or not eh_gestor):
            continue
        if nome_aba == "👥 Cadastro de Funcionários" and not eh_gestor:
            continue
        visiveis.append(nome_aba)
    return visiveis if visiveis else ["📊 Visão Geral"]


def _renderizar_metricas_divergencia(d_exp: Dict[str, Any]) -> None:
    blocos = [
        (
            "VALOR NO XML",
            str(d_exp.get("Valor XML") or "R$ 0,00"),
            f"Alíq. {d_exp.get('Alíq. XML', '0.00%')}",
            "#eff6ff",
            "#93c5fd",
            "#2563eb",
            "#1e3a8a",
        ),
        (
            "VALOR ESPERADO",
            str(d_exp.get("Valor Esperado") or "R$ 0,00"),
            f"Alíq. {d_exp.get('Alíq. Regra', '0.00%')}",
            "#ecfdf5",
            "#6ee7b7",
            "#059669",
            "#064e3b",
        ),
        (
            "DIFERENÇA APURADA",
            str(d_exp.get("Diferença") or "R$ 0,00"),
            "",
            "#fff5f5",
            "#fca5a5",
            "#dc2626",
            "#991b1b",
        ),
        (
            "BASE DE CÁLCULO",
            str(d_exp.get("Base Cálculo") or "R$ 0,00"),
            "",
            "#f8fafc",
            "#cbd5e1",
            "#475569",
            "#0f172a",
        ),
    ]

    partes: List[str] = [
        '<div style="display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:0.65rem;margin:0.2rem 0 0.75rem 0;width:100%;">'
    ]
    for rotulo, valor, pill, bg, borda, barra, cor in blocos:
        pill_html = (
            f'<div style="margin-top:0.35rem;">'
            f'<span style="display:inline-block;background:rgba(255,255,255,0.78);border:1px solid {borda};'
            f'color:{cor};font-size:0.72rem;font-weight:600;padding:0.1rem 0.45rem;border-radius:999px;">'
            f'↑ {_html.escape(pill)}</span></div>'
            if pill
            else ""
        )
        partes.append(
            f'<div style="background:{bg};border:1px solid {borda};border-left:4px solid {barra};'
            f'border-radius:10px;padding:0.75rem 0.85rem;box-shadow:0 3px 10px -6px rgba(15,23,42,0.12);min-width:0;">'
            f'<div style="font-size:0.68rem;font-weight:700;color:{cor};text-transform:uppercase;letter-spacing:0.03em;opacity:0.9;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">'
            f'{_html.escape(rotulo)}</div>'
            f'<div style="font-size:1.25rem;font-weight:700;color:{cor};line-height:1.25;margin-top:0.2rem;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">'
            f'{_html.escape(valor)}</div>'
            f'{pill_html}'
            f'</div>'
        )
    partes.append("</div>")

    html_m = "".join(partes)
    if hasattr(st, "html"):
        st.html(html_m)
    else:
        st.markdown(html_m, unsafe_allow_html=True)


def _renderizar_kpis_responsivos(
    total_docs: int,
    total_nf: Decimal,
    total_ibs_cbs_xml: Decimal,
    total_ibs_cbs_esp: Decimal,
    qtd_div: int,
) -> None:
    div_alerta = int(qtd_div or 0) > 0
    if div_alerta:
        div_bg = "linear-gradient(145deg,#fff5f5 0%,#fee2e2 100%)"
        div_borda = "#fca5a5"
        div_barra = "#dc2626"
        div_cor = "#991b1b"
    else:
        div_bg = "linear-gradient(145deg,#f0fdf4 0%,#dcfce7 100%)"
        div_borda = "#86efac"
        div_barra = "#16a34a"
        div_cor = "#166534"

    cards = [
        ("DOCUMENTOS", str(total_docs), "#eff6ff", "#93c5fd", "#2563eb", "#1e3a8a"),
        ("VALOR TOTAL NF-E", fmt_brl(total_nf), "#ecfdf5", "#6ee7b7", "#059669", "#064e3b"),
        ("IBS + CBS (XML)", fmt_brl(total_ibs_cbs_xml), "#eef2ff", "#a5b4fc", "#4f46e5", "#312e81"),
        ("IBS + CBS (ESPERADO)", fmt_brl(total_ibs_cbs_esp), "#fffbeb", "#fcd34d", "#ca8a04", "#713f12"),
        ("DIVERGENTES", str(qtd_div), div_bg, div_borda, div_barra, div_cor),
    ]

    partes: List[str] = [
        '<div class="gadfiscal-kpi-grid" style="display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:0.65rem;margin:0.25rem 0 0.85rem 0;width:100%;">'
    ]
    for rotulo, valor, bg, borda, barra, cor in cards:
        partes.append(
            f'<div style="background:{bg};border:1px solid {borda};border-left:4px solid {barra};'
            f'border-radius:10px;padding:0.75rem 0.85rem;box-shadow:0 4px 12px -6px rgba(15,23,42,0.12);min-width:0;">'
            f'<div style="font-size:0.68rem;font-weight:700;color:{cor};text-transform:uppercase;letter-spacing:0.03em;opacity:0.9;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">'
            f'{_html.escape(rotulo)}</div>'
            f'<div style="font-size:1.25rem;font-weight:700;color:{cor};line-height:1.25;margin-top:0.2rem;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">'
            f'{_html.escape(str(valor))}</div>'
            f'</div>'
        )
    partes.append("</div>")

    html_kpis = "".join(partes)
    if hasattr(st, "html"):
        st.html(html_kpis)
    else:
        st.markdown(html_kpis, unsafe_allow_html=True)


def _garantir_embed_modo_cliente(eh_modo_cliente: bool) -> None:
    if not eh_modo_cliente:
        return
    if _MOD_USR_CLI and hasattr(_MOD_USR_CLI, "garantir_embed_modo_cliente"):
        _MOD_USR_CLI.garantir_embed_modo_cliente(True)
        return
    try:
        qp = st.query_params
        if str(qp.get("modo", "") or "").strip().lower() == "interno":
            return
        if str(qp.get("embed", "") or "").strip().lower() != "true":
            js_redirect = (
                "<script>"
                "(function(){"
                "try{"
                "const u=new URL(window.location.href);"
                "if(u.searchParams.get('modo')==='interno')return;"
                "if(u.searchParams.get('embed')!=='true'){"
                "u.searchParams.set('embed','true');"
                "window.location.replace(u.toString());"
                "}"
                "}catch(_e){}"
                "})();"
                "</script>"
            )
            if hasattr(st, "html"):
                st.html(js_redirect)
            else:
                st.markdown(js_redirect, unsafe_allow_html=True)
    except Exception:
        pass


def _ocultar_chrome_streamlit(ocultar: bool = True) -> None:
    if not ocultar:
        return
    if _MOD_USR_CLI and hasattr(_MOD_USR_CLI, "ocultar_chrome_streamlit"):
        _MOD_USR_CLI.ocultar_chrome_streamlit(True)
        return
    css_chrome = (
        "<style>"
        "[data-testid='stToolbar'],"
        "[data-testid='stHeaderActionElements'],"
        "[data-testid='stDecoration'],"
        "[data-testid='stStatusWidget'],"
        "[data-testid='stAppDeployButton'],"
        "[data-testid='manage-app-button'],"
        "[data-testid='stFullScreenFrame'],"
        "[data-testid='stIframeResizerAnchor'],"
        "button[title*='fullscreen' i],"
        "button[aria-label*='fullscreen' i],"
        "[data-testid='StyledFullScreenButton'],"
        ".stDeployButton,"
        ".viewerBadge_container__r5tak,"
        ".viewerBadge_link__qRIco,"
        "[class*='viewerBadge'],"
        "[class*='profileContainer'],"
        "[class*='profilePreview'],"
        "[class*='stActionButton'],"
        "a[href*='github.com'],"
        "a[href*='streamlit.io'],"
        "a[href*='share.streamlit.io'],"
        "#MainMenu,"
        "footer{"
        "display:none !important;visibility:hidden !important;opacity:0 !important;pointer-events:none !important;"
        "}"
        "header[data-testid='stHeader']{"
        "background:transparent !important;box-shadow:none !important;height:0 !important;min-height:0 !important;"
        "}"
        "</style>"
    )
    js_chrome = (
        "<script>"
        "(function(){"
        "var sels=['[data-testid=\"stToolbar\"]','[data-testid=\"stHeaderActionElements\"]',"
        "'[data-testid=\"stDecoration\"]','[data-testid=\"stStatusWidget\"]',"
        "'[data-testid=\"stAppDeployButton\"]','[data-testid=\"manage-app-button\"]',"
        "'[data-testid=\"stFullScreenFrame\"]','[data-testid=\"stIframeResizerAnchor\"]',"
        "'[data-testid=\"StyledFullScreenButton\"]','button[title*=\"fullscreen\" i]',"
        "'button[aria-label*=\"fullscreen\" i]','.stDeployButton','[class*=\"viewerBadge\"]',"
        "'[class*=\"profileContainer\"]','[class*=\"profilePreview\"]',"
        "'a[href*=\"github.com\"]','a[href*=\"streamlit.io\"]','a[href*=\"share.streamlit.io\"]',"
        "'#MainMenu','footer'];"
        "function bloquearFullscreenEmDoc(doc){"
        "if(!doc||doc.__gadfFullscreenBlocked)return;"
        "doc.__gadfFullscreenBlocked=true;"
        "function interceptar(e){"
        "var alvo=e.target;"
        "if(!alvo||!alvo.closest)return;"
        "var containerFs=alvo.closest('[data-testid=\"stFullScreenFrame\"], [data-testid=\"StyledFullScreenButton\"], [title*=\"fullscreen\" i], [aria-label*=\"fullscreen\" i]');"
        "var txt=((alvo.innerText||alvo.textContent||alvo.getAttribute('aria-label')||alvo.getAttribute('title')||'')+'').trim().toLowerCase();"
        "if(containerFs||txt.indexOf('fullscreen')!==-1){"
        "e.preventDefault();"
        "e.stopPropagation();"
        "if(typeof e.stopImmediatePropagation==='function'){e.stopImmediatePropagation();}"
        "return false;"
        "}"
        "}"
        "['click','mousedown','pointerdown','dblclick','touchstart'].forEach(function(ev){"
        "doc.addEventListener(ev,interceptar,true);"
        "});"
        "try{"
        "var win=doc.defaultView;"
        "if(win&&win.Element&&win.Element.prototype&&!win.Element.prototype.__gadfOrigRequestFullscreen){"
        "win.Element.prototype.__gadfOrigRequestFullscreen=win.Element.prototype.requestFullscreen;"
        "win.Element.prototype.requestFullscreen=function(){return Promise.resolve();};"
        "}"
        "if(win&&win.HTMLElement&&win.HTMLElement.prototype&&!win.HTMLElement.prototype.__gadfOrigRequestFullscreen){"
        "win.HTMLElement.prototype.__gadfOrigRequestFullscreen=win.HTMLElement.prototype.requestFullscreen;"
        "win.HTMLElement.prototype.requestFullscreen=function(){return Promise.resolve();};"
        "}"
        "if(win&&win.document&&!win.document.__gadfOrigExitFullscreen){"
        "win.document.__gadfOrigExitFullscreen=win.document.exitFullscreen;"
        "win.document.exitFullscreen=function(){return Promise.resolve();};"
        "}"
        "}catch(_e){}"
        "}"
        "function hideInDoc(doc){"
        "if(!doc)return;"
        "try{"
        "bloquearFullscreenEmDoc(doc);"
        "sels.forEach(function(s){"
        "doc.querySelectorAll(s).forEach(function(el){"
        "el.style.setProperty('display','none','important');"
        "el.style.setProperty('visibility','hidden','important');"
        "el.style.setProperty('opacity','0','important');"
        "el.style.setProperty('pointer-events','none','important');"
        "});"
        "});"
        "doc.querySelectorAll('a, button, div, span').forEach(function(el){"
        "if(!el||el.id==='root')return;"
        "var t=((el.innerText||el.textContent||el.getAttribute('aria-label')||el.getAttribute('title')||'')+'').trim().toLowerCase();"
        "if(t==='fullscreen'||t==='built with streamlit'||t.indexOf('fullscreen')!==-1||t.indexOf('built with streamlit')!==-1){"
        "var alvo=(el.tagName==='A'||el.tagName==='BUTTON')&&el.parentElement&&el.parentElement.childElementCount<=2?el.parentElement:el;"
        "alvo.style.setProperty('display','none','important');"
        "alvo.style.setProperty('visibility','hidden','important');"
        "alvo.style.setProperty('opacity','0','important');"
        "alvo.style.setProperty('pointer-events','none','important');"
        "}"
        "});"
        "doc.querySelectorAll('body > div, body > span, body > a').forEach(function(el){"
        "if(el.id==='root')return;"
        "var cs=window.getComputedStyle(el);"
        "var b=parseInt(cs.bottom||'999',10);"
        "var r=parseInt(cs.right||'999',10);"
        "var l=parseInt(cs.left||'999',10);"
        "if((cs.position==='fixed'||cs.position==='sticky')&&b<=110&&(r<=260||l<=260)){"
        "el.style.setProperty('display','none','important');"
        "}"
        "});"
        "}catch(_e){}"
        "}"
        "function hideChrome(){"
        "hideInDoc(document);"
        "try{if(window.parent&&window.parent!==window&&window.parent.document){hideInDoc(window.parent.document);}}catch(_e){}"
        "}"
        "hideChrome();"
        "if(document.documentElement&&typeof MutationObserver!=='undefined'){"
        "new MutationObserver(hideChrome).observe(document.documentElement,{childList:true,subtree:true});"
        "}"
        "try{"
        "if(window.parent&&window.parent!==window&&window.parent.document&&window.parent.document.documentElement&&typeof MutationObserver!=='undefined'){"
        "new MutationObserver(hideChrome).observe(window.parent.document.documentElement,{childList:true,subtree:true});"
        "}"
        "}catch(_e){}"
        "})();"
        "</script>"
    )
    if hasattr(st, "html"):
        st.html(css_chrome + js_chrome)
    else:
        st.markdown(css_chrome + js_chrome, unsafe_allow_html=True)


def _aplicar_tema_moderno() -> None:
    css_moderno = (
        "<style>"
        "@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');"
        "html,body,[class*=\"css\"],.stMarkdown,.stText,.stDataFrame{"
        "font-family:'Plus+Jakarta+Sans',-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;"
        "}"
        ".stApp{background:linear-gradient(180deg,#f8fafc 0%,#f1f5f9 100%);color:#0f172a;}"
        ".main .block-container{padding-top:1.5rem;padding-bottom:2.5rem;max-width:1440px;}"
        "[data-testid=\"stSidebar\"]{background:linear-gradient(180deg,#ffffff 0%,#f8fafc 100%);border-right:1px solid #e2e8f0;}"
        "[data-testid=\"stSidebar\"] .block-container{padding-top:1.25rem;}"
        ".gadfiscal-header{"
        "background:linear-gradient(135deg,#0f172a 0%,#1e293b 55%,#1d4ed8 140%);"
        "color:#ffffff;padding:1.25rem 1.5rem;border-radius:14px;"
        "border:1px solid rgba(148,163,184,0.22);"
        "box-shadow:0 8px 24px -12px rgba(15,23,42,0.35);margin-bottom:1.1rem;"
        "}"
        ".gadfiscal-header-title{font-size:1.45rem;font-weight:700;letter-spacing:-0.02em;margin:0 0 0.25rem 0;color:#ffffff;}"
        ".gadfiscal-header-sub{font-size:0.88rem;color:#cbd5e1;margin:0;}"
        ".gadfiscal-badge{"
        "display:inline-block;background:rgba(255,255,255,0.14);"
        "border:1px solid rgba(255,255,255,0.22);color:#f8fafc;"
        "padding:0.16rem 0.55rem;border-radius:999px;font-size:0.76rem;font-weight:600;margin-left:0.35rem;"
        "}"
        "[data-testid=\"stMetric\"]{"
        "background:#ffffff;border:1px solid #e2e8f0;border-radius:12px;"
        "padding:0.9rem 1rem;box-shadow:0 2px 8px -4px rgba(15,23,42,0.08);"
        "}"
        "[data-testid=\"stMetricValue\"]{font-size:1.32rem !important;font-weight:700 !important;color:#0f172a !important;}"
        "[data-testid=\"stMetricLabel\"]{"
        "font-size:0.78rem !important;font-weight:600 !important;color:#64748b !important;"
        "text-transform:uppercase;letter-spacing:0.03em;"
        "}"
        "[data-testid=\"stDataFrame\"]{"
        "border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;"
        "background:#ffffff;box-shadow:0 2px 8px -4px rgba(15,23,42,0.06);"
        "}"
        "[data-testid=\"stForm\"]{"
        "background:#ffffff;border:1px solid #e2e8f0;border-radius:12px;"
        "padding:1rem 1.1rem;box-shadow:0 2px 8px -4px rgba(15,23,42,0.05);"
        "}"
        "[data-testid=\"stExpander\"]{background:#ffffff;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;}"
        ".stButton > button,.stDownloadButton > button,.stFormSubmitButton > button{"
        "border-radius:9px !important;font-weight:600 !important;"
        "}"
        ".gadfiscal-login-box{"
        "max-width:460px;margin:2rem auto 0.5rem auto;"
        "background:linear-gradient(145deg,#090d16 0%,#0f172a 55%,#13203b 100%);"
        "border:1px solid rgba(56,189,248,0.35);border-radius:16px;padding:1.6rem 1.75rem;"
        "box-shadow:0 14px 32px -12px rgba(2,132,199,0.28),0 0 0 1px rgba(129,140,248,0.14);"
        "}"
        ".gadfiscal-login-kicker{"
        "display:inline-flex;align-items:center;gap:0.35rem;"
        "font-size:0.72rem;font-weight:700;color:#38bdf8;"
        "background:rgba(56,189,248,0.12);border:1px solid rgba(56,189,248,0.3);"
        "padding:0.2rem 0.6rem;border-radius:999px;text-transform:uppercase;letter-spacing:0.06em;"
        "}"
        ".gadfiscal-login-title{"
        "margin:0.65rem 0 0.35rem 0;font-size:1.45rem;font-weight:700;letter-spacing:-0.02em;"
        "background:linear-gradient(90deg,#ffffff 0%,#bae6fd 55%,#a5b4fc 100%);"
        "-webkit-background-clip:text;-webkit-text-fill-color:transparent;"
        "}"
        ".gadfiscal-login-sub{"
        "margin:0;font-size:0.86rem;color:#cbd5e1;line-height:1.45;"
        "}"
        ".gadfiscal-login-tags{"
        "display:flex;flex-wrap:wrap;gap:0.4rem;margin-top:0.85rem;"
        "}"
        ".gadfiscal-login-tag{"
        "font-size:0.72rem;font-weight:600;color:#e0f2fe;"
        "background:rgba(30,41,59,0.85);border:1px solid rgba(129,140,248,0.35);"
        "padding:0.2rem 0.55rem;border-radius:8px;"
        "}"
        "@media (max-width: 1100px) {.gadfiscal-kpi-grid { grid-template-columns: repeat(2, minmax(0, 1fr)) !important; }}@media (max-width: 600px) {.gadfiscal-kpi-grid { grid-template-columns: 1fr !important; }}</style>"
    )
    if hasattr(st, "html"):
        st.html(css_moderno)
    else:
        st.markdown(css_moderno, unsafe_allow_html=True)


def _aplicar_estilo_abas_seguro(nomes_abas: List[str]) -> None:
    paleta: Dict[str, Tuple[str, str, str, str]] = {
        "📊 Visão Geral": ("#1d4ed8", "#eff6ff", "#93c5fd", "#dbeafe"),
        "🧾 Auditoria de Itens": ("#0f766e", "#f0fdfa", "#5eead4", "#ccfbf1"),
        "⚠️ Divergências e Checklist": ("#b91c1c", "#fef2f2", "#fca5a5", "#fee2e2"),
        "💳 Cruzamento XML × SPED": ("#6d28d9", "#f5f3ff", "#c4b5fd", "#ede9fe"),
        "📣 Cobrança e Causa Raiz": ("#c2410c", "#fff7ed", "#fdba74", "#ffedd5"),
        "📂 Importar XMLs / SPED": ("#0369a1", "#f0f9ff", "#7dd3fc", "#e0f2fe"),
        "📌 Regras Tributárias": ("#4338ca", "#eef2ff", "#a5b4fc", "#e0e7ff"),
        "📦 Lotes e Exportação": ("#7e22ce", "#faf5ff", "#d8b4fe", "#f3e8ff"),
        "👥 Cadastro de Clientes": ("#15803d", "#f0fdf4", "#86efac", "#dcfce7"),
        "🌐 Fontes IBS/CBS (48h)": ("#0e7490", "#ecfeff", "#67e8f9", "#cffafe"),
        "👥 Cadastro de Funcionários": ("#334155", "#f8fafc", "#94a3b8", "#e2e8f0"),
        "🕵️ Auditoria do Sistema": ("#0f172a", "#f1f5f9", "#94a3b8", "#e2e8f0"),
        "🎟️ Passaportes e Mensalidades": ("#be185d", "#fdf2f8", "#f9a8d4", "#fce7f3"),
    }

    regras_css: List[str] = [
        '[data-testid="stTabs"] [data-baseweb="tab-list"],'
        '[data-testid="stTabs"] [role="tablist"]{'
        "display:flex !important;flex-wrap:wrap !important;gap:0.45rem !important;"
        "padding:0.25rem 0 0.5rem 0 !important;border-bottom:none !important;box-shadow:none !important;"
        "}",
        '[data-testid="stTabs"] [data-baseweb="tab-highlight"],'
        '[data-testid="stTabs"] [data-baseweb="tab-border"],'
        '[data-testid="stTabHighlight"]{'
        "display:none !important;opacity:0 !important;height:0 !important;background:transparent !important;"
        "}",
        '[data-testid="stTabs"] button[role="tab"],'
        '[data-testid="stTabs"] button[baseweb="tab"]{'
        "border-radius:0.6rem !important;padding:0.42rem 0.8rem !important;"
        "margin:0 !important;border-bottom:none !important;"
        "}",
    ]

    for nome in nomes_abas:
        txt, bg, border, active_bg = paleta.get(
            nome, ("#1e293b", "#f8fafc", "#94a3b8", "#e2e8f0")
        )
        rotulo_limpo = re.sub(r"^[^A-Za-zÀ-ÿ0-9]+\s*", "", nome).strip()
        for alvo in (nome, rotulo_limpo):
            if not alvo:
                continue
            esc_alvo = alvo.replace('"', '\\"')
            sel = f'[data-testid="stTabs"] button[role="tab"][aria-label*="{esc_alvo}"]'
            regras_css.append(
                f"{sel}{{background-color:{bg} !important;color:{txt} !important;border:1.5px solid {border} !important;}}"
                f"{sel} *,{sel} p,{sel} span,{sel} div{{color:{txt} !important;}}"
                f'{sel}[aria-selected="true"]{{background-color:{active_bg} !important;color:{txt} !important;'
                f"border:2px solid {txt} !important;font-weight:700 !important;}}"
            )

    bloco_style = "<style>" + "".join(regras_css) + "</style>"
    if hasattr(st, "html"):
        st.html(bloco_style)
    else:
        st.markdown(bloco_style, unsafe_allow_html=True)


def _chamar_opcional(modulo: Optional[Any], nome_fn: str, kwargs: Dict[str, Any], fallback: Callable[..., Any]) -> Any:
    fn = getattr(modulo, nome_fn, None) if modulo is not None else None
    if not callable(fn):
        return fallback(**kwargs)
    try:
        sig = inspect.signature(fn)
        params = set(sig.parameters.keys())
        tem_kwargs = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values())
        filtrados = kwargs if tem_kwargs else {k: v for k, v in kwargs.items() if k in params}
        return fn(**filtrados)
    except Exception as exc:
        st.warning(f"Aviso em `{nome_fn}`: {exc}")
        return fallback(**kwargs)


def _selecionar_regra_segura(regras: List[Any], doc_obj: Any, item_obj: Any = None) -> Optional[Any]:
    if not regras or not callable(selecionar_regra):
        return None
    try:
        sig = inspect.signature(selecionar_regra)
        params = [
            p for p in sig.parameters.values()
            if p.kind in (inspect.Parameter.POSITIONAL_ONLY, inspect.Parameter.POSITIONAL_OR_KEYWORD)
        ]
        tem_var_pos = any(p.kind == inspect.Parameter.VAR_POSITIONAL for p in sig.parameters.values())
        if not tem_var_pos:
            if len(params) == 0:
                return selecionar_regra()
            if len(params) == 1:
                return selecionar_regra(regras)
            if len(params) == 2:
                n0 = (params[0].name or "").lower()
                if "doc" in n0 or "nf" in n0:
                    return selecionar_regra(doc_obj, regras)
                return selecionar_regra(regras, doc_obj)
            if len(params) >= 3:
                return selecionar_regra(regras, doc_obj, item_obj)
    except Exception:
        pass

    for args in (
        (regras, doc_obj, item_obj),
        (regras, doc_obj),
        (doc_obj, regras),
        (regras,),
    ):
        try:
            return selecionar_regra(*args)
        except TypeError:
            continue
        except Exception:
            break

    ativas = [r for r in regras if getattr(r, "ativa", True)]
    return ativas[0] if ativas else regras[0]


def _recalcular_auditoria_segura(**kwargs: Any) -> Tuple[int, List[str]]:
    fn = getattr(engine_mod, "auditar_lote_ou_escritorio", None)
    if callable(fn):
        try:
            sig = inspect.signature(fn)
            params = set(sig.parameters.keys())
            tem_kwargs = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values())
            filtrados = kwargs if tem_kwargs else {k: v for k, v in kwargs.items() if k in params}
            res = fn(**filtrados)
            if isinstance(res, tuple) and len(res) == 2:
                return int(res[0] or 0), list(res[1] or [])
            return int(res or 0), []
        except Exception as exc:
            return 0, [str(exc)]

    db = SessionLocal()
    alterados = 0
    try:
        esc_id = int(kwargs.get("escritorio_id") or 1)
        doc_esc = somente_digitos(kwargs.get("doc_cliente_restrito") or "")
        q = db.query(DocumentoFiscal).filter(DocumentoFiscal.escritorio_id == esc_id)
        if doc_esc:
            q = q.filter(or_(DocumentoFiscal.cnpj_emitente == doc_esc, DocumentoFiscal.cnpj_destinatario == doc_esc))
        docs_db = q.all()
        regras_db = db.query(RegraTributaria).filter(RegraTributaria.escritorio_id == esc_id, RegraTributaria.ativa.is_(True)).all()
        for d in docs_db:
            itens_d = db.query(ItemFiscal).filter(ItemFiscal.documento_id == d.id).all()
            regra_sel = _selecionar_regra_segura(regras_db, d, itens_d[0] if itens_d else None)
            esp_ibs_cbs = ZERO
            divs = 0
            for it in itens_d:
                av = avaliar_classificacao_item_ibs_cbs(it, d, regra_sel)
                esp_ibs_cbs += (
                    to_decimal(av.get("valor_ibs_uf_esperado", 0), ZERO)
                    + to_decimal(av.get("valor_ibs_mun_esperado", 0), ZERO)
                    + to_decimal(av.get("valor_cbs_esperado", 0), ZERO)
                )
                if av.get("divergente"):
                    divs += 1
                    it.status_item = "DIVERGENTE"
                    it.detalhe_divergencia = av.get("motivo") or "Divergência identificada"
                else:
                    it.status_item = "CONFORME"
            xml_ibs_cbs = to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)
            d.valor_ibs_cbs_esperado = float(q2(esp_ibs_cbs))
            d.diferenca_ibs_cbs = float(q2(xml_ibs_cbs - esp_ibs_cbs))
            d.qtd_divergencias = divs
            d.status_auditoria = (
                "DIVERGENTE"
                if divs > 0 or abs(to_decimal(d.diferenca_ibs_cbs, ZERO)) > TOLERANCIA_DECIMAL
                else "CONFORME"
            )
            if d.status_auditoria == "DIVERGENTE" and not (d.resumo_auditoria or "").strip():
                d.resumo_auditoria = f"{divs} item(ns) com divergência fiscal."
            alterados += 1
        db.commit()
        return alterados, []
    finally:
        db.close()


def _enriquecer_explicacoes_divergencias(
    doc_obj: Any,
    itens_doc: List[Any],
    regras: List[Any],
    exps_brutas: List[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    if not exps_brutas:
        return []

    itens_por_num: Dict[str, Any] = {}
    for it in itens_doc or []:
        n_key = str(getattr(it, "n_item", "") or "").strip()
        if n_key:
            itens_por_num[n_key] = it

    crt_doc = str(getattr(doc_obj, "crt_emitente", "") or "Não informado")
    uf_emit = str(getattr(doc_obj, "uf_emitente", "") or "--")
    uf_dest = str(getattr(doc_obj, "uf_destinatario", "") or "--")

    detalhadas: List[Dict[str, Any]] = []
    for idx_e, row in enumerate(exps_brutas, start=1):
        item_txt = str(row.get("item") or "")
        tributo = str(row.get("tributo") or "").strip().upper()
        categoria = str(row.get("categoria_classe") or row.get("categoria") or "Divergência Fiscal").strip()
        val_xml_str = str(row.get("xml") or "R$ 0,00").strip()
        val_esp_str = str(row.get("esperado") or "R$ 0,00").strip()
        dif_str = str(row.get("diferenca") or "R$ 0,00").strip()
        formula_orig = str(row.get("formula") or "").strip()

        m_num = re.search(r"Item\s+(\d+)", item_txt, flags=re.IGNORECASE)
        it_obj = itens_por_num.get(m_num.group(1)) if m_num else (
            itens_doc[idx_e - 1] if idx_e - 1 < len(itens_doc) else None
        )

        regra_sel = _selecionar_regra_segura(regras, doc_obj, it_obj) if regras else None
        nome_regra = (
            f"#{getattr(regra_sel, 'id', '?')} — {getattr(regra_sel, 'nome_regra', 'Regra')} "
            f"(Prioridade {getattr(regra_sel, 'prioridade', '--')})"
            if regra_sel is not None
            else "Regra Padrão do Sistema (sem regra específica vinculada)"
        )

        desc_prod = str(getattr(it_obj, "descricao", "") or "").strip() if it_obj else ""
        base_calc = (
            to_decimal(getattr(it_obj, "base_calculo_esperada", None), ZERO)
            if it_obj
            else ZERO
        )
        if base_calc <= ZERO and it_obj is not None:
            base_calc = to_decimal(getattr(it_obj, "valor_bruto", 0), ZERO)

        cst_pis = str(getattr(it_obj, "cst_pis", "") or "--") if it_obj else "--"
        cst_cof = str(getattr(it_obj, "cst_cofins", "") or "--") if it_obj else "--"
        cst_ibscbs = str(getattr(it_obj, "cst_ibscbs", "") or "--") if it_obj else "--"
        c_class = str(getattr(it_obj, "c_class_trib", "") or "--") if it_obj else "--"

        aliq_xml = ZERO
        aliq_esp = ZERO
        cst_ref = "--"
        if it_obj is not None:
            if tributo == "IBS_UF":
                aliq_xml = to_decimal(getattr(it_obj, "aliq_ibs_uf_xml", 0), ZERO)
                aliq_esp = to_decimal(getattr(regra_sel, "aliq_ibs_uf_esperada", 0), ZERO) if regra_sel else ZERO
                cst_ref = f"CST {cst_ibscbs} | cClassTrib {c_class}"
            elif tributo == "IBS_MUN":
                aliq_xml = ZERO
                aliq_esp = to_decimal(getattr(regra_sel, "aliq_ibs_mun_esperada", 0), ZERO) if regra_sel else ZERO
                cst_ref = f"CST {cst_ibscbs} | cClassTrib {c_class}"
            elif tributo == "CBS":
                aliq_xml = to_decimal(getattr(it_obj, "aliq_cbs_xml", 0), ZERO)
                aliq_esp = to_decimal(getattr(regra_sel, "aliq_cbs_esperada", 0), ZERO) if regra_sel else ZERO
                cst_ref = f"CST {cst_ibscbs} | cClassTrib {c_class}"
            elif tributo == "PIS":
                aliq_xml = to_decimal(getattr(it_obj, "aliq_pis_xml", 0), ZERO)
                aliq_esp = to_decimal(getattr(regra_sel, "aliq_pis_esperada", 0), ZERO) if regra_sel else ZERO
                cst_ref = f"CST PIS {cst_pis}"
            elif tributo == "COFINS":
                aliq_xml = to_decimal(getattr(it_obj, "aliq_cofins_xml", 0), ZERO)
                aliq_esp = to_decimal(getattr(regra_sel, "aliq_cofins_esperada", 0), ZERO) if regra_sel else ZERO
                cst_ref = f"CST COFINS {cst_cof}"

        if aliq_esp <= ZERO and base_calc > ZERO:
            num_esp = to_decimal(
                val_esp_str.replace("R$", "").replace(".", "").replace(",", ".").strip(),
                ZERO,
            )
            if num_esp > ZERO:
                aliq_esp = q2((num_esp / base_calc) * Decimal("100"))

        formula_completa = (
            f"{fmt_brl(base_calc)} × {aliq_esp:.2f}% = {val_esp_str}"
            if base_calc > ZERO and aliq_esp > ZERO
            else formula_orig
        )

        cat_low = categoria.lower()
        if "não destacado" in cat_low or val_xml_str in {"R$ 0,00", "0,00"}:
            motivo_detalhado = (
                f"O XML informou {val_xml_str} (alíquota {aliq_xml:.2f}%) para {tributo}, porém pela regra "
                f"'{nome_regra}' aplicada ao emitente (CRT {crt_doc}, operação {uf_emit}→{uf_dest}, {cst_ref}), "
                f"há incidência esperada de {aliq_esp:.2f}% sobre a base de {fmt_brl(base_calc)}, resultando em "
                f"{val_esp_str} (omissão/falta de destaque de {dif_str})."
            )
        elif "arredondamento" in cat_low:
            motivo_detalhado = (
                f"A diferença de {dif_str} entre o XML ({val_xml_str}) e o esperado ({val_esp_str}) decorre de "
                f"arredondamento ou truncamento decimal no cálculo de {tributo} ({formula_completa}) sob a regra "
                f"'{nome_regra}' ({cst_ref})."
            )
        else:
            motivo_detalhado = (
                f"Para o enquadramento ({cst_ref}, CRT {crt_doc}, {uf_emit}→{uf_dest}), o sistema selecionou a regra "
                f"'{nome_regra}' com alíquota esperada de {aliq_esp:.2f}% sobre a base de {fmt_brl(base_calc)}, "
                f"apurando {val_esp_str} ({formula_completa}). Como o XML destacou {val_xml_str} "
                f"(alíquota {aliq_xml:.2f}%), constatou-se divergência material de {dif_str}."
            )

        detalhadas.append({
            "Item": item_txt,
            "Produto": desc_prod or "--",
            "Tributo": tributo,
            "Classificação": categoria,
            "Enquadramento": cst_ref,
            "Base Cálculo": fmt_brl(base_calc),
            "Alíq. XML": f"{aliq_xml:.2f}%",
            "Alíq. Regra": f"{aliq_esp:.2f}%",
            "Valor XML": val_xml_str,
            "Valor Esperado": val_esp_str,
            "Diferença": dif_str,
            "Fórmula Completa": formula_completa,
            "Regra Aplicada": nome_regra,
            "Como o Sistema Concluiu": motivo_detalhado,
        })

    return detalhadas


def _registrar_log_auditoria(
    escritorio_id: int,
    usuario_id: Optional[int],
    usuario_nome: str,
    acao: str,
    detalhes: str = "",
    doc_cliente: str = "",
) -> None:
    try:
        doc_limpo = somente_digitos(doc_cliente)
        txt = f"[{usuario_nome}] {detalhes}".strip()
        if doc_limpo:
            txt = f"CNPJ/CPF: {doc_limpo} | {txt}"
        db = SessionLocal()
        try:
            db.add(
                LogAuditoria(
                    escritorio_id=int(escritorio_id or 1),
                    usuario_id=int(usuario_id) if usuario_id is not None else None,
                    acao=str(acao or "ACAO")[:80],
                    detalhe=txt,
                )
            )
            db.commit()
        finally:
            db.close()
    except Exception:
        pass


def _garantir_schema_atualizado() -> None:
    Base.metadata.create_all(bind=engine)
    if _MOD_PASS and hasattr(_MOD_PASS, "_garantir_colunas_passaporte"):
        try:
            _MOD_PASS._garantir_colunas_passaporte(engine)
        except Exception:
            pass
    if _MOD_USR_CLI and hasattr(_MOD_USR_CLI, "_garantir_tabela_usuario_cliente"):
        try:
            _MOD_USR_CLI._garantir_tabela_usuario_cliente(engine)
        except Exception:
            pass
    with engine.begin() as conn:
        for ddl in (
            "ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS login VARCHAR(120)",
            "CREATE UNIQUE INDEX IF NOT EXISTS ix_usuarios_login ON usuarios (login)",
            "ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS doc_cliente_restrito VARCHAR(20)",
            "ALTER TABLE empresas_cadastro ADD COLUMN IF NOT EXISTS doc_cliente VARCHAR(20)",
            "ALTER TABLE empresas_cadastro ADD COLUMN IF NOT EXISTS nome_fantasia VARCHAR(220)",
            "ALTER TABLE empresas_cadastro ADD COLUMN IF NOT EXISTS crt VARCHAR(5) NOT NULL DEFAULT '3'",
            "ALTER TABLE empresas_cadastro ADD COLUMN IF NOT EXISTS uf VARCHAR(2) NOT NULL DEFAULT 'RJ'",
            "ALTER TABLE empresas_cadastro ADD COLUMN IF NOT EXISTS ativo BOOLEAN NOT NULL DEFAULT TRUE",
            "ALTER TABLE empresas_cadastro ADD COLUMN IF NOT EXISTS criado_em TIMESTAMP WITHOUT TIME ZONE NOT NULL DEFAULT NOW()",
            "ALTER TABLE regras_tributarias ADD COLUMN IF NOT EXISTS usuario_id INTEGER",
            "ALTER TABLE regras_tributarias ADD COLUMN IF NOT EXISTS regime_tributario VARCHAR(40)",
            "ALTER TABLE regras_tributarias ADD COLUMN IF NOT EXISTS prioridade INTEGER NOT NULL DEFAULT 100",
            "ALTER TABLE documentos_fiscais ADD COLUMN IF NOT EXISTS cnpj_destinatario VARCHAR(20)",
            "ALTER TABLE logs_auditoria ADD COLUMN IF NOT EXISTS usuario_id INTEGER",
            "ALTER TABLE logs_auditoria ADD COLUMN IF NOT EXISTS acao VARCHAR(80) NOT NULL DEFAULT 'ACAO'",
            "ALTER TABLE logs_auditoria ADD COLUMN IF NOT EXISTS detalhe TEXT",
            "ALTER TABLE logs_auditoria ADD COLUMN IF NOT EXISTS criado_em TIMESTAMP WITHOUT TIME ZONE NOT NULL DEFAULT NOW()",
            "CREATE INDEX IF NOT EXISTS ix_doc_esc_dest ON documentos_fiscais (escritorio_id, cnpj_destinatario)",
        ):
            conn.execute(text(ddl))


@st.cache_resource(show_spinner="Inicializando banco e estrutura do GADFISCAL...")
def _seed_dados_iniciais() -> bool:
    _garantir_schema_atualizado()
    db = SessionLocal()
    try:
        esc = db.query(Escritorio).filter(Escritorio.cnpj == "12345678000199").first()
        if not esc:
            esc = Escritorio(nome="Escritório Contábil Modelo IBS/CBS", cnpj="12345678000199", ativo=True)
            db.add(esc)
            db.flush()

        admin_nome = _obter_config("GADFISCAL_ADMIN_NOME", "Administrador Fiscal").strip()
        admin_login = _normalizar_chave_login(_obter_config("GADFISCAL_ADMIN_LOGIN", "admin")) or "admin"
        admin_email = _obter_config("GADFISCAL_ADMIN_EMAIL", "admin@gadfiscal.com.br").strip().lower()
        senha_admin_seed = _obter_config(
            "GADFISCAL_SEED_ADMIN_PASSWORD",
            _obter_config("GADFISCAL_ADMIN_SENHA", "Admin@123456"),
        )
        admin = (
            db.query(Usuario)
            .filter(or_(Usuario.login == admin_login, Usuario.nome.ilike(admin_nome), Usuario.email == admin_email))
            .first()
        )
        if not admin:
            admin = Usuario(
                escritorio_id=esc.id,
                nome=admin_nome,
                login=admin_login,
                email=admin_email,
                senha_hash=_hash_senha(senha_admin_seed),
                papel="ADMIN",
                doc_cliente_restrito=None,
                ativo=True,
            )
            db.add(admin)
            db.flush()
        elif not (getattr(admin, "login", "") or "").strip():
            admin.login = admin_login

        if db.query(RegraTributaria).filter(RegraTributaria.escritorio_id == esc.id).count() == 0:
            db.add(
                RegraTributaria(
                    escritorio_id=esc.id,
                    usuario_id=admin.id,
                    nome_regra="Padrão Transição IBS/CBS (0,90% CBS + 0,10% IBS UF)",
                    regime_tributario="LUCRO_REAL",
                    crt_emitente="3",
                    cfop="",
                    ncm_prefixo="",
                    cst_ibscbs="",
                    c_class_trib="",
                    aliq_ibs_uf_esperada=0.10,
                    aliq_ibs_mun_esperada=0.00,
                    aliq_cbs_esperada=0.90,
                    aliq_pis_esperada=1.65,
                    aliq_cofins_esperada=7.60,
                    prioridade=100,
                    ativa=True,
                )
            )

        if db.query(FonteTributariaIBSCBS).filter(FonteTributariaIBSCBS.escritorio_id == esc.id).count() == 0:
            for fnt in URLS_PADRAO_IBSCBS:
                db.add(
                    FonteTributariaIBSCBS(
                        escritorio_id=esc.id,
                        nome_fonte=fnt["nome"],
                        tipo_dado=fnt["tipo_dado"],
                        url_endpoint=fnt["url"],
                        intervalo_horas=int(fnt.get("intervalo_horas", 48)),
                        ativa=bool(fnt.get("ativa", True)),
                        ultimo_status="AGUARDANDO",
                        ultimo_resumo="Cadastrada para verificação automática a cada 48h.",
                    )
                )

        db.commit()
        return True
    finally:
        db.close()


def _autenticar_usuario(login_funcionario: str, senha: str) -> Optional[Dict[str, Any]]:
    _garantir_schema_atualizado()
    login_key = _normalizar_chave_login(login_funcionario)
    nome_norm = _normalizar_nome_login(login_funcionario)
    if (not login_key and not nome_norm) or not senha:
        return None
    db = SessionLocal()
    try:
        ativos = db.query(Usuario).filter(Usuario.ativo.is_(True)).order_by(Usuario.id.asc()).all()
        por_login = [
            u
            for u in ativos
            if login_key
            and _normalizar_chave_login(getattr(u, "login", "") or "") == login_key
            and _verificar_hash_senha(senha, u.senha_hash)
        ]
        if len(por_login) == 1:
            usr = por_login[0]
        elif len(por_login) > 1:
            return None
        else:
            por_nome = [
                u
                for u in ativos
                if not _normalizar_chave_login(getattr(u, "login", "") or "")
                and nome_norm
                and _normalizar_nome_login(u.nome) == nome_norm
                and _verificar_hash_senha(senha, u.senha_hash)
            ]
            if len(por_nome) != 1:
                return None
            usr = por_nome[0]

        esc = db.query(Escritorio).filter(Escritorio.id == usr.escritorio_id, Escritorio.ativo.is_(True)).first()
        if not esc:
            return None
        login_efetivo = getattr(usr, "login", "") or usr.nome
        _registrar_log_auditoria(
            esc.id,
            usr.id,
            usr.nome,
            "LOGIN_SUCESSO",
            f"Login '{login_efetivo}' ({usr.papel})",
        )
        return {
            "id": usr.id,
            "escritorio_id": usr.escritorio_id,
            "nome": usr.nome,
            "login": login_efetivo,
            "email": usr.email,
            "papel": (usr.papel or "ANALISTA").upper(),
            "doc_cliente_restrito": somente_digitos(usr.doc_cliente_restrito or ""),
            "escritorio_nome": esc.nome,
            "escritorio_cnpj": esc.cnpj,
        }
    finally:
        db.close()


def _validar_senha_gestor(
    escritorio_id: int,
    senha_informada: str,
    usuario: Dict[str, Any],
    acao: str = "EXCLUSAO",
) -> Tuple[bool, str]:
    senha_limpa = (senha_informada or "").strip()
    if not senha_limpa:
        return False, "Informe a senha de um usuário GESTOR ou ADMIN ativo do escritório."
    db = SessionLocal()
    try:
        gestores = (
            db.query(Usuario)
            .filter(
                Usuario.escritorio_id == int(escritorio_id),
                Usuario.ativo.is_(True),
                Usuario.papel.in_(["ADMIN", "GESTOR"]),
            )
            .all()
        )
        for g in gestores:
            if _verificar_hash_senha(senha_limpa, g.senha_hash):
                _registrar_log_auditoria(
                    escritorio_id,
                    usuario.get("id"),
                    usuario.get("nome", ""),
                    f"{acao}_AUTORIZADA",
                    f"Por {g.nome}",
                )
                return True, f"Autorizado por {g.nome}."
        _registrar_log_auditoria(
            escritorio_id,
            usuario.get("id"),
            usuario.get("nome", ""),
            f"{acao}_NEGADA",
            "Senha inválida",
        )
        return False, "Senha inválida de Gestor/Admin."
    finally:
        db.close()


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

    linhas = [ln.strip() for ln in texto.splitlines() if ln.strip()]
    cnpj_0000 = ""
    comp_0000 = ""
    for ln in linhas:
        partes = [p.strip() for p in ln.strip("|").split("|")]
        if partes and partes[0] == "0000" and len(partes) >= 8:
            dt_ini = re.sub(r"\D", "", partes[5] or "")
            if len(dt_ini) >= 8:
                comp_0000 = f"{dt_ini[4:8]}-{dt_ini[2:4]}"
            cnpj_0000 = somente_digitos(partes[7] or "")

    encontrados: List[Dict[str, Any]] = []
    for ln in linhas:
        if "|" in ln:
            partes = [p.strip() for p in ln.strip("|").split("|")]
            reg_id = partes[0] if partes else ""
            if reg_id in ("1100", "1500") and len(partes) >= 6:
                per_ap = re.sub(r"\D", "", partes[2] if len(partes) > 2 else "")[:6]
                comp_der = f"{per_ap[2:6]}-{per_ap[0:2]}" if len(per_ap) == 6 else comp_0000
                orig = (partes[3] if len(partes) > 3 else "01")[:10]
                apur = _to_float_br(partes[5] if len(partes) > 5 else 0)
                util = _to_float_br(
                    partes[7] if len(partes) > 7 else (_to_float_br(partes[6]) if len(partes) > 6 else 0)
                )
                encontrados.append({
                    "registro": reg_id,
                    "competencia": comp_der,
                    "cnpj": cnpj_0000,
                    "per_apuracao": per_ap,
                    "orig_cred": orig,
                    "valor_cred_apurado": apur,
                    "valor_cred_utilizado": util,
                    "saldo_cred_disponivel": round(apur - util, 2),
                    "observacao": "Importado via SPED/TXT",
                })

    if encontrados:
        return encontrados

    delim = ";" if texto.count(";") >= texto.count(",") else ("," if "," in texto else "\t")
    try:
        reader = csv.DictReader(io.StringIO(texto), delimiter=delim)
        if reader.fieldnames:
            norm = {c.strip().lower(): c for c in reader.fieldnames if c}
            for row in reader:
                reg_raw = str(row.get(norm.get("registro", ""), "") or "").strip()
                reg_id = "1500" if "1500" in reg_raw else ("1100" if "1100" in reg_raw else "")
                if not reg_id:
                    continue
                apur = _to_float_br(row.get(norm.get("valor_cred_apurado", norm.get("vl. apurado", "")), 0))
                util = _to_float_br(row.get(norm.get("valor_cred_utilizado", norm.get("vl. utilizado", "")), 0))
                encontrados.append({
                    "registro": reg_id,
                    "competencia": str(row.get(norm.get("competencia", norm.get("competência", "")), "") or "").strip(),
                    "cnpj": somente_digitos(str(row.get(norm.get("cnpj", ""), "") or "")),
                    "per_apuracao": re.sub(r"\D", "", str(row.get(norm.get("per_apuracao", ""), "") or ""))[:6],
                    "orig_cred": str(row.get(norm.get("orig_cred", norm.get("origem", "")), "01") or "01").strip()[:10],
                    "valor_cred_apurado": apur,
                    "valor_cred_utilizado": util,
                    "saldo_cred_disponivel": round(apur - util, 2),
                    "observacao": str(row.get(norm.get("observacao", norm.get("obs.", "")), "") or "").strip() or "Importado via CSV",
                })
    except Exception:
        pass
    return encontrados


def _render_login() -> None:
    if st.session_state.get("usuario_logado"):
        return
    st.markdown(
        '<div class="gadfiscal-login-box">'
        '<div class="gadfiscal-login-kicker">⚡ GADFISCAL • Inteligência Tributária</div>'
        '<h2 class="gadfiscal-login-title">Auditoria Fiscal IBS / CBS / PIS / COFINS</h2>'
        '<p class="gadfiscal-login-sub">'
        "Plataforma de conformidade fiscal com acesso restrito por "
        '<strong style="color:#7dd3fc;">escritório</strong>, '
        '<strong style="color:#a5b4fc;">perfil</strong> e '
        '<strong style="color:#6ee7b7;">escopo de cliente (CNPJ/CPF)</strong>.</p>'
        '<div class="gadfiscal-login-tags">'
        '<span class="gadfiscal-login-tag">IBS &amp; CBS</span>'
        '<span class="gadfiscal-login-tag">PIS / COFINS</span>'
        '<span class="gadfiscal-login-tag">XML &amp; SPED</span>'
        '<span class="gadfiscal-login-tag">Multi-Escritório</span>'
        "</div>"
        "</div>",
        unsafe_allow_html=True,
    )
    _, col_form, _ = st.columns([1, 1.35, 1])
    with col_form:
        with st.form("form_login_gadfiscal", clear_on_submit=False):
            login_func = st.text_input("Login", placeholder="Digite seu login de acesso")
            senha = st.text_input("Senha", type="password", placeholder="")
            entrar = st.form_submit_button("Entrar no Sistema", type="primary", use_container_width=True)
        if entrar:
            usr = _autenticar_usuario(login_func, senha)
            if usr:
                papel_usr = str(usr.get("papel") or "").upper()
                modo_url = _ler_modo_url()
                st.session_state["usuario_logado"] = usr
                if modo_url == "cliente" or papel_usr == "CLIENTE" or _usuario_eh_cliente(usr):
                    st.session_state["modo_interno"] = False
                elif modo_url == "interno" and papel_usr in {"ADMIN", "GESTOR"}:
                    st.session_state["modo_interno"] = True
                else:
                    st.session_state["modo_interno"] = False
                st.rerun()
            else:
                st.error("Login ou senha inválidos, ou usuário inativo.")


def main() -> None:
    st.set_page_config(
        page_title="GADFISCAL — Auditoria IBS/CBS",
        page_icon="📊",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    _seed_dados_iniciais()

    modo_url = _ler_modo_url()
    if modo_url == "cliente":
        st.session_state["modo_interno"] = False

    usuario = st.session_state.get("usuario_logado")
    if not usuario:
        eh_cliente_login = modo_url != "interno"
        _garantir_embed_modo_cliente(eh_cliente_login)
        _aplicar_tema_moderno()
        _ocultar_chrome_streamlit(ocultar=eh_cliente_login)
        _render_login()
        return

    esc_id = int(usuario["escritorio_id"])
    uid = int(usuario["id"])
    papel = str(usuario.get("papel") or "ANALISTA").upper()
    doc_restrito = somente_digitos(usuario.get("doc_cliente_restrito") or "")
    eh_cliente_logado = _usuario_eh_cliente(usuario) or (papel == "CLIENTE")
    forcar_modo_cliente = (modo_url == "cliente") or eh_cliente_logado

    if forcar_modo_cliente:
        st.session_state["modo_interno"] = False
        modo_interno = False
        eh_modo_cliente = True
    else:
        if modo_url == "interno" and papel in {"ADMIN", "GESTOR"}:
            st.session_state["modo_interno"] = True
        elif "modo_interno" not in st.session_state:
            st.session_state["modo_interno"] = False
        modo_interno = _modo_interno_ativo(papel, usuario)
        eh_modo_cliente = not modo_interno

    db = SessionLocal()
    try:
        q_emp = db.query(EmpresaCadastro).filter(EmpresaCadastro.escritorio_id == esc_id, EmpresaCadastro.ativo.is_(True))
        if eh_cliente_logado:
            q_emp = q_emp.filter(EmpresaCadastro.doc_cliente == (doc_restrito or "__BLOQUEADO__"))
        empresas_cad = q_emp.order_by(EmpresaCadastro.razao_social.asc()).all()

        regras = (
            db.query(RegraTributaria)
            .filter(RegraTributaria.escritorio_id == esc_id)
            .order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc())
            .all()
        )
    finally:
        db.close()

    with st.sidebar:
        login_exibido = str(usuario.get("login") or usuario.get("nome") or "")
        st.markdown(
            '<div style="background:#f1f5f9;border:1px solid #e2e8f0;border-radius:12px;padding:0.85rem 0.95rem;margin-bottom:0.75rem;">'
            f'<div style="font-size:1rem;font-weight:700;color:#0f172a;">⚙️ {_html.escape(str(usuario.get("nome") or ""))}</div>'
            f'<div style="font-size:0.78rem;color:#334155;margin-top:0.1rem;">Login: <strong>{_html.escape(login_exibido)}</strong></div>'
            f'<div style="font-size:0.8rem;color:#475569;margin-top:0.15rem;">{_html.escape(str(usuario.get("escritorio_nome") or ""))}</div>'
            '<div style="margin-top:0.4rem;">'
            '<span style="background:#dbeafe;color:#1d4ed8;font-size:0.72rem;font-weight:700;padding:0.14rem 0.5rem;border-radius:999px;">'
            f"{_html.escape(papel)}</span></div></div>",
            unsafe_allow_html=True,
        )
        if eh_cliente_logado or modo_url == "cliente" or papel not in {"ADMIN", "GESTOR"}:
            st.session_state["modo_interno"] = False
        elif modo_url == "interno":
            st.session_state["modo_interno"] = True
        else:
            st.session_state["modo_interno"] = bool(st.session_state.get("modo_interno", False))

        if eh_cliente_logado:
            st.info(f"Escopo travado: `{formatar_cnpj_cpf(doc_restrito) or 'Não configurado'}`")
            cnpj_sel = doc_restrito or "TODOS"
        else:
            opcoes_cli = ["TODOS"] + [somente_digitos(e.doc_cliente) for e in empresas_cad if somente_digitos(e.doc_cliente)]
            mapa_labels = {"TODOS": "Todos os Clientes do Escritório"}
            for e in empresas_cad:
                d_limpo = somente_digitos(e.doc_cliente)
                if d_limpo:
                    mapa_labels[d_limpo] = f"{formatar_cnpj_cpf(d_limpo)} — {e.razao_social}"
            cnpj_sel = st.selectbox(
                "Cliente (CPF / CNPJ)",
                opcoes_cli,
                index=0,
                format_func=lambda x: mapa_labels.get(x, formatar_cnpj_cpf(x)),
            )

        db_f = SessionLocal()
        try:
            q_docs_base = (
                db_f.query(DocumentoFiscal)
                .options(defer(DocumentoFiscal.xml_raw))
                .filter(DocumentoFiscal.escritorio_id == esc_id)
            )
            if eh_cliente_logado:
                q_docs_base = q_docs_base.filter(
                    or_(
                        DocumentoFiscal.cnpj_emitente == (doc_restrito or "__BLOQUEADO__"),
                        DocumentoFiscal.cnpj_destinatario == (doc_restrito or "__BLOQUEADO__"),
                    )
                )
            elif cnpj_sel != "TODOS":
                q_docs_base = q_docs_base.filter(
                    or_(DocumentoFiscal.cnpj_emitente == cnpj_sel, DocumentoFiscal.cnpj_destinatario == cnpj_sel)
                )
            docs_filtro_base = q_docs_base.order_by(DocumentoFiscal.id.desc()).all()
        finally:
            db_f.close()

        comps = ["TODAS"] + sorted(
            {(d.competencia or "").strip() for d in docs_filtro_base if (d.competencia or "").strip()},
            reverse=True,
        )
        comp_sel = st.selectbox("Competência", comps)
        status_sel = st.selectbox("Status Auditoria", ["TODOS", "CONFORME", "DIVERGENTE"])
        busca_txt = st.text_input("Buscar NF / Emitente / NCM / CFOP", value="", placeholder="Digite para filtrar...").strip().lower()

        st.divider()
        if st.button("🔄 Recalcular Auditoria", use_container_width=True, type="primary"):
            qtd_rec, bloq_rec = _recalcular_auditoria_segura(
                session_factory=SessionLocal,
                documento_model=DocumentoFiscal,
                item_model=ItemFiscal,
                regra_model=RegraTributaria,
                escritorio_id=esc_id,
                usuario_id=uid,
                doc_cliente_restrito=doc_restrito if eh_cliente_logado else ("" if cnpj_sel == "TODOS" else cnpj_sel),
            )
            for b in bloq_rec:
                st.warning(b)
            st.success(f"Auditoria recalculada em {qtd_rec} documento(s).")
            st.rerun()

        with st.expander("🧹 Manutenção de Dados"):
            alvo_limp = st.selectbox(
                "Escopo da Limpeza",
                (["TODOS"] if not eh_cliente_logado else [])
                + [somente_digitos(e.doc_cliente) for e in empresas_cad if somente_digitos(e.doc_cliente)],
                format_func=lambda x: "Todo o Escritório" if x == "TODOS" else formatar_cnpj_cpf(x),
            )
            conf_limp = st.checkbox("Confirmo apagar documentos e lotes selecionados", value=False)
            pwd_limp = st.text_input("Senha do Gestor / Admin", type="password", key="pwd_limp_side")
            if st.button("Limpar Docs e Lotes", use_container_width=True, disabled=not conf_limp):
                ok_s, msg_s = _validar_senha_gestor(esc_id, pwd_limp, usuario, "LIMPAR_DOCS_LOTES")
                if not ok_s:
                    st.error(msg_s)
                else:
                    qtd_r = limpar_dados_escritorio(
                        SessionLocal,
                        LoteImportacao,
                        DocumentoFiscal,
                        ItemFiscal,
                        esc_id,
                        doc_cliente_alvo=None if alvo_limp == "TODOS" else alvo_limp,
                    )
                    st.success(f"{qtd_r} documento(s) removido(s).")
                    st.rerun()

        if st.button("Sair", use_container_width=True):
            st.session_state.pop("usuario_logado", None)
            st.session_state.pop("modo_interno", None)
            st.rerun()

    docs_f = list(docs_filtro_base)
    if comp_sel != "TODAS":
        docs_f = [d for d in docs_f if (d.competencia or "").strip() == comp_sel]
    if status_sel != "TODOS":
        docs_f = [d for d in docs_f if (d.status_auditoria or "").upper() == status_sel.upper()]

    db_d = SessionLocal()
    try:
        doc_ids = [d.id for d in docs_f]
        itens_all = (
            db_d.query(ItemFiscal)
            .filter(ItemFiscal.escritorio_id == esc_id, ItemFiscal.documento_id.in_(doc_ids))
            .all()
            if doc_ids
            else []
        )
        q_lotes = db_d.query(LoteImportacao).filter(LoteImportacao.escritorio_id == esc_id)
        lotes = q_lotes.order_by(LoteImportacao.id.desc()).all()

        q_r11 = db_d.query(RegistroCredito11001500).filter(RegistroCredito11001500.escritorio_id == esc_id)
        if eh_cliente_logado:
            q_r11 = q_r11.filter(RegistroCredito11001500.doc_cliente == (doc_restrito or "__BLOQUEADO__"))
        elif cnpj_sel != "TODOS":
            q_r11 = q_r11.filter(RegistroCredito11001500.doc_cliente == cnpj_sel)
        if comp_sel != "TODAS":
            q_r11 = q_r11.filter(RegistroCredito11001500.competencia == comp_sel)
        regs_1100_1500 = q_r11.order_by(RegistroCredito11001500.id.desc()).all()

        q_pend = db_d.query(PendenciaFechamento).filter(PendenciaFechamento.escritorio_id == esc_id)
        if eh_cliente_logado:
            q_pend = q_pend.filter(PendenciaFechamento.doc_cliente == (doc_restrito or "__BLOQUEADO__"))
        elif cnpj_sel != "TODOS":
            q_pend = q_pend.filter(PendenciaFechamento.doc_cliente == cnpj_sel)
        if comp_sel != "TODAS":
            q_pend = q_pend.filter(PendenciaFechamento.competencia == comp_sel)
        pendencias_db = q_pend.order_by(PendenciaFechamento.id.desc()).all()
    finally:
        db_d.close()

    itens_por_doc: Dict[int, List[Any]] = {}
    for it in itens_all:
        itens_por_doc.setdefault(it.documento_id, []).append(it)

    if busca_txt:
        def _casou(doc_obj: Any) -> bool:
            if (
                busca_txt in (doc_obj.numero_nf or "").lower()
                or busca_txt in (doc_obj.nome_emitente or "").lower()
                or busca_txt in somente_digitos(doc_obj.cnpj_emitente)
                or busca_txt in somente_digitos(doc_obj.cnpj_destinatario)
                or busca_txt in (doc_obj.chave_acesso or "").lower()
            ):
                return True
            return any(
                busca_txt in (it.descricao or "").lower()
                or busca_txt in (it.codigo_produto or "").lower()
                or busca_txt in somente_digitos(it.ncm)
                or busca_txt in somente_digitos(it.cfop)
                for it in itens_por_doc.get(doc_obj.id, [])
            )

        docs_f = [d for d in docs_f if _casou(d)]

    ids_f = {d.id for d in docs_f}
    itens_f = [it for it in itens_all if it.documento_id in ids_f]
    if busca_txt and itens_f:
        match_it = [
            it
            for it in itens_f
            if busca_txt in (it.descricao or "").lower()
            or busca_txt in (it.codigo_produto or "").lower()
            or busca_txt in somente_digitos(it.ncm)
            or busca_txt in somente_digitos(it.cfop)
        ]
        if match_it:
            itens_f = match_it

    total_docs = len(docs_f)
    total_nf = sum((to_decimal(d.valor_total_nf, ZERO) for d in docs_f), ZERO)
    total_ibs_cbs_xml = sum(
        (
            to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)
            for d in docs_f
        ),
        ZERO,
    )
    total_ibs_cbs_esp = sum((to_decimal(d.valor_ibs_cbs_esperado, ZERO) for d in docs_f), ZERO)
    qtd_div = sum(1 for d in docs_f if d.status_auditoria == "DIVERGENTE")

    _garantir_embed_modo_cliente(eh_modo_cliente)
    _aplicar_tema_moderno()
    _ocultar_chrome_streamlit(ocultar=eh_modo_cliente)

    modo_rotulo = "Modo Interno" if (not eh_modo_cliente and not eh_cliente_logado) else "Modo Cliente"
    header_html = (
        '<div class="gadfiscal-header">'
        '<div class="gadfiscal-header-title">GADFISCAL — Painel de Auditoria Fiscal'
        f'<span class="gadfiscal-badge">Comp. {_html.escape(comp_sel)}</span>'
        f'<span class="gadfiscal-badge">{_html.escape(modo_rotulo)}</span></div>'
        f'<p class="gadfiscal-header-sub">Operador: <strong>{_html.escape(str(usuario.get("nome") or ""))}</strong> '
        f'(Login: <strong>{_html.escape(login_exibido)}</strong> • {_html.escape(papel)}) &nbsp;•&nbsp; Escritório: '
        f'<strong>{_html.escape(str(usuario.get("escritorio_nome") or ""))}</strong></p>'
        "</div>"
    )
    if hasattr(st, "html"):
        st.html(header_html)
    else:
        st.markdown(header_html, unsafe_allow_html=True)

    _renderizar_kpis_responsivos(
        total_docs=total_docs,
        total_nf=total_nf,
        total_ibs_cbs_xml=total_ibs_cbs_xml,
        total_ibs_cbs_esp=total_ibs_cbs_esp,
        qtd_div=qtd_div,
    )

    pode_gerenciar_funcionarios = papel in {"GESTOR", "ADMIN", "CLIENTE"}
    eh_gestor_interno = (not eh_cliente_logado) and (papel in {"GESTOR", "ADMIN"}) and (not eh_modo_cliente)

    nomes_abas_base = [
        "📊 Visão Geral",
        "🧾 Auditoria de Itens",
        "⚠️ Divergências e Checklist",
        "💳 Cruzamento XML × SPED",
        "📣 Cobrança e Causa Raiz",
        "📂 Importar XMLs / SPED",
        "📌 Regras Tributárias",
        "📦 Lotes e Exportação",
        "👥 Cadastro de Clientes",
        "🌐 Fontes IBS/CBS (48h)",
    ]
    if pode_gerenciar_funcionarios:
        nomes_abas_base.append("👥 Cadastro de Funcionários")
    if eh_gestor_interno:
        nomes_abas_base.append("🕵️ Auditoria do Sistema")
    if not eh_modo_cliente and not eh_cliente_logado:
        nomes_abas_base.append("🎟️ Passaportes e Mensalidades")

    nomes_abas = _filtrar_abas_visiveis(
        abas_candidatas=nomes_abas_base,
        usuario_papel="CLIENTE" if eh_cliente_logado else papel,
        eh_gestor_empresa=pode_gerenciar_funcionarios,
        permissoes_func=st.session_state.get("cliente_permissoes_func"),
        modo_interno=not eh_modo_cliente,
        usuario=usuario,
    )

    idx_aba = {nome: i for i, nome in enumerate(nomes_abas)}
    abas = st.tabs(nomes_abas)
    _aplicar_estilo_abas_seguro(nomes_abas)

    # 1. Visão Geral
    with abas[idx_aba["📊 Visão Geral"]]:
        if docs_f:
            st.dataframe(
                pd.DataFrame([
                    {
                        "ID": d.id,
                        "NF": d.numero_nf or "",
                        "Série": d.serie_nf or "",
                        "Competência": d.competencia or "",
                        "CNPJ Emit.": formatar_cnpj_cpf(d.cnpj_emitente),
                        "CNPJ Dest.": formatar_cnpj_cpf(d.cnpj_destinatario),
                        "Emitente": d.nome_emitente or "",
                        "Valor NF": d.valor_total_nf,
                        "IBS+CBS XML": round(
                            float(to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)),
                            2,
                        ),
                        "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                        "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                        "Status": d.status_auditoria,
                        "Resumo": d.resumo_auditoria or "",
                    }
                    for d in docs_f
                ]),
                use_container_width=True,
                hide_index=True,
            )
            opcoes_doc = {
                f"NF {d.numero_nf or d.id} — {d.nome_emitente or formatar_cnpj_cpf(d.cnpj_emitente)} ({d.status_auditoria})": d
                for d in docs_f
            }
            sel_doc_lbl = st.selectbox("Inspecionar Documento Selecionado", list(opcoes_doc.keys()))
            doc_ins = opcoes_doc[sel_doc_lbl]
            db_x = SessionLocal()
            try:
                doc_full = db_x.query(DocumentoFiscal).filter(DocumentoFiscal.id == doc_ins.id).first()
                itens_doc = db_x.query(ItemFiscal).filter(ItemFiscal.documento_id == doc_ins.id).order_by(ItemFiscal.id.asc()).all()
            finally:
                db_x.close()

            if itens_doc:
                st.dataframe(
                    pd.DataFrame([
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
                            "COFINS XML": it.valor_cofins_xml,
                            "Status": it.status_item,
                            "Detalhe": it.detalhe_divergencia or "",
                        }
                        for it in itens_doc
                    ]),
                    use_container_width=True,
                    hide_index=True,
                )
            exps_raw = explicar_diferencas_documento(doc_full or doc_ins, itens_doc, regras=regras)
            exps_det = _enriquecer_explicacoes_divergencias(doc_full or doc_ins, itens_doc, regras, exps_raw)
            if exps_det:
                st.markdown("#### Explicação Detalhada das Divergências")
                st.caption(
                    f"Regra tributária selecionada para este documento: **{exps_det[0]['Regra Aplicada']}**"
                )
                cols_resumo = [
                    "Item",
                    "Tributo",
                    "Classificação",
                    "Enquadramento",
                    "Base Cálculo",
                    "Alíq. XML",
                    "Alíq. Regra",
                    "Valor XML",
                    "Valor Esperado",
                    "Diferença",
                    "Fórmula Completa",
                ]
                st.dataframe(
                    pd.DataFrame(exps_det)[cols_resumo],
                    use_container_width=True,
                    hide_index=True,
                )

                st.markdown("##### Memória de Cálculo e Justificativa por Divergência")
                for d_exp in exps_det:
                    titulo_card = (
                        f"{d_exp['Item']} — {d_exp['Tributo']} | {d_exp['Classificação']} "
                        f"(Diferença: {d_exp['Diferença']})"
                    )
                    with st.expander(titulo_card, expanded=True):
                        _renderizar_metricas_divergencia(d_exp)
                        st.markdown(f"**Fórmula do cálculo:** `{d_exp['Fórmula Completa']}`")
                        st.markdown(f"**Enquadramento & Regra:** {d_exp['Enquadramento']} | {d_exp['Regra Aplicada']}")
                        st.info(d_exp["Como o Sistema Concluiu"])
            if doc_full and doc_full.xml_raw:
                with st.expander("Visualizar XML bruto (trecho)"):
                    st.code(doc_full.xml_raw[:4000], language="xml")
        else:
            st.info("Nenhum documento encontrado para os filtros selecionados.")

    # 2. Auditoria de Itens
    with abas[idx_aba["🧾 Auditoria de Itens"]]:
        if itens_f:
            mapa_d = {d.id: d for d in docs_f}
            st.dataframe(
                pd.DataFrame([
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
                        "IBS+CBS XML": round(
                            float(
                                to_decimal(it.valor_ibs_uf_xml, ZERO)
                                + to_decimal(it.valor_ibs_mun_xml, ZERO)
                                + to_decimal(it.valor_cbs_xml, ZERO)
                            ),
                            2,
                        ),
                        "IBS+CBS Esp.": round(
                            float(
                                to_decimal(it.valor_ibs_uf_esperado, ZERO)
                                + to_decimal(it.valor_ibs_mun_esperado, ZERO)
                                + to_decimal(it.valor_cbs_esperado, ZERO)
                            ),
                            2,
                        ),
                        "Status": it.status_item,
                        "Detalhe": it.detalhe_divergencia or "",
                    }
                    for it in itens_f
                ]),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("Nenhum item encontrado.")

    # 3. Divergências e Checklist
    with abas[idx_aba["⚠️ Divergências e Checklist"]]:
        divs = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]
        if not divs:
            st.success("Nenhuma divergência pendente neste recorte.")
        else:
            st.dataframe(
                pd.DataFrame([
                    {
                        "NF": d.numero_nf,
                        "Competência": d.competencia,
                        "Emitente": d.nome_emitente or formatar_cnpj_cpf(d.cnpj_emitente),
                        "CNPJ": formatar_cnpj_cpf(d.cnpj_emitente),
                        "Valor NF": d.valor_total_nf,
                        "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                        "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                        "Resumo": d.resumo_auditoria or "",
                    }
                    for d in divs
                ]),
                use_container_width=True,
                hide_index=True,
            )
        st.markdown("#### Checklist Operacional de Fechamento")
        checks = [
            st.checkbox("XMLs e ZIPs da competência importados e conferidos", value=bool(docs_f)),
            st.checkbox("Regras de IBS/CBS e PIS/COFINS revisadas e recalculadas", value=True),
            st.checkbox("Divergências comunicadas ao cliente/fornecedor", value=len(divs) == 0),
            st.checkbox("Registros 1100/1500 e SPED conferidos", value=bool(regs_1100_1500)),
        ]
        st.progress(sum(1 for c in checks if c) / len(checks))

    # 4. Cruzamento XML × SPED
    with abas[idx_aba["💳 Cruzamento XML × SPED"]]:
        st.markdown("#### Conciliação PIS/COFINS (XML × Registros 1100 / 1500)")
        up_1100 = st.file_uploader(
            "Importar arquivo SPED (.txt) ou CSV com registros 1100 / 1500",
            type=["txt", "csv"],
            key="up_1100_csv_txt",
        )
        if up_1100 and st.button("📥 Importar 1100 / 1500", type="primary"):
            parsed_r = _parsear_registros_1100_1500_arquivo(up_1100.getvalue())
            inseridos = 0
            db_11 = SessionLocal()
            try:
                for r in parsed_r:
                    doc_r = somente_digitos(r.get("cnpj")) or (
                        doc_restrito if eh_cliente_logado else (cnpj_sel if cnpj_sel != "TODOS" else "")
                    )
                    comp_r = (
                        r.get("competencia") or (comp_sel if comp_sel != "TODAS" else _utc_now().strftime("%Y-%m"))
                    ).strip()[:7]
                    if not doc_r or not comp_r:
                        continue
                    reg_cod = r.get("registro", "1100")
                    db_11.add(
                        RegistroCredito11001500(
                            escritorio_id=esc_id,
                            usuario_id=uid,
                            doc_cliente=doc_r,
                            competencia=comp_r,
                            tipo_registro=reg_cod,
                            tributo="PIS" if reg_cod == "1100" else "COFINS",
                            origem_credito=r.get("orig_cred") or "SPED",
                            valor_credito=float(r.get("valor_cred_apurado", 0.0)),
                            valor_utilizado=float(r.get("valor_cred_utilizado", 0.0)),
                            saldo_disponivel=float(r.get("saldo_cred_disponivel", 0.0)),
                            observacao=r.get("observacao") or up_1100.name,
                        )
                    )
                    inseridos += 1
                db_11.commit()
            finally:
                db_11.close()
            st.success(f"{inseridos} registro(s) 1100/1500 importado(s).")
            st.rerun()

        if regs_1100_1500:
            st.dataframe(
                pd.DataFrame([
                    {
                        "ID": r.id,
                        "Cliente": formatar_cnpj_cpf(r.doc_cliente),
                        "Competência": r.competencia,
                        "Registro": r.tipo_registro,
                        "Tributo": r.tributo,
                        "Crédito": r.valor_credito,
                        "Utilizado": r.valor_utilizado,
                        "Saldo": r.saldo_disponivel,
                        "Obs.": r.observacao or "",
                    }
                    for r in regs_1100_1500
                ]),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("Nenhum registro 1100/1500 encontrado no escopo atual.")

    # 5. Cobrança e Causa Raiz
    with abas[idx_aba["📣 Cobrança e Causa Raiz"]]:
        divs_cr = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]
        pend_rows = [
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
        for p in pendencias_db:
            if p.status == "ABERTA":
                pend_rows.append({
                    "competencia": p.competencia,
                    "cnpj": p.doc_cliente,
                    "cliente_fornecedor": p.cliente_fornecedor or formatar_cnpj_cpf(p.doc_cliente),
                    "categoria": p.categoria,
                    "numero_doc": p.numero_doc or "",
                    "resumo_pendencia": p.resumo_pendencia,
                    "impacto_rs": float(p.impacto_rs or 0.0),
                })

        pacote_cr = gerar_cobranca_cliente(
            pd.DataFrame(pend_rows),
            nome_cliente=usuario.get("nome") or "Cliente",
            cnpj=cnpj_sel,
            competencia=comp_sel,
        )
        if pacote_cr.get("tem_pendencia"):
            st.dataframe(pacote_cr["df_exportacao"], use_container_width=True, hide_index=True)
            c1, c2 = st.columns(2)
            with c1:
                st.markdown("**WhatsApp**")
                st.code(pacote_cr.get("msg_whatsapp", ""), language="text")
            with c2:
                st.markdown("**E-mail**")
                st.code(pacote_cr.get("msg_email", ""), language="text")
        else:
            st.success("Nenhuma pendência de cobrança neste recorte.")

        st.divider()
        st.markdown("#### Agrupamento por Causa Raiz")
        mapa_d_cr = {d.id: d for d in docs_f}
        df_it_cr = pd.DataFrame([
            {
                "fornecedor": (mapa_d_cr.get(it.documento_id).nome_emitente if mapa_d_cr.get(it.documento_id) else "")
                or "Não informado",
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
        ])
        res_cruz = cruzar_e_agrupar_xml_sped(df_it_cr, pd.DataFrame(), tolerancia_rs=0.05)
        df_agrup = res_cruz.get("agrupamento_itens")
        if df_agrup is not None and not df_agrup.empty:
            st.dataframe(df_agrup, use_container_width=True, hide_index=True)
        else:
            st.info("Nenhuma divergência agrupada por causa raiz neste filtro.")

    # 6. Importar XMLs / SPED
    with abas[idx_aba["📂 Importar XMLs / SPED"]]:
        uploads = st.file_uploader(
            "Envie arquivos .XML ou .ZIP contendo NF-e",
            type=["xml", "zip"],
            accept_multiple_files=True,
            key="up_xml_reint",
        )
        if uploads and st.button("🚀 Processar e Persistir XMLs", type="primary"):
            extraidos, erros_ext = extrair_xmls_upload_com_erros(uploads)
            for err in erros_ext:
                st.warning(err)
            docs_ok = []
            falhas = 0
            for _, raw_b in extraidos:
                p = parsear_xml_nfe(raw_b, regras)
                if p and p.get("chave_acesso"):
                    if eh_cliente_logado and doc_restrito:
                        em_d = somente_digitos(p.get("cnpj_emitente"))
                        de_d = somente_digitos(p.get("cnpj_destinatario"))
                        if doc_restrito not in (em_d, de_d):
                            falhas += 1
                            continue
                    docs_ok.append(p)
                else:
                    falhas += 1
            if docs_ok:
                res = persistir_lote_e_documentos(
                    SessionLocal,
                    LoteImportacao,
                    DocumentoFiscal,
                    ItemFiscal,
                    escritorio_id=esc_id,
                    usuario_id=uid,
                    nome_lote=", ".join(u.name for u in uploads[:3]) + ("..." if len(uploads) > 3 else ""),
                    docs_parseados=docs_ok,
                    doc_cliente_contexto=doc_restrito if eh_cliente_logado else "",
                )
                _recalcular_auditoria_segura(
                    session_factory=SessionLocal,
                    documento_model=DocumentoFiscal,
                    item_model=ItemFiscal,
                    regra_model=RegraTributaria,
                    escritorio_id=esc_id,
                    usuario_id=uid,
                    lote_id=res.get("lote_id"),
                )
                st.success(
                    f"Lote #{res.get('lote_id')} processado — Inseridos: {res.get('inseridos')} | Atualizados: {res.get('atualizados')}."
                )
                st.rerun()
            elif falhas:
                st.warning("Nenhum XML válido encontrado (ou fora do escopo do cliente).")

        st.divider()
        sped_up = st.file_uploader("Importar arquivo SPED EFD-Contribuições (.txt)", type=["txt"], key="up_sped_reint")
        if sped_up and st.button("📥 Ler Resumo SPED"):
            st.json(parsear_sped_efd_contribuicoes(sped_up.getvalue()))

    # 7. Regras Tributárias
    with abas[idx_aba["📌 Regras Tributárias"]]:
        if regras:
            st.dataframe(
                pd.DataFrame([
                    {
                        "ID": r.id,
                        "Prioridade": r.prioridade,
                        "Nome": r.nome_regra,
                        "Ativa": r.ativa,
                        "CRT": r.crt_emitente or "",
                        "CNPJ": formatar_cnpj_cpf(r.cnpj_emitente) if r.cnpj_emitente else "",
                        "CFOP": r.cfop or "",
                        "NCM": r.ncm_prefixo or "",
                        "IBS UF %": r.aliq_ibs_uf_esperada,
                        "IBS Mun %": r.aliq_ibs_mun_esperada,
                        "CBS %": r.aliq_cbs_esperada,
                        "PIS %": r.aliq_pis_esperada,
                        "COFINS %": r.aliq_cofins_esperada,
                    }
                    for r in regras
                ]),
                use_container_width=True,
                hide_index=True,
            )
        with st.form("form_regra_reint"):
            st.markdown("#### Nova Regra Tributária")
            r1, r2, r3 = st.columns(3)
            nome_r = r1.text_input("Nome da Regra *")
            prio_r = r2.number_input("Prioridade", min_value=1, max_value=9999, value=50)
            crt_r = r3.text_input("CRT Emitente", value="")
            r4, r5, r6 = st.columns(3)
            cnpj_r = r4.text_input("CNPJ Emitente (opcional)", value=doc_restrito if eh_cliente_logado else "")
            cfop_r = r5.text_input("CFOP (opcional)", value="")
            ncm_r = r6.text_input("Prefixo NCM (opcional)", value="")
            a1, a2, a3, a4, a5 = st.columns(5)
            ibs_uf_r = a1.number_input("IBS UF %", min_value=0.0, max_value=100.0, value=0.10, step=0.05)
            ibs_mun_r = a2.number_input("IBS Mun %", min_value=0.0, max_value=100.0, value=0.00, step=0.05)
            cbs_r = a3.number_input("CBS %", min_value=0.0, max_value=100.0, value=0.90, step=0.05)
            pis_r = a4.number_input("PIS %", min_value=0.0, max_value=100.0, value=1.65, step=0.05)
            cof_r = a5.number_input("COFINS %", min_value=0.0, max_value=100.0, value=7.60, step=0.05)
            if st.form_submit_button("Salvar Regra", type="primary"):
                if nome_r.strip():
                    db_r = SessionLocal()
                    try:
                        db_r.add(
                            RegraTributaria(
                                escritorio_id=esc_id,
                                usuario_id=uid,
                                nome_regra=nome_r.strip(),
                                crt_emitente=somente_digitos(crt_r) or None,
                                cnpj_emitente=(doc_restrito if eh_cliente_logado else somente_digitos(cnpj_r)) or None,
                                cfop=somente_digitos(cfop_r) or None,
                                ncm_prefixo=somente_digitos(ncm_r) or None,
                                aliq_ibs_uf_esperada=float(ibs_uf_r),
                                aliq_ibs_mun_esperada=float(ibs_mun_r),
                                aliq_cbs_esperada=float(cbs_r),
                                aliq_pis_esperada=float(pis_r),
                                aliq_cofins_esperada=float(cof_r),
                                prioridade=int(prio_r),
                                ativa=True,
                            )
                        )
                        db_r.commit()
                    finally:
                        db_r.close()
                    st.success("Regra salva.")
                    st.rerun()
                else:
                    st.warning("Informe o nome da regra.")

    # 8. Lotes e Exportação
    with abas[idx_aba["📦 Lotes e Exportação"]]:
        if lotes:
            st.dataframe(
                pd.DataFrame([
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
                ]),
                use_container_width=True,
                hide_index=True,
            )
            mapa_l = {f"Lote #{l.id} — {l.nome_arquivo} ({l.total_documentos} doc(s))": l.id for l in lotes}
            sel_l = st.selectbox("Selecionar Lote para Excluir", list(mapa_l.keys()))
            pwd_l = st.text_input("Senha do Gestor / Admin", type="password", key="pwd_del_lote_reint")
            if st.button("🗑️ Excluir Lote Selecionado"):
                ok_s, msg_s = _validar_senha_gestor(esc_id, pwd_l, usuario, "EXCLUIR_LOTE")
                if not ok_s:
                    st.error(msg_s)
                else:
                    excluir_lote_escritorio(
                        SessionLocal,
                        LoteImportacao,
                        DocumentoFiscal,
                        ItemFiscal,
                        esc_id,
                        mapa_l[sel_l],
                    )
                    st.success("Lote excluído.")
                    st.rerun()

        df_d_exp = pd.DataFrame([
            {
                "NF": d.numero_nf,
                "Competência": d.competencia,
                "CNPJ": d.cnpj_emitente,
                "Destinatário": d.cnpj_destinatario,
                "Emitente": d.nome_emitente,
                "Valor NF": d.valor_total_nf,
                "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                "Status": d.status_auditoria,
                "Resumo": d.resumo_auditoria or "",
            }
            for d in docs_f
        ])
        df_i_exp = pd.DataFrame([
            {
                "Documento ID": it.documento_id,
                "Item": it.n_item,
                "Produto": it.descricao,
                "NCM": it.ncm,
                "CFOP": it.cfop,
                "Valor Bruto": it.valor_bruto,
                "PIS XML": it.valor_pis_xml,
                "COFINS XML": it.valor_cofins_xml,
                "IBS_UF XML": it.valor_ibs_uf_xml,
                "CBS XML": it.valor_cbs_xml,
                "Status": it.status_item,
                "Detalhe": it.detalhe_divergencia or "",
            }
            for it in itens_f
        ])
        nome_arq_exp = (
            f"auditoria_gadfiscal_{comp_sel}_{cnpj_sel}.xlsx"
            if OPENPYXL_AVAILABLE
            else f"auditoria_gadfiscal_{comp_sel}_{cnpj_sel}.csv"
        )
        st.download_button(
            "⬇️ Baixar Relatório Consolidado",
            data=_exportar_xlsx({"Documentos": df_d_exp, "Itens": df_i_exp}),
            file_name=nome_arq_exp,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if OPENPYXL_AVAILABLE else "text/csv",
            type="primary",
        )

    # 9. Cadastro de Clientes
    with abas[idx_aba["👥 Cadastro de Clientes"]]:
        if empresas_cad:
            st.dataframe(
                pd.DataFrame([
                    {
                        "ID": e.id,
                        "CNPJ/CPF": formatar_cnpj_cpf(e.doc_cliente),
                        "Razão Social": e.razao_social,
                        "Nome Fantasia": e.nome_fantasia or "",
                        "CRT": e.crt,
                        "UF": e.uf,
                        "Ativo": "Sim" if e.ativo else "Não",
                    }
                    for e in empresas_cad
                ]),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("Nenhum cadastro de empresa vinculado ao seu escopo.")
        with st.form("form_cli_reint"):
            st.markdown("#### Cadastrar / Atualizar Cliente")
            c1, c2 = st.columns(2)
            doc_in = c1.text_input("CNPJ ou CPF *", value=doc_restrito if eh_cliente_logado else "")
            raz_in = c2.text_input("Razão Social *")
            c3, c4, c5 = st.columns([2, 1, 1])
            fan_in = c3.text_input("Nome Fantasia (opcional)")
            crt_in = c4.selectbox("CRT", ["1", "2", "3"], index=2)
            uf_in = c5.text_input("UF", value="RJ", max_chars=2)
            if st.form_submit_button("Salvar Cliente", type="primary"):
                d_limpo = doc_restrito if eh_cliente_logado else somente_digitos(doc_in)
                if len(d_limpo) not in (11, 14) or not raz_in.strip():
                    st.error("Informe CNPJ/CPF válido e Razão Social.")
                else:
                    db_c = SessionLocal()
                    try:
                        emp = (
                            db_c.query(EmpresaCadastro)
                            .filter(EmpresaCadastro.escritorio_id == esc_id, EmpresaCadastro.doc_cliente == d_limpo)
                            .first()
                        )
                        if emp:
                            emp.razao_social = raz_in.strip()
                            emp.nome_fantasia = fan_in.strip() or None
                            emp.crt = crt_in
                            emp.uf = (uf_in or "RJ").strip().upper()[:2]
                            emp.ativo = True
                        else:
                            db_c.add(
                                EmpresaCadastro(
                                    escritorio_id=esc_id,
                                    doc_cliente=d_limpo,
                                    razao_social=raz_in.strip(),
                                    nome_fantasia=fan_in.strip() or None,
                                    crt=crt_in,
                                    uf=(uf_in or "RJ").strip().upper()[:2],
                                    ativo=True,
                                )
                            )
                        db_c.commit()
                    finally:
                        db_c.close()
                    st.success("Cliente salvo.")
                    st.rerun()

    # 10. Fontes IBS/CBS (48h)
    with abas[idx_aba["🌐 Fontes IBS/CBS (48h)"]]:
        def _fallback_48h(**_kwargs: Any) -> None:
            fontes_orm: List[Any] = []
            db_48 = SessionLocal()
            try:
                fontes_orm = (
                    db_48.query(FonteTributariaIBSCBS)
                    .filter(FonteTributariaIBSCBS.escritorio_id == esc_id)
                    .order_by(FonteTributariaIBSCBS.id.asc())
                    .all()
                )
            finally:
                db_48.close()

            if st.button("🔄 Executar Verificação (48h)", type="primary", key="btn_verif_48h_fb"):
                lista = [
                    {
                        "id": f.id,
                        "nome": f.nome_fonte,
                        "url": f.url_endpoint,
                        "intervalo_horas": f.intervalo_horas,
                        "ativa": f.ativa,
                        "ultima_verificacao": f.ultima_sync_em,
                    }
                    for f in fontes_orm
                ]
                res = executar_verificacao_automatica_48h(fontes=lista, forcar=True)
                db_u = SessionLocal()
                try:
                    mapa = {
                        f.id: f
                        for f in db_u.query(FonteTributariaIBSCBS)
                        .filter(FonteTributariaIBSCBS.escritorio_id == esc_id)
                        .all()
                    }
                    for det in res.get("detalhes", []):
                        obj = mapa.get(det.get("id"))
                        if obj and det.get("executou_rede"):
                            obj.ultima_sync_em = det.get("verificado_em") or _utc_now()
                            obj.ultimo_status = det.get("status")
                            obj.ultimo_resumo = det.get("mensagem")
                    db_u.commit()
                finally:
                    db_u.close()
                st.rerun()

            if fontes_orm:
                st.dataframe(
                    pd.DataFrame([
                        {
                            "ID": f.id,
                            "Fonte": f.nome_fonte,
                            "URL": f.url_endpoint,
                            "Janela (h)": f.intervalo_horas,
                            "Última Verif.": f.ultima_sync_em.strftime("%d/%m/%Y %H:%M") if f.ultima_sync_em else "--",
                            "Status": f.ultimo_status or "--",
                            "Resumo": f.ultimo_resumo or "",
                        }
                        for f in fontes_orm
                    ]),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Nenhuma fonte tributária IBS/CBS cadastrada.")

        _chamar_opcional(
            _MOD_MON_48H,
            "renderizar_painel_ibscbs_48h",
            {
                "session_factory": SessionLocal,
                "fonte_model": FonteTributariaIBSCBS,
                "escritorio_id": esc_id,
                "usuario_id": uid,
                "registrar_log_fn": _registrar_log_auditoria,
                "usuario_nome": usuario.get("nome", ""),
            },
            _fallback_48h,
        )

    if pode_gerenciar_funcionarios and "👥 Cadastro de Funcionários" in idx_aba:
        with abas[idx_aba["👥 Cadastro de Funcionários"]]:
            def _fallback_func(**_kwargs: Any) -> None:
                if papel not in {"GESTOR", "ADMIN", "CLIENTE"}:
                    st.error("Acesso negado: exclusivo para GESTOR ou ADMIN do escritório.")
                    return

                db_e = SessionLocal()
                try:
                    q_usrs = db_e.query(Usuario).filter(Usuario.escritorio_id == esc_id)
                    if doc_restrito:
                        q_usrs = q_usrs.filter(Usuario.doc_cliente_restrito == doc_restrito)
                    usrs = q_usrs.order_by(Usuario.id.asc()).all()
                    perms = db_e.query(PermissaoGestor).filter(PermissaoGestor.escritorio_id == esc_id).all()
                finally:
                    db_e.close()

                mapa_p: Dict[int, List[str]] = {}
                for p in perms:
                    if bool(p.permitido):
                        mapa_p.setdefault(int(p.usuario_id), []).append(str(p.chave_permissao))

                st.dataframe(
                    pd.DataFrame([
                        {
                            "ID": u.id,
                            "Nome": u.nome,
                            "Login": getattr(u, "login", "") or "",
                            "E-mail": u.email,
                            "Papel": u.papel,
                            "Escopo": formatar_cnpj_cpf(u.doc_cliente_restrito) if u.doc_cliente_restrito else "Todos",
                            "Ativo": "Sim" if u.ativo else "Não",
                            "Acessos": ", ".join(PERMISSOES_PADRAO_FALLBACK.get(c, c) for c in mapa_p.get(int(u.id), []))
                            or ("Acesso total (Gestor/Admin)" if str(u.papel).upper() in {"GESTOR", "ADMIN"} else "Nenhum"),
                        }
                        for u in usrs
                    ]),
                    use_container_width=True,
                    hide_index=True,
                )

                with st.form("form_func_fallback_gestor"):
                    st.markdown("#### Cadastrar Funcionário e Definir Acessos")
                    c1, c2, c3, c4 = st.columns(4)
                    n_f = c1.text_input("Nome Completo *")
                    l_f = c2.text_input("Login *", placeholder="ex.: joao.silva")
                    e_f = c3.text_input("E-mail (opcional)")
                    s_f = c4.text_input("Senha Inicial (mín. 6) *", type="password")
                    c5, c6 = st.columns(2)
                    p_f = c5.selectbox("Perfil", ["ANALISTA", "OPERADOR", "GESTOR"])
                    a_f = c6.checkbox("Ativo", value=True)

                    escolhidas: List[str] = []
                    cols_f = st.columns(2)
                    for idx_p, (ch_p, rot_p) in enumerate(PERMISSOES_PADRAO_FALLBACK.items()):
                        op_ac = cols_f[idx_p % 2].selectbox(
                            rot_p,
                            ["Tem acesso", "Sem acesso"],
                            index=0 if ch_p in {"importar_xml", "auditar_lote", "exportar_relatorios"} else 1,
                            key=f"fb_perm_{ch_p}",
                        )
                        if op_ac == "Tem acesso":
                            escolhidas.append(ch_p)

                    if st.form_submit_button("Salvar Funcionário", type="primary"):
                        nome_limpo = " ".join(n_f.strip().split())
                        login_limpo = _normalizar_chave_login(l_f)
                        email_limpo = (
                            e_f.strip().lower()
                            or f"{login_limpo or 'func'}.{esc_id}.{int(_utc_now().timestamp())}@local.gadfiscal"
                        )
                        if not nome_limpo or not login_limpo or len(s_f) < 6:
                            st.warning("Informe o nome do funcionário, o login e uma senha com pelo menos 6 caracteres.")
                        else:
                            db_s = SessionLocal()
                            try:
                                if db_s.query(Usuario).filter(Usuario.login == login_limpo).first():
                                    st.error("Já existe um funcionário cadastrado com esse login.")
                                else:
                                    novo_u = Usuario(
                                        escritorio_id=esc_id,
                                        nome=nome_limpo,
                                        login=login_limpo,
                                        email=email_limpo,
                                        senha_hash=_hash_senha(s_f),
                                        papel=p_f,
                                        doc_cliente_restrito=doc_restrito or None,
                                        ativo=bool(a_f),
                                    )
                                    db_s.add(novo_u)
                                    db_s.flush()
                                    for ch_p in PERMISSOES_PADRAO_FALLBACK:
                                        db_s.add(
                                            PermissaoGestor(
                                                escritorio_id=esc_id,
                                                usuario_id=int(novo_u.id),
                                                chave_permissao=ch_p,
                                                permitido=(ch_p in escolhidas),
                                                atualizado_em=_utc_now(),
                                            )
                                        )
                                    db_s.commit()
                                    st.success(f"Funcionário '{nome_limpo}' cadastrado com login '{login_limpo}'.")
                                    st.rerun()
                            finally:
                                db_s.close()

            papel_para_modulo = "GESTOR" if papel == "CLIENTE" else papel
            _chamar_opcional(
                _MOD_ESC,
                "renderizar_cadastro_funcionarios_gestor",
                {
                    "session_factory": SessionLocal,
                    "usuario_model": Usuario,
                    "permissao_model": PermissaoGestor,
                    "escritorio_id": esc_id,
                    "usuario_id_logado": uid,
                    "papel_logado": papel_para_modulo,
                    "hash_senha_fn": _hash_senha,
                    "registrar_log_fn": _registrar_log_auditoria,
                    "usuario_nome_logado": usuario.get("nome", ""),
                    "utc_now_fn": _utc_now,
                },
                _fallback_func,
            )

    if eh_gestor_interno and "🕵️ Auditoria do Sistema" in idx_aba:
        with abas[idx_aba["🕵️ Auditoria do Sistema"]]:
            def _fallback_aud_sys(**_kwargs: Any) -> None:
                rows_log = _buscar_logs_auditoria_seguro(SessionLocal, esc_id, limite=500)
                if rows_log:
                    linhas_fmt = []
                    for r in rows_log:
                        dt_val = r.get("criado_em")
                        dt_str = (
                            dt_val.strftime("%d/%m/%Y %H:%M:%S")
                            if hasattr(dt_val, "strftime")
                            else str(dt_val or "")
                        )
                        det_str = r.get("detalhe") if r.get("detalhe") is not None else (r.get("detalhes") or "")
                        linhas_fmt.append({
                            "ID": r.get("id", ""),
                            "Data/Hora": dt_str,
                            "Usuário ID": r.get("usuario_id", ""),
                            "Ação": r.get("acao", ""),
                            "Detalhe": det_str,
                        })
                    st.dataframe(pd.DataFrame(linhas_fmt), use_container_width=True, hide_index=True)
                else:
                    st.info("Nenhum log registrado.")

            _chamar_opcional(
                _MOD_AUD_INT,
                "renderizar_auditoria_sistema_gestor",
                {
                    "session_factory": SessionLocal,
                    "log_auditoria_model": LogAuditoria,
                    "usuario_model": Usuario,
                    "escritorio_id": esc_id,
                    "papel_logado": papel,
                },
                _fallback_aud_sys,
            )

    if not eh_modo_cliente and not eh_cliente_logado and "🎟️ Passaportes e Mensalidades" in idx_aba:
        with abas[idx_aba["🎟️ Passaportes e Mensalidades"]]:
            def _fallback_pass(**_kwargs: Any) -> None:
                if eh_modo_cliente or eh_cliente_logado or papel not in {"ADMIN", "GESTOR"}:
                    return
                db_p = SessionLocal()
                try:
                    lics = (
                        db_p.query(LicencaPassaporte)
                        .filter(LicencaPassaporte.escritorio_id == esc_id)
                        .order_by(LicencaPassaporte.id.desc())
                        .all()
                    )
                finally:
                    db_p.close()
                if lics:
                    st.dataframe(
                        pd.DataFrame([
                            {
                                "Código": l.codigo_passaporte,
                                "Cliente": l.nome_cliente,
                                "Doc": formatar_cnpj_cpf(l.doc_cliente),
                                "Plano": getattr(l, "plano", None) or getattr(l, "plano_nome", "MENSAL_PRO"),
                                "Mensalidade": l.valor_mensalidade,
                                "Status": l.status,
                            }
                            for l in lics
                        ]),
                        use_container_width=True,
                        hide_index=True,
                    )
                else:
                    st.info("Nenhum passaporte cadastrado.")

            _chamar_opcional(
                _MOD_PASS,
                "renderizar_aba_passaportes_mensalidades",
                {
                    "session_factory": SessionLocal,
                    "licenca_model": LicencaPassaporte,
                    "fatura_model": FaturaMensalidade,
                    "usuario_id": uid,
                    "somente_digitos_fn": somente_digitos,
                    "formatar_doc_fn": formatar_cnpj_cpf,
                    "fmt_brl_fn": fmt_brl,
                    "escritorio_id": esc_id,
                },
                _fallback_pass,
            )


if __name__ == "__main__":
    main()
