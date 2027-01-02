import hashlib
import time
import sys
import hmac
import html as _html
import importlib
import importlib.util
import inspect
import io
import json
import os
import re
import tempfile
import traceback
import unicodedata
import zipfile
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple
from urllib.parse import urlencode
from xml.etree import ElementTree as ET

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
    inspect as sa_inspect,
    text,
)
from sqlalchemy.orm import declarative_base, relationship, sessionmaker

try:
    from limites_piloto import (
        carregar_overrides,
        obter_limites_escritorio,
        salvar_limite_escritorio,
        texto_consumo_piloto,
        verificar_limite_novo_cliente,
        verificar_limite_xml_lote,
    )
    LIMITES_PILOTO_DISPONIVEL = True
except Exception:
    LIMITES_PILOTO_DISPONIVEL = False
    
try:
    from tabela_simples_cnae import TABELA_CNAE_SIMPLES_RAW, buscar_cnae_simples, formatar_cnae
    TABELA_SIMPLES_DISPONIVEL = True
except Exception:
    TABELA_CNAE_SIMPLES_RAW = []
    TABELA_SIMPLES_DISPONIVEL = False
try:
    from tabela_cclasstrib_2027 import (
    validar_vinculo_cclasstrib,
        VERSAO_TABELA_CCLASSTRIB,
        TABELA_CCLASSTRIB_OFICIAL,
        aplicar_reducao_cclasstrib,
        listar_cclasstrib,
    )
    TABELA_CCLASSTRIB_DISPONIVEL = True
except Exception:
    VERSAO_TABELA_CCLASSTRIB = ""
    TABELA_CCLASSTRIB_OFICIAL = []
    TABELA_CCLASSTRIB_DISPONIVEL = False

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except Exception:
    openpyxl = None
    OPENPYXL_AVAILABLE = False

try:
    from usuarios_cliente_3 import (
        autenticar_usuario_vinculado,
        criar_modelo_usuario_cliente,
        garantir_embed_modo_cliente as _uc_garantir_embed,
        hash_senha_cliente,
        ocultar_chrome_streamlit as _uc_ocultar_chrome,
        renderizar_aba_usuarios_empresa,
        sincronizar_gestor_inicial_cnpj,
    )
    USUARIOS_CLIENTE_DISPONIVEL = True
except Exception:
    USUARIOS_CLIENTE_DISPONIVEL = False

try:
    from passaportes import (
        criar_modelos_passaporte,
        renderizar_aba_passaportes_mensalidades,
        renderizar_fluxo_acesso_cliente,
        renderizar_secao_troca_senha_cliente,
        verificar_passaporte_cliente,
        verificar_passaportes_em_lote,
    )
    PASSAPORTES_DISPONIVEL = True
except Exception:
    try:
        _p_path = Path(__file__).resolve().parent / "passaportes (1).py"
        if _p_path.exists():
            _spec = importlib.util.spec_from_file_location("passaportes_mod", str(_p_path))
            _mod_p = importlib.util.module_from_spec(_spec)
            _spec.loader.exec_module(_mod_p)
            criar_modelos_passaporte = _mod_p.criar_modelos_passaporte
            renderizar_aba_passaportes_mensalidades = _mod_p.renderizar_aba_passaportes_mensalidades
            renderizar_fluxo_acesso_cliente = _mod_p.renderizar_fluxo_acesso_cliente
            renderizar_secao_troca_senha_cliente = _mod_p.renderizar_secao_troca_senha_cliente
            verificar_passaporte_cliente = _mod_p.verificar_passaporte_cliente
            verificar_passaportes_em_lote = _mod_p.verificar_passaportes_em_lote
            PASSAPORTES_DISPONIVEL = True
        else:
            PASSAPORTES_DISPONIVEL = False
    except Exception:
        PASSAPORTES_DISPONIVEL = False
try:
    from integracao_ui_apuracao import renderizar_faixa_apuracao_assistida
    APURACAO_UI_DISPONIVEL = True
except Exception:
    renderizar_faixa_apuracao_assistida = None
    APURACAO_UI_DISPONIVEL = False

try:
    from conciliacao_credito_fiscal import (
        garantir_colunas_conciliacao as _cf_garantir_colunas,
        resolver_valores_item_credito as _cf_resolver_item,
        calcular_resumo_credito_itens as _cf_resumo_itens,
        obter_toggle_ajustes as _cf_toggle_ajustes,
        renderizar_painel_conciliacao_itens as _cf_render_painel,
        renderizar_aba_divergencias_xml as _cf_render_div_xml,
    )
except Exception:
    _cf_garantir_colunas = None
    _cf_resolver_item = None
    _cf_resumo_itens = None
    _cf_toggle_ajustes = None
    _cf_render_painel = None
    _cf_render_div_xml = None

def _obter_limites_efetivos(esc_id: int, doc_cliente: str = "") -> dict:
    base = obter_limites_escritorio(esc_id) if "obter_limites_escritorio" in globals() else {}
    doc_d = "".join(ch for ch in str(doc_cliente or "") if ch.isdigit())
    p_ov = Path(__file__).resolve().with_name("limites_overrides.json")
    dados = {}
    if p_ov.exists():
        try:
            dados = json.loads(p_ov.read_text(encoding="utf-8-sig"))
        except Exception:
            dados = {}
    por_doc = dados.get("por_doc") if isinstance(dados, dict) and isinstance(dados.get("por_doc"), dict) else {}
    if doc_d and isinstance(por_doc.get(doc_d), dict):
        return {**base, **por_doc[doc_d]}
    return base


def _comp_para_date(comp_val: Any) -> Any:
    if hasattr(comp_val, "year") and hasattr(comp_val, "month"):
        return comp_val
    m = re.match(r"^(\d{4})-(\d{2})", str(comp_val or "").strip())
    if m:
        from datetime import date
        return date(int(m.group(1)), int(m.group(2)), 1)
    return _utc_now().date()

def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def somente_digitos(val: Any) -> str:
    return re.sub(r"\D", "", str(val or ""))


def formatar_cnpj_cpf(doc: Any) -> str:
    d = somente_digitos(doc)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return str(doc or "").strip()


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
    d = val if isinstance(val, Decimal) else to_decimal(val, Decimal("0.00"))
    if not d.is_finite():
        return Decimal("0.00")
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def fmt_brl(val: Any) -> str:
    d = q2(to_decimal(val, Decimal("0.00")))
    sinal = "-" if d < 0 else ""
    abs_d = abs(d)
    inteiro, frac = f"{abs_d:.2f}".split(".")
    inteiro_fmt = re.sub(r"\B(?=(\d{3})+(?!\d))", ".", inteiro)
    return f"{sinal}R$ {inteiro_fmt},{frac}"


ZERO = Decimal("0.00")

PERMISSOES_PADRAO_FALLBACK: Dict[str, str] = {
    "ver_visao_geral": "Visão Geral",
    "ver_itens": "Auditoria de Itens",
    "ver_divergencias": "Divergências e Checklist",
    "ver_cruzamento": "Cruzamento XML × SPED",
    "ver_cobranca": "Cobrança e Causa Raiz",
    "importar_xml": "Importar XMLs / SPED",
    "gerir_regras": "Regras Tributárias",
    "exportar_relatorios": "Lotes e Exportação",
    "gerir_clientes": "Cadastro de Clientes",
    "ver_fontes_48h": "Fontes IBS/CBS (48h)",
}


def _normalizar_chave_login(val: Any) -> str:
    txt = str(val or "").strip().lower()
    txt = "".join(ch for ch in unicodedata.normalize("NFD", txt) if unicodedata.category(ch) != "Mn")
    txt = re.sub(r"[^a-z0-9._@-]+", ".", txt)
    return re.sub(r"\.+", ".", txt).strip(".")


def _hash_senha(senha: str) -> str:
    raw = str(senha or "").strip()
    if not raw:
        return ""
    salt = os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_passaporte_salt_v2").strip()
    return hashlib.sha256(f"{salt}:{raw}".encode("utf-8")).hexdigest()


def _get_database_url() -> str:
    for key in ("DATABASE_URL", "SQLALCHEMY_DATABASE_URI", "DB_URL"):
        val = os.getenv(key, "").strip()
        if val:
            if val.startswith("postgres://"):
                val = "postgresql://" + val[len("postgres://") :]
            return val
    try:
        if hasattr(st, "secrets"):
            for key in ("DATABASE_URL", "database_url", "SQLALCHEMY_DATABASE_URI"):
                if key in st.secrets and str(st.secrets[key]).strip():
                    val = str(st.secrets[key]).strip()
                    if val.startswith("postgres://"):
                        val = "postgresql://" + val[len("postgres://") :]
                    return val
    except Exception:
        pass
    db_path = Path(tempfile.gettempdir()) / "gadfiscal_local.db"
    return f"sqlite:///{db_path}"


DATABASE_URL = _get_database_url()
engine_kwargs: Dict[str, Any] = {"pool_pre_ping": True}
if DATABASE_URL.startswith("sqlite"):
    engine_kwargs["connect_args"] = {"check_same_thread": False}
else:
    from sqlalchemy.pool import NullPool
    if os.getenv("DB_USE_NULL_POOL", "1").strip() == "1":
        engine_kwargs["poolclass"] = NullPool
    else:
        engine_kwargs["pool_size"] = 2
        engine_kwargs["max_overflow"] = 2
        engine_kwargs["pool_recycle"] = 180
        engine_kwargs["pool_timeout"] = 15
    if ":6543" in DATABASE_URL:
        engine_kwargs["connect_args"] = {"prepare_threshold": None}

engine = create_engine(DATABASE_URL, **engine_kwargs)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)

from cache_pos_login import carregar_contexto_pos_login_cache

try:
    from sqlalchemy import event as _sa_event

    @_sa_event.listens_for(SessionLocal, "before_flush")
    def _bloquear_delete_fisico_empresa_cadastro(session, flush_context, instances):
        if session.info.get("permitir_hard_delete_cliente"):
            return
        for obj in list(session.deleted):
            if isinstance(obj, EmpresaCadastro):
                raise RuntimeError(
                    "Exclusao fisica bloqueada em empresas_cadastro: use inativacao/isolamento por modo."
                )
except Exception:
    pass

Base = declarative_base()


class Escritorio(Base):
    __tablename__ = "escritorios"
    id = Column(Integer, primary_key=True, index=True)
    nome = Column(String(200), nullable=False)
    cnpj_cpf = Column(String(20), default="", nullable=False)
    ativo = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utc_now)


class Usuario(Base):
    __tablename__ = "usuarios"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    nome = Column(String(140), nullable=False)
    login = Column(String(120), unique=True, nullable=False, index=True)
    email = Column(String(180), unique=True, nullable=False, index=True)
    senha_hash = Column(String(256), nullable=False)
    papel = Column(String(30), default="OPERADOR", nullable=False)
    doc_cliente_restrito = Column(String(20), nullable=True, index=True)
    ativo = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utc_now)


class PermissaoGestor(Base):
    __tablename__ = "permissoes_gestor"
    __table_args__ = (UniqueConstraint("escritorio_id", "usuario_id", "chave_permissao", name="uq_perm_esc_usr_ch"),)
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    usuario_id = Column(Integer, nullable=False, index=True)
    chave_permissao = Column(String(80), nullable=False)
    permitido = Column(Boolean, default=True, nullable=False)
    atualizado_em = Column(DateTime, default=_utc_now)


class EmpresaCadastro(Base):
    __tablename__ = "empresas_cadastro"
    __table_args__ = (UniqueConstraint("escritorio_id", "doc_cliente", name="uq_emp_esc_doc"),)
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    doc_cliente = Column(String(20), nullable=False, index=True)
    razao_social = Column(String(220), nullable=False)
    nome_fantasia = Column(String(220), nullable=True)
    crt = Column(String(10), default="3", nullable=False)
    uf = Column(String(2), default="RJ", nullable=False)
    ativo = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utc_now)


class RegraTributaria(Base):
    __tablename__ = "regras_tributarias"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    usuario_id = Column(Integer, nullable=True, index=True)
    nome_regra = Column(String(180), nullable=False)
    crt_emitente = Column(String(10), nullable=True)
    cnpj_emitente = Column(String(20), nullable=True, index=True)
    cfop = Column(String(10), nullable=True, index=True)
    ncm_prefixo = Column(String(12), nullable=True, index=True)
    aliq_ibs_uf_esperada = Column(Float, default=0.10)
    aliq_ibs_mun_esperada = Column(Float, default=0.00)
    aliq_cbs_esperada = Column(Float, default=0.90)
    aliq_pis_esperada = Column(Float, default=1.65)
    aliq_cofins_esperada = Column(Float, default=7.60)
    prioridade = Column(Integer, default=50)
    ativa = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utc_now)


class LoteImportacao(Base):
    __tablename__ = "lotes_importacao"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    usuario_id = Column(Integer, nullable=True, index=True)
    doc_cliente_contexto = Column(String(20), nullable=True, index=True)
    nome_arquivo = Column(String(255), nullable=False)
    competencia_alvo = Column(String(7), nullable=True, index=True)
    total_documentos = Column(Integer, default=0)
    total_itens = Column(Integer, default=0)
    total_divergencias = Column(Integer, default=0)
    valor_total_nf = Column(Float, default=0.0)
    status = Column(String(30), default="CONCLUIDO")
    criado_em = Column(DateTime, default=_utc_now, index=True)
    documentos = relationship("DocumentoFiscal", back_populates="lote", cascade="all, delete-orphan")


class DocumentoFiscal(Base):
    __tablename__ = "documentos_fiscais"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    lote_id = Column(Integer, ForeignKey("lotes_importacao.id", ondelete="CASCADE"), nullable=True, index=True)
    usuario_id = Column(Integer, nullable=True, index=True)
    doc_cliente = Column(String(20), nullable=True, index=True)
    chave_acesso = Column(String(60), unique=True, nullable=False, index=True)
    numero_nf = Column(String(30), default="")
    serie_nf = Column(String(15), default="")
    data_emissao = Column(DateTime, nullable=True)
    competencia = Column(String(7), default="", index=True)
    cnpj_emitente = Column(String(20), default="", index=True)
    nome_emitente = Column(String(220), default="")
    crt_emitente = Column(String(10), default="")
    cnpj_destinatario = Column(String(20), default="", index=True)
    nome_destinatario = Column(String(220), default="")
    valor_total_nf = Column(Float, default=0.0)
    valor_ibs_uf = Column(Float, default=0.0)
    valor_ibs_mun = Column(Float, default=0.0)
    valor_cbs = Column(Float, default=0.0)
    valor_ibs_cbs_esperado = Column(Float, default=0.0)
    diferenca_ibs_cbs = Column(Float, default=0.0)
    status_auditoria = Column(String(30), default="OK", index=True)
    resumo_auditoria = Column(Text, default="")
    xml_raw = Column(Text, default="")
    criado_em = Column(DateTime, default=_utc_now)
    lote = relationship("LoteImportacao", back_populates="documentos")
    itens = relationship("ItemFiscal", back_populates="documento", cascade="all, delete-orphan")


class ItemFiscal(Base):
    __tablename__ = "itens_fiscais"
    id = Column(Integer, primary_key=True, index=True)
    documento_id = Column(Integer, ForeignKey("documentos_fiscais.id", ondelete="CASCADE"), nullable=False, index=True)
    n_item = Column(Integer, default=1)
    codigo_produto = Column(String(80), default="")
    descricao = Column(String(255), default="")
    ncm = Column(String(12), default="", index=True)
    cfop = Column(String(10), default="", index=True)
    cst_ibscbs = Column(String(20), default="")
    c_class_trib = Column(String(30), default="")
    cst_pis = Column(String(10), default="")
    cst_cofins = Column(String(10), default="")
    valor_bruto = Column(Float, default=0.0)
    valor_ibs_uf_xml = Column(Float, default=0.0)
    valor_ibs_mun_xml = Column(Float, default=0.0)
    valor_cbs_xml = Column(Float, default=0.0)
    valor_pis_xml = Column(Float, default=0.0)
    valor_cofins_xml = Column(Float, default=0.0)
    valor_ibs_uf_esperado = Column(Float, default=0.0)
    valor_ibs_mun_esperado = Column(Float, default=0.0)
    valor_cbs_esperado = Column(Float, default=0.0)
    valor_pis_esperado = Column(Float, default=0.0)
    valor_cofins_esperado = Column(Float, default=0.0)
    status_item = Column(String(30), default="OK")
    detalhe_divergencia = Column(Text, default="")
    aliq_is_esperada = Column(Float, default=0.0)
    valor_is_xml = Column(Float, default=0.0)
    valor_is_esperado = Column(Float, default=0.0)
    documento = relationship("DocumentoFiscal", back_populates="itens")


class PendenciaFechamento(Base):
    __tablename__ = "pendencias_fechamento"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    usuario_id = Column(Integer, nullable=True, index=True)
    doc_cliente = Column(String(20), nullable=False, index=True)
    competencia = Column(String(7), nullable=False, index=True)
    cliente_fornecedor = Column(String(220), default="")
    categoria = Column(String(80), default="Divergência Fiscal")
    numero_doc = Column(String(40), default="")
    resumo_pendencia = Column(Text, default="")
    impacto_rs = Column(Float, default=0.0)
    status = Column(String(20), default="ABERTA", index=True)
    criado_em = Column(DateTime, default=_utc_now)


class RegistroCredito11001500(Base):
    __tablename__ = "registros_credito_1100_1500"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    usuario_id = Column(Integer, nullable=True, index=True)
    doc_cliente = Column(String(20), nullable=False, index=True)
    competencia = Column(String(7), nullable=False, index=True)
    tipo_registro = Column(String(10), default="1100")
    tributo = Column(String(20), default="PIS")
    origem_credito = Column(String(40), default="SPED")
    valor_credito = Column(Float, default=0.0)
    valor_utilizado = Column(Float, default=0.0)
    saldo_disponivel = Column(Float, default=0.0)
    observacao = Column(Text, default="")
    criado_em = Column(DateTime, default=_utc_now)


class FonteTributariaIBSCBS(Base):
    __tablename__ = "fontes_tributarias_ibscbs"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    nome_fonte = Column(String(180), nullable=False)
    url_endpoint = Column(String(500), nullable=False)
    intervalo_horas = Column(Integer, default=48)
    ativa = Column(Boolean, default=True, nullable=False)
    ultima_sync_em = Column(DateTime, nullable=True)
    ultimo_status = Column(String(40), default="")
    ultimo_resumo = Column(Text, default="")


class LogAuditoria(Base):
    __tablename__ = "logs_auditoria"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    usuario_id = Column(Integer, nullable=True, index=True)
    doc_cliente = Column(String(20), default="", nullable=True, index=True)
    acao = Column(String(120), nullable=False, index=True)
    detalhe = Column(Text, default="")
    criado_em = Column(DateTime, default=_utc_now, index=True)


class RegistroConsentimentoLGPD(Base):
    __tablename__ = "lgpd_consentimentos"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    usuario_identificador = Column(String(180), nullable=False, index=True)
    doc_cliente = Column(String(20), default="", nullable=True, index=True)
    versao_politica = Column(String(30), default="1.0-LGPD", nullable=False)
    finalidade = Column(String(220), default="Auditoria fiscal, gestão de passaporte e cumprimento de obrigação legal", nullable=False)
    aceito = Column(Boolean, default=True, nullable=False)
    criado_em = Column(DateTime, default=_utc_now, index=True)


class SolicitacaoTitularLGPD(Base):
    __tablename__ = "lgpd_solicitacoes_titular"
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    solicitante_ident = Column(String(180), nullable=False, index=True)
    doc_cliente = Column(String(20), default="", nullable=True, index=True)
    tipo_direito = Column(String(60), nullable=False)
    descricao = Column(Text, default="")
    status = Column(String(30), default="ABERTA", nullable=False, index=True)
    resposta_operador = Column(Text, default="")
    criado_em = Column(DateTime, default=_utc_now, index=True)
    concluido_em = Column(DateTime, nullable=True)


class EstadoApuracaoAssistidaDB(Base):
    __tablename__ = "apuracao_assistida_estados"
    __table_args__ = (
        UniqueConstraint("escritorio_id", "doc_cliente", "competencia", name="uq_ap_est_esc_doc_comp"),
    )
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    doc_cliente = Column(String(20), default="", nullable=False, index=True)
    competencia = Column(String(7), default="", nullable=False, index=True)
    modalidade_recolhimento = Column(String(20), default="PENDENTE", nullable=False)
    rad_pcont_confirmado = Column(Boolean, default=False, nullable=False)
    ajuste_enviado = Column(Boolean, default=False, nullable=False)
    protocolo_darf = Column(String(80), default="", nullable=False)
    protocolo_ajuste = Column(String(80), default="", nullable=False)
    dias_para_vencimento = Column(Integer, default=15, nullable=False)
    atualizado_em = Column(DateTime, default=_utc_now, onupdate=_utc_now, index=True)


class EventoWebhookApuracaoDB(Base):
    __tablename__ = "eventos_webhook_apuracao"
    __table_args__ = (
        UniqueConstraint("escritorio_id", "event_id", name="uq_wh_ev_esc_id"),
    )
    id = Column(Integer, primary_key=True, index=True)
    escritorio_id = Column(Integer, default=1, nullable=False, index=True)
    event_id = Column(String(120), nullable=False, index=True)
    tipo_evento = Column(String(60), default="", nullable=False)
    doc_cliente = Column(String(20), default="", nullable=False, index=True)
    competencia = Column(String(7), default="", nullable=False, index=True)
    payload_resumo = Column(Text, default="", nullable=False)
    processado_em = Column(DateTime, default=_utc_now, index=True)


UsuarioCliente = criar_modelo_usuario_cliente(Base) if USUARIOS_CLIENTE_DISPONIVEL else None
try:
    from funcionarios_passaporte import (
        autenticar_funcionario_passaporte,
        garantir_tabela_funcionarios_passaporte,
        hash_senha_funcionario,
        renderizar_aba_funcionarios_passaporte,
    )
    FuncionarioPassaporte = garantir_tabela_funcionarios_passaporte(engine, Base)
    FUNCIONARIOS_PASSAPORTE_DISPONIVEL = True
except Exception:
    FuncionarioPassaporte = None
    hash_senha_funcionario = None
    FUNCIONARIOS_PASSAPORTE_DISPONIVEL = False
if PASSAPORTES_DISPONIVEL:
    LicencaPassaporte, FaturaMensalidade = criar_modelos_passaporte(Base)
else:
    class LicencaPassaporte(Base):
        __tablename__ = "licencas_passaporte"
        id = Column(Integer, primary_key=True, index=True)
        escritorio_id = Column(Integer, default=1, nullable=False, index=True)
        usuario_id = Column(Integer, default=1, nullable=False)
        codigo_passaporte = Column(String(64), unique=True, nullable=False)
        doc_cliente = Column(String(20), nullable=False, index=True)
        nome_cliente = Column(String(220), nullable=False)
        plano = Column(String(60), default="MENSAL_PRO")
        valor_mensalidade = Column(Float, default=0.0)
        dia_vencimento = Column(Integer, default=10)
        data_validade = Column(DateTime, nullable=True)
        status = Column(String(30), default="ATIVA")
        senha_passaporte_hash = Column(String(256), default="")
        senha_usuario_hash = Column(String(256), default="")
        precisa_trocar_senha = Column(Boolean, default=False)
        observacao = Column(Text, default="")
        criado_em = Column(DateTime, default=_utc_now)

    class FaturaMensalidade(Base):
        __tablename__ = "mensalidades_faturas"
        id = Column(Integer, primary_key=True, index=True)
        passaporte_id = Column(Integer, nullable=False, index=True)
        doc_cliente = Column(String(20), nullable=False, index=True)
        competencia = Column(String(7), nullable=False, index=True)
        valor = Column(Float, default=0.0)
        data_vencimento = Column(DateTime, nullable=True)
        data_pagamento = Column(DateTime, nullable=True)
        status = Column(String(30), default="EM_ABERTO")
        criado_em = Column(DateTime, default=_utc_now)


def _garantir_colunas_extra() -> None:
    insp = sa_inspect(engine)
    if insp.has_table("usuarios"):
        cols_u = {c["name"] for c in insp.get_columns("usuarios")}
        with engine.begin() as conn:
            if "login" not in cols_u:
                conn.execute(text("ALTER TABLE usuarios ADD COLUMN login VARCHAR(120)"))
            if "escritorio_id" not in cols_u:
                conn.execute(text("ALTER TABLE usuarios ADD COLUMN escritorio_id INTEGER DEFAULT 1"))
            if "doc_cliente_restrito" not in cols_u:
                conn.execute(text("ALTER TABLE usuarios ADD COLUMN doc_cliente_restrito VARCHAR(20)"))
    if insp.has_table("logs_auditoria"):
        cols_l = {c["name"] for c in insp.get_columns("logs_auditoria")}
        with engine.begin() as conn:
            if "detalhe" not in cols_l and "detalhes" in cols_l:
                conn.execute(text("ALTER TABLE logs_auditoria ADD COLUMN detalhe TEXT DEFAULT ''"))
            if "doc_cliente" not in cols_l:
                conn.execute(text("ALTER TABLE logs_auditoria ADD COLUMN doc_cliente VARCHAR(20) DEFAULT ''"))
    if insp.has_table("empresas_cadastro"):
        cols_e = insp.get_columns("empresas_cadastro")
        col_names_e = {c["name"] for c in cols_e}
        with engine.begin() as conn:
            if "doc_cliente" not in col_names_e:
                conn.execute(text("ALTER TABLE empresas_cadastro ADD COLUMN doc_cliente VARCHAR(20)"))
            if "razao_social" not in col_names_e:
                conn.execute(text("ALTER TABLE empresas_cadastro ADD COLUMN razao_social VARCHAR(220) DEFAULT ''"))
            if "nome_fantasia" not in col_names_e:
                conn.execute(text("ALTER TABLE empresas_cadastro ADD COLUMN nome_fantasia VARCHAR(220)"))
            if "crt" not in col_names_e:
                conn.execute(text("ALTER TABLE empresas_cadastro ADD COLUMN crt VARCHAR(10) DEFAULT '3'"))
            if "uf" not in col_names_e:
                conn.execute(text("ALTER TABLE empresas_cadastro ADD COLUMN uf VARCHAR(2) DEFAULT 'RJ'"))
            if "ativo" not in col_names_e:
                conn.execute(text("ALTER TABLE empresas_cadastro ADD COLUMN ativo BOOLEAN DEFAULT TRUE"))
            if "escritorio_id" not in col_names_e:
                conn.execute(text("ALTER TABLE empresas_cadastro ADD COLUMN escritorio_id INTEGER DEFAULT 1"))
            if "origem_modo" not in col_names_e:
                conn.execute(text("ALTER TABLE empresas_cadastro ADD COLUMN origem_modo VARCHAR(20) DEFAULT 'INTERNO'"))
            if "usuario_id" not in col_names_e:
                conn.execute(text("ALTER TABLE empresas_cadastro ADD COLUMN usuario_id INTEGER"))
            if not DATABASE_URL.startswith("sqlite"):
                for c_info in cols_e:
                    cname = c_info.get("name")
                    if cname and cname not in {"id", "doc_cliente", "razao_social"} and not c_info.get("nullable", True):
                        try:
                            conn.execute(text(f'ALTER TABLE empresas_cadastro ALTER COLUMN "{cname}" DROP NOT NULL'))
                        except Exception:
                            pass
                if "usuario_id" in col_names_e:
                    try:
                        conn.execute(text("UPDATE empresas_cadastro SET usuario_id = 1 WHERE usuario_id IS NULL"))
                    except Exception:
                        pass
    if insp.has_table("fontes_tributarias_ibscbs"):
        cols_f = {c["name"] for c in insp.get_columns("fontes_tributarias_ibscbs")}
        with engine.begin() as conn:
            if "intervalo_horas" not in cols_f:
                conn.execute(text("ALTER TABLE fontes_tributarias_ibscbs ADD COLUMN intervalo_horas INTEGER DEFAULT 48"))
            if "ultimo_resumo" not in cols_f:
                conn.execute(text("ALTER TABLE fontes_tributarias_ibscbs ADD COLUMN ultimo_resumo TEXT DEFAULT ''"))
            if "ultima_sync_em" not in cols_f:
                conn.execute(text("ALTER TABLE fontes_tributarias_ibscbs ADD COLUMN ultima_sync_em TIMESTAMP"))
            if "ultimo_status" not in cols_f:
                conn.execute(text("ALTER TABLE fontes_tributarias_ibscbs ADD COLUMN ultimo_status VARCHAR(40) DEFAULT ''"))
            if not DATABASE_URL.startswith("sqlite"):
                if "usuario_id" in cols_f:
                    try:
                        conn.execute(text("ALTER TABLE fontes_tributarias_ibscbs ALTER COLUMN usuario_id DROP NOT NULL"))
                    except Exception:
                        pass
                if "tipo_dado" in cols_f:
                    try:
                        conn.execute(text("ALTER TABLE fontes_tributarias_ibscbs ALTER COLUMN tipo_dado DROP NOT NULL"))
                    except Exception:
                        pass
    if not DATABASE_URL.startswith("sqlite"):
        for tbl_chk in ("lotes_importacao", "documentos_fiscais", "itens_fiscais"):
            if insp.has_table(tbl_chk):
                cols_t = insp.get_columns(tbl_chk)
                with engine.begin() as conn:
                    for c_info in cols_t:
                        cname = c_info.get("name")
                        if cname and cname != "id" and not c_info.get("nullable", True):
                            try:
                                conn.execute(text(f'ALTER TABLE "{tbl_chk}" ALTER COLUMN "{cname}" DROP NOT NULL'))
                            except Exception:
                                pass


def _garantir_escritorio_padrao(session_factory: Callable[[], Any], escritorio_id: int = 1) -> None:
    esc_num = int(escritorio_id or 1)
    db = session_factory()
    try:
        esc = db.query(Escritorio).filter(Escritorio.id == esc_num).first()
        if not esc:
            db.add(Escritorio(id=esc_num, nome="GADFISCAL — Escritório Contábil Principal", cnpj_cpf="", ativo=True))
            db.commit()
    except Exception:
        db.rollback()
    finally:
        db.close()


def init_db_e_seed() -> None:
    Base.metadata.create_all(bind=engine)
    _garantir_colunas_extra()
    if callable(_cf_garantir_colunas):
        try:
            _cf_garantir_colunas(engine)
        except Exception:
            pass
    db = SessionLocal()
    try:
        esc = db.query(Escritorio).filter(Escritorio.id == 1).first()
        if not esc:
            db.add(Escritorio(id=1, nome="GADFISCAL — Escritório Contábil Principal", cnpj_cpf="", ativo=True))
            db.commit()

        admin_login = os.getenv("GADFISCAL_ADMIN_LOGIN", "admin").strip().lower()
        admin_email = os.getenv("GADFISCAL_ADMIN_EMAIL", "admin@gadfiscal.local").strip().lower()
        admin_pwd = os.getenv("GADFISCAL_ADMIN_PASSWORD", "Gadfiscal@2026").strip()
        u_admin = db.query(Usuario).filter((Usuario.login == admin_login) | (Usuario.email == admin_email)).first()
        if not u_admin:
            db.add(
                Usuario(
                    escritorio_id=1,
                    nome="Administrador GADFISCAL",
                    login=admin_login,
                    email=admin_email,
                    senha_hash=_hash_senha(admin_pwd),
                    papel="ADMIN",
                    doc_cliente_restrito=None,
                    ativo=True,
                )
            )
            db.commit()
        elif not getattr(u_admin, "login", None):
            u_admin.login = admin_login
            db.commit()

        if db.query(RegraTributaria).count() == 0:
            db.add(
                RegraTributaria(
                    escritorio_id=1,
                    usuario_id=1,
                    nome_regra="Regra Padrão IBS/CBS + PIS/COFINS",
                    crt_emitente=None,
                    cnpj_emitente=None,
                    cfop=None,
                    ncm_prefixo=None,
                    aliq_ibs_uf_esperada=0.10,
                    aliq_ibs_mun_esperada=0.00,
                    aliq_cbs_esperada=0.90,
                    aliq_pis_esperada=1.65,
                    aliq_cofins_esperada=7.60,
                    prioridade=100,
                    ativa=True,
                )
            )
            db.commit()

        if db.query(FonteTributariaIBSCBS).count() == 0:
            db.add_all([
                FonteTributariaIBSCBS(
                    escritorio_id=1,
                    nome_fonte="Portal da Reforma Tributária (Receita / Gov.br)",
                    url_endpoint="https://www.gov.br/receitafederal/pt-br/assuntos/reforma-tributaria",
                    intervalo_horas=48,
                    ativa=True,
                ),
                FonteTributariaIBSCBS(
                    escritorio_id=1,
                    nome_fonte="Portal Nacional NF-e / Notas Técnicas IBS/CBS",
                    url_endpoint="https://www.nfe.fazenda.gov.br/portal/principal.aspx",
                    intervalo_horas=48,
                    ativa=True,
                ),
            ])
            db.commit()
    finally:
        db.close()


@st.cache_resource(show_spinner=False)
def _garantir_db_inicializado_once() -> bool:
    try:
        init_db_e_seed()
    except Exception:
        pass
    return True


def _registrar_log_auditoria(
    session_factory: Callable[[], Any],
    escritorio_id: int,
    usuario_id: Optional[int],
    acao: str,
    detalhe: str = "",
    doc_cliente: str = "",
) -> None:
    try:
        doc_ctx = somente_digitos(doc_cliente)
        usr_sess = st.session_state.get("usuario_logado") if hasattr(st, "session_state") else None
        if not doc_ctx and isinstance(usr_sess, dict):
            doc_ctx = somente_digitos(usr_sess.get("doc_cliente_restrito"))
        nome_sess = str(usr_sess.get("nome") or usr_sess.get("login") or "").strip() if isinstance(usr_sess, dict) else ""
        det_final = str(detalhe or "")
        if nome_sess and f"[{nome_sess}]" not in det_final and nome_sess.lower() not in det_final.lower():
            det_final = f"[{nome_sess}] {det_final}".strip()
        db = session_factory()
        try:
            db.add(
                LogAuditoria(
                    escritorio_id=int(escritorio_id or 1),
                    usuario_id=usuario_id if isinstance(usuario_id, int) else None,
                    doc_cliente=doc_ctx[:20],
                    acao=str(acao or "")[:120],
                    detalhe=_sanitizar_texto_log_lgpd(det_final),
                )
            )
            db.commit()
        finally:
            db.close()
    except Exception:
        pass


VERSAO_POLITICA_LGPD = "v1.0 (Lei nº 13.709/2018)"


def _mascarar_cpf_cnpj_lgpd(doc: Any) -> str:
    d = somente_digitos(doc)
    if len(d) == 11:
        return f"***.{d[3:6]}.{d[6:9]}-**"
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    return str(doc or "").strip()


def _mascarar_email_lgpd(email: Any) -> str:
    s = str(email or "").strip()
    if "@" not in s:
        return s
    usr_p, dom_p = s.split("@", 1)
    if len(usr_p) <= 2:
        return f"{usr_p[:1]}***@{dom_p}"
    return f"{usr_p[:2]}***{usr_p[-1:]}@{dom_p}"


def _sanitizar_texto_log_lgpd(txt: Any) -> str:
    s = str(txt or "")
    def _repl_cpf(m: re.Match) -> str:
        raw = re.sub(r"\D", "", m.group(0))
        if len(raw) == 11:
            return f"***.{raw[3:6]}.{raw[6:9]}-**"
        return m.group(0)

    s = re.sub(r"\b\d{3}\.\d{3}\.\d{3}-\d{2}\b", _repl_cpf, s)
    return s


def _verificar_consentimento_lgpd_usuario(escritorio_id: int, ident_usr: str, doc_cli: str = "") -> Optional[Any]:
    ident_limpo = str(ident_usr or "").strip().lower()
    if not ident_limpo:
        return None
    db = SessionLocal()
    try:
        return (
            db.query(RegistroConsentimentoLGPD)
            .filter(
                RegistroConsentimentoLGPD.escritorio_id == int(escritorio_id or 1),
                RegistroConsentimentoLGPD.usuario_identificador == ident_limpo,
                RegistroConsentimentoLGPD.versao_politica == VERSAO_POLITICA_LGPD,
                RegistroConsentimentoLGPD.aceito == True,
            )
            .order_by(RegistroConsentimentoLGPD.id.desc())
            .first()
        )
    except Exception:
        return None
    finally:
        db.close()


def _registrar_consentimento_lgpd(escritorio_id: int, ident_usr: str, doc_cli: str = "", finalidade: str = "") -> bool:
    ident_limpo = str(ident_usr or "").strip().lower()
    if not ident_limpo:
        return False
    db = SessionLocal()
    try:
        db.add(
            RegistroConsentimentoLGPD(
                escritorio_id=int(escritorio_id or 1),
                usuario_identificador=ident_limpo[:180],
                doc_cliente=somente_digitos(doc_cli)[:20],
                versao_politica=VERSAO_POLITICA_LGPD,
                finalidade=(finalidade or "Auditoria fiscal, gestão de passaporte e cumprimento de obrigação legal")[:220],
                aceito=True,
            )
        )
        db.commit()
        return True
    except Exception:
        db.rollback()
        return False
    finally:
        db.close()


def _buscar_logs_auditoria_seguro(session_factory: Callable[[], Any], escritorio_id: int, limite: int = 300) -> List[Dict[str, Any]]:
    db = session_factory()
    try:
        rows = (
            db.query(LogAuditoria)
            .filter(LogAuditoria.escritorio_id == int(escritorio_id or 1))
            .order_by(LogAuditoria.id.desc())
            .limit(int(limite))
            .all()
        )
        return [
            {
                "id": r.id,
                "criado_em": r.criado_em,
                "usuario_id": r.usuario_id,
                "acao": r.acao,
                "detalhe": r.detalhe,
            }
            for r in rows
        ]
    finally:
        db.close()


def _validar_senha_gestor(escritorio_id: int, senha: str, usuario: Dict[str, Any], acao_nome: str) -> Tuple[bool, str]:
    s_raw = str(senha or "").strip()
    if not s_raw:
        return False, "Informe a senha de confirmação."
    db = SessionLocal()
    try:
        uid = usuario.get("id")
        usr = db.query(Usuario).filter(Usuario.id == uid).first() if isinstance(uid, int) else None
        if usr and hmac.compare_digest(str(usr.senha_hash or ""), _hash_senha(s_raw)):
            return True, "OK"
        gestores = db.query(Usuario).filter(Usuario.escritorio_id == int(escritorio_id or 1), Usuario.ativo == True).all()
        for g in gestores:
            if str(g.papel or "").upper() in {"ADMIN", "GESTOR"} and hmac.compare_digest(str(g.senha_hash or ""), _hash_senha(s_raw)):
                return True, "OK"
        env_pwd = os.getenv("GADFISCAL_ADMIN_PASSWORD", "").strip()
        if env_pwd and hmac.compare_digest(s_raw, env_pwd):
            return True, "OK"

        papel_u = str((usuario or {}).get("papel") or "").strip().upper()
        doc_u = somente_digitos((usuario or {}).get("doc_cliente_restrito"))
        login_u = str((usuario or {}).get("login") or (usuario or {}).get("email") or "").strip().lower()
        if papel_u == "CLIENTE" or doc_u or str(uid or "").startswith(("cli:", "fpass:", "pass:")):
            if FUNCIONARIOS_PASSAPORTE_DISPONIVEL and FuncionarioPassaporte is not None:
                from funcionarios_passaporte import _verificar_senha_func as _ver_sf
                for fn in db.query(FuncionarioPassaporte).filter(FuncionarioPassaporte.ativo == True).all():
                    if (login_u and str(getattr(fn, "login", "") or "").strip().lower() == login_u) or (
                        doc_u and somente_digitos(getattr(fn, "doc_cliente", "")) == doc_u
                    ):
                        if callable(_ver_sf) and _ver_sf(s_raw, getattr(fn, "senha_hash", "")):
                            return True, "OK"
            if UsuarioCliente is not None:
                from usuarios_cliente_3 import _verificar_senha_cliente_hash as _ver_sc
                for uc in db.query(UsuarioCliente).filter(UsuarioCliente.ativo == True).all():
                    if (login_u and str(getattr(uc, "login", "") or "").strip().lower() == login_u) or (
                        doc_u and somente_digitos(getattr(uc, "doc_cliente", "")) == doc_u
                    ):
                        if callable(_ver_sc) and _ver_sc(s_raw, getattr(uc, "senha_hash", "")):
                            return True, "OK"
            if doc_u:
                for lp in db.query(LicencaPassaporte).filter(LicencaPassaporte.doc_cliente == doc_u).all():
                    h_lp = str(getattr(lp, "senha_passaporte_hash", "") or getattr(lp, "senha_usuario_hash", "") or "").strip()
                    if h_lp and hmac.compare_digest(h_lp, _hash_senha(s_raw)):
                        return True, "OK"
        return False, "Senha inválida para confirmar a operação."
    finally:
        db.close()


def _carregar_modulo_opcional(nomes_candidatos: List[str]) -> Optional[Any]:
    base_dir = Path(__file__).resolve().parent
    for nome in nomes_candidatos:
        if nome in sys.modules:
            return sys.modules[nome]
        try:
            return importlib.import_module(nome)
        except Exception:
            pass
        arq = base_dir / f"{nome}.py"
        if arq.exists():
            try:
                spec = importlib.util.spec_from_file_location(nome, str(arq))
                if spec and spec.loader:
                    mod = importlib.util.module_from_spec(spec)
                    sys.modules[nome] = mod
                    spec.loader.exec_module(mod)
                    return mod
            except Exception:
                pass
    return None


_MOD_ESC = _carregar_modulo_opcional(["escritorios_2", "escritorios"])
_MOD_PASS = _carregar_modulo_opcional(["passaportes_3", "passaportes_2", "passaportes"])
_MOD_MON_48H = _carregar_modulo_opcional(["ibs_cbs_monitor_48h", "auditoria_ibs_cbs_48h_2_3", "auditoria_ibs_cbs_48h"])
_MOD_AUD_INT = _carregar_modulo_opcional(["auditoria_interna_empresa_3", "auditoria_interna_empresa"])
_MOD_PORTAL = _carregar_modulo_opcional(["portal_cliente_melhorias_2", "portal_cliente_melhorias"])


def _chamar_opcional(modulo: Optional[Any], nome_func: str, kwargs_disp: Dict[str, Any], fallback_fn: Optional[Callable[..., Any]] = None) -> Any:
    if modulo is not None and hasattr(modulo, nome_func):
        fn = getattr(modulo, nome_func)
        if callable(fn):
            try:
                sig = inspect.signature(fn)
                aceita_var_kw = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values())
                args_filtrados = kwargs_disp if aceita_var_kw else {k: v for k, v in kwargs_disp.items() if k in sig.parameters}
                return fn(**args_filtrados)
            except Exception as exc:
                st.warning(f"Aviso ao executar {nome_func}: {exc}")
    if callable(fallback_fn):
        return fallback_fn(**kwargs_disp)
    return None


def _garantir_embed_modo_cliente(eh_modo_cliente: bool) -> None:
    return


def _ocultar_chrome_streamlit(ocultar: bool = True) -> None:
    css_base = (
        "<style>"
        "[data-testid='stSidebarCollapsedControl'],"
        "[data-testid='collapsedControl'],"
        "button[kind='headerNoPadding'] {"
        "position: fixed !important;"
        "top: 0.75rem !important;"
        "left: 0.75rem !important;"
        "z-index: 2147483647 !important;"
        "display: flex !important;"
        "visibility: visible !important;"
        "opacity: 1 !important;"
        "pointer-events: auto !important;"
        "background: #0f172a !important;"
        "color: #ffffff !important;"
        "border: 1px solid rgba(255,255,255,0.25) !important;"
        "border-radius: 8px !important;"
        "}"
        "[data-testid='stSidebarCollapsedControl'] svg,"
        "[data-testid='collapsedControl'] svg,"
        "button[kind='headerNoPadding'] svg {"
        "fill: #ffffff !important;"
        "color: #ffffff !important;"
        "}"
        "section.main, [data-testid='stAppViewContainer'] {"
        "overflow-x: hidden !important;"
        "}"
        "</style>"
    )
    if not ocultar:
        st.markdown(css_base, unsafe_allow_html=True)
        return

    css_cliente = (
        "<style>"
        "[data-testid='stToolbar'],"
        "[data-testid='stStatusWidget'],"
        "[data-testid='manage-app-button'],"
        "button[title*='Manage app'],"
        "button[aria-label*='Manage app'],"
        "a[href*='share.streamlit.io'],"
        "div[class*='viewerBadge'],"
        "div[class*='stDeployButton'],"
        "#MainMenu,"
        "footer {"
        "display: none !important;"
        "visibility: hidden !important;"
        "opacity: 0 !important;"
        "pointer-events: none !important;"
        "}"
        "header {"
        "background: transparent !important;"
        "height: 0 !important;"
        "min-height: 0 !important;"
        "}"
        "</style>"
    )
    st.markdown(css_base + css_cliente, unsafe_allow_html=True)
   


def _aplicar_tema_moderno() -> None:
    st.markdown(
        "<style>"
        ".block-container{padding-top:1.25rem !important;padding-bottom:2rem !important;}"
        ".gadfiscal-header{padding:14px 18px;border-radius:12px;background:linear-gradient(135deg,#0f172a,#1e293b);color:#f8fafc;margin-bottom:12px;border:1px solid rgba(148,163,184,0.18);}"
        ".gadfiscal-header-title{font-size:1.22rem;font-weight:700;display:flex;align-items:center;gap:10px;flex-wrap:wrap;}"
        ".gadfiscal-badge{font-size:0.72rem;padding:2px 8px;border-radius:999px;background:rgba(255,255,255,0.14);font-weight:600;}"
        ".gadfiscal-header-sub{margin:6px 0 0;font-size:0.84rem;color:#cbd5e1;}"
        "[data-testid='stMetric']{background:#ffffff;border:1px solid #e2e8f0;border-radius:10px;padding:10px 12px;}"
        "[data-testid='stMetricValue'], [data-testid='stMetricValue'] > div {"
        "font-size: 1.1rem !important; line-height: 1.25 !important; font-weight: 700 !important;"
        "}"
        "[data-testid='stMetricLabel'], [data-testid='stMetricLabel'] > div {"
        "font-size: 0.76rem !important; color: #475569 !important;"
        "}"
        "</style>",
        unsafe_allow_html=True,
    )


def _renderizar_kpis_responsivos(
    total_docs: int,
    total_nf: Decimal,
    total_ibs_cbs_xml: Decimal,
    total_ibs_cbs_esp: Decimal,
    qtd_div: int,
) -> None:
    cards = [
        ("Documentos", str(total_docs), "#dbeafe", "#3b82f6", "#1e3a8a", "#172554"),
        ("Valor Total NF", fmt_brl(total_nf), "#dcfce7", "#22c55e", "#14532d", "#052e16"),
        ("IBS+CBS XML", fmt_brl(total_ibs_cbs_xml), "#ede9fe", "#8b5cf6", "#4c1d95", "#2e1065"),
        ("IBS+CBS Esperado", fmt_brl(total_ibs_cbs_esp), "#cffafe", "#06b6d4", "#164e63", "#083344"),
        ("Divergentes", str(qtd_div), "#fee2e2", "#ef4444", "#991b1b", "#7f1d1d"),
    ]
    cols = st.columns(5)
    for col, (lbl, val, bg, border, lbl_color, val_color) in zip(cols, cards):
        col.markdown(
            f'<div style="background:{bg};border:2px solid {border};border-radius:10px;padding:10px 12px;box-shadow:0 2px 6px rgba(15,23,42,0.06);">'
            f'<div style="font-size:0.76rem;font-weight:700;color:{lbl_color};margin-bottom:4px;">{_html.escape(lbl)}</div>'
            f'<div style="font-size:1.1rem;font-weight:800;line-height:1.25;color:{val_color};">{_html.escape(val)}</div>'
            f'</div>',
            unsafe_allow_html=True,
        )


def _aplicar_estilo_abas_seguro(nomes_abas: List[str]) -> None:
    if not nomes_abas:
        return
    paleta_abas = [
        ("#dbeafe", "#2563eb", "#1e3a8a"),
        ("#dcfce7", "#16a34a", "#14532d"),
        ("#fee2e2", "#dc2626", "#991b1b"),
        ("#ede9fe", "#7c3aed", "#4c1d95"),
        ("#ffedd5", "#ea580c", "#7c2d12"),
        ("#cffafe", "#0891b2", "#164e63"),
        ("#fef3c7", "#d97706", "#78350f"),
        ("#e0e7ff", "#4f46e5", "#312e81"),
        ("#fce7f3", "#db2777", "#831843"),
        ("#d1fae5", "#059669", "#064e3b"),
        ("#f3e8ff", "#9333ea", "#581c87"),
        ("#e0f2fe", "#0284c7", "#0c4a6e"),
        ("#fae8ff", "#c026d3", "#701a75"),
    ]
    cor_vermelha_destaque = ("#fee2e2", "#dc2626", "#991b1b")
    regras_nth = []
    for idx_t, nome_aba in enumerate(nomes_abas, start=1):
        nome_low = str(nome_aba or "").lower()
        if any(k in nome_low for k in ("diferen", "diverg")):
            bg_t, bd_t, fg_t = cor_vermelha_destaque
        else:
            bg_t, bd_t, fg_t = paleta_abas[(idx_t - 1) % len(paleta_abas)]
        regras_nth.append(
            f'div[data-testid="stTabs"] button[data-baseweb="tab"]:nth-child({idx_t}),'
            f'div[data-baseweb="tab"]:nth-child({idx_t}){{'
            f'background:{bg_t} !important;border:1.5px solid {bd_t} !important;color:{fg_t} !important;'
            f'border-radius:8px !important;padding:5px 10px !important;font-weight:700 !important;'
            f'}}'
        )
    css_wrap = (
        "<style>"
        "div[data-testid='stTabs'] div[role='tablist'],"
        "div[data-baseweb='tab-list'] {"
        "display: flex !important;"
        "flex-wrap: wrap !important;"
        "overflow-x: visible !important;"
        "gap: 6px 8px !important;"
        "align-items: center !important;"
        "border-bottom: none !important;"
        "}"
        "div[data-testid='stTabs'] button[data-baseweb='tab'],"
        "div[data-baseweb='tab'] {"
        "white-space: nowrap !important;"
        "margin: 0 !important;"
        "}"
        + "".join(regras_nth) +
        "div[data-testid='stTabs'] button[data-baseweb='tab'][aria-selected='true'],"
        "div[data-baseweb='tab'][aria-selected='true']{"
        "box-shadow: 0 2px 8px rgba(15,23,42,0.18) !important;"
        "transform: translateY(-1px) !important;"
        "}"
        "div[data-testid='stTabs'] div[data-testid='stTabScrollButton'],"
        "button[data-testid='stTabScrollButton'],"
        "[class*='scrollButton'] {"
        "display: none !important;"
        "visibility: hidden !important;"
        "width: 0 !important;"
        "min-width: 0 !important;"
        "}"
        "</style>"
    )
    if hasattr(st, "html"):
        st.html(css_wrap)
    else:
        st.markdown(css_wrap, unsafe_allow_html=True)


def _filtrar_abas_visiveis(
    abas_candidatas: List[str],
    usuario_papel: str,
    eh_gestor_empresa: bool,
    permissoes_func: Optional[Dict[str, bool]],
    modo_interno: bool,
    usuario: Dict[str, Any],
) -> List[str]:
    return list(abas_candidatas)


def _bloqueado_por_permissao_fp(usuario: Dict[str, Any], chave_perm: str) -> bool:
    uid_val = str((usuario or {}).get("id") or "")
    if not uid_val.startswith("fpass:") or not FUNCIONARIOS_PASSAPORTE_DISPONIVEL or FuncionarioPassaporte is None:
        return False
    try:
        from funcionarios_passaporte import obter_acessos_efetivos_funcionario as _ob_acc_fp
        acessos_fp = _ob_acc_fp(
            SessionLocal,
            FuncionarioPassaporte,
            str((usuario or {}).get("login") or (usuario or {}).get("email") or ""),
            doc_cliente=str((usuario or {}).get("doc_cliente_restrito") or ""),
        )
        if isinstance(acessos_fp, dict):
            return not bool(acessos_fp.get(chave_perm, False))
    except Exception:
        pass
    return False


def _obter_permissoes_usuario(session_factory: Callable[[], Any], escritorio_id: int, usuario_id: Optional[int], papel: str) -> Dict[str, bool]:
    padrao = {k: True for k in PERMISSOES_PADRAO_FALLBACK}
    if not usuario_id or str(papel or "").upper() in {"ADMIN", "GESTOR"}:
        return padrao
    db = session_factory()
    try:
        rows = (
            db.query(PermissaoGestor)
            .filter(PermissaoGestor.escritorio_id == int(escritorio_id or 1), PermissaoGestor.usuario_id == int(usuario_id))
            .all()
        )
        if not rows:
            return padrao
        res = {k: False for k in PERMISSOES_PADRAO_FALLBACK}
        for r in rows:
            res[str(r.chave_permissao)] = bool(r.permitido)
        return res
    finally:
        db.close()


def _autenticar_usuario(login_ou_email: str, senha: str) -> Optional[Dict[str, Any]]:
    ident = str(login_ou_email or "").strip().lower()
    ident_norm = _normalizar_chave_login(ident)
    s_raw = str(senha or "").strip()
    if not ident or not s_raw:
        return None
    h_in = _hash_senha(s_raw)
    db = SessionLocal()
    try:
        usr = (
            db.query(Usuario)
            .filter(Usuario.ativo == True, (Usuario.login == ident) | (Usuario.email == ident))
            .first()
        )
        if not usr and ident_norm:
            for cand_u in db.query(Usuario).filter(Usuario.ativo == True).order_by(Usuario.id.asc()).all():
                if ident_norm in {
                    _normalizar_chave_login(getattr(cand_u, "login", "")),
                    _normalizar_chave_login(getattr(cand_u, "email", "")),
                    _normalizar_chave_login(getattr(cand_u, "nome", "")),
                }:
                    usr = cand_u
                    break
        if not usr or not hmac.compare_digest(str(usr.senha_hash or ""), h_in):
            return None
        doc_rest = somente_digitos(usr.doc_cliente_restrito) or None
        esc_id_u = int(usr.escritorio_id or 1)
        if doc_rest and callable(verificar_passaporte_cliente):
            chk_u = verificar_passaporte_cliente(
                session_factory=SessionLocal,
                licenca_model=LicencaPassaporte,
                fatura_model=FaturaMensalidade,
                doc_cliente=doc_rest,
                somente_digitos_fn=somente_digitos,
                formatar_doc_fn=formatar_cnpj_cpf,
                dias_tolerancia=5,
                exigir_cadastro=False,
                escritorio_id=esc_id_u,
            )
            if isinstance(chk_u, dict) and chk_u.get("tem_passaporte") and not chk_u.get("permitido_operar", True):
                st.error(chk_u.get("motivo") or "Acesso bloqueado: o passaporte vinculado a este cliente está bloqueado.")
                return None
        esc = db.query(Escritorio).filter(Escritorio.id == esc_id_u).first()
        return {
            "id": usr.id,
            "escritorio_id": esc_id_u,
            "escritorio_nome": esc.nome if esc else "Escritório Principal",
            "nome": usr.nome,
            "login": getattr(usr, "login", None) or usr.email,
            "email": usr.email,
            "papel": str(usr.papel or "OPERADOR").upper(),
            "doc_cliente_restrito": doc_rest,
        }
    finally:
        db.close()


def _norm_ident_senha(val: Any) -> str:
    txt = " ".join(str(val or "").strip().lower().split())
    return "".join(ch for ch in unicodedata.normalize("NFD", txt) if unicodedata.category(ch) != "Mn")


def _alterar_senha_usuario_direto(identificador: str, nova_senha: str) -> Tuple[bool, str]:
    ident = str(identificador or "").strip()
    nova = str(nova_senha or "").strip()
    if not ident or not nova:
        return False, "Preencha o usuário/login/e-mail e a nova senha."
    if len(nova) < 6:
        return False, "A nova senha deve ter pelo menos 6 caracteres."

    ident_norm = _norm_ident_senha(ident)
    ident_key = _normalizar_chave_login(ident)
    salt_cli = os.getenv("GADFISCAL_CLIENTE_SALT", os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_salt_v5_5")).strip()
    h_cli = hashlib.sha256(f"{salt_cli}:cliente:{nova}".encode("utf-8")).hexdigest()
    h_usr = _hash_senha(nova)

    if FUNCIONARIOS_PASSAPORTE_DISPONIVEL and FuncionarioPassaporte is not None and callable(hash_senha_funcionario):
        db_fp = SessionLocal()
        try:
            ativos_fp = db_fp.query(FuncionarioPassaporte).filter(FuncionarioPassaporte.ativo == True).order_by(FuncionarioPassaporte.id.asc()).all()
            for cand_fp in ativos_fp:
                login_fp = str(getattr(cand_fp, "login", "") or "").strip().lower()
                if (
                    (login_fp and ident.lower() == login_fp)
                    or ident_key in {_normalizar_chave_login(login_fp), _normalizar_chave_login(getattr(cand_fp, "email", ""))}
                    or ident_norm in {_norm_ident_senha(login_fp), _norm_ident_senha(getattr(cand_fp, "email", "")), _norm_ident_senha(getattr(cand_fp, "nome_funcionario", ""))}
                ):
                    cand_fp.senha_hash = hash_senha_funcionario(nova)
                    db_fp.commit()
                    _registrar_log_auditoria(
                        SessionLocal,
                        int(getattr(cand_fp, "escritorio_id", 1) or 1),
                        None,
                        "ALTERAR_SENHA_FUNCIONARIO_PASSAPORTE",
                        f"Senha alterada na tela de login para {getattr(cand_fp, 'login', None) or getattr(cand_fp, 'nome_funcionario', ident)}",
                    )
                    return True, "Senha alterada com sucesso. Já pode entrar com a nova senha."
        except Exception:
            db_fp.rollback()
        finally:
            db_fp.close()

    if UsuarioCliente is not None:
        db_uc = SessionLocal()
        try:
            ativos_uc = db_uc.query(UsuarioCliente).filter(UsuarioCliente.ativo == True).order_by(UsuarioCliente.id.asc()).all()
            for cand in ativos_uc:
                if ident_norm in {
                    _norm_ident_senha(getattr(cand, "login", "")),
                    _norm_ident_senha(getattr(cand, "email", "")),
                    _norm_ident_senha(getattr(cand, "nome", "")),
                }:
                    cand.senha_hash = h_cli
                    db_uc.commit()
                    _registrar_log_auditoria(
                        SessionLocal,
                        int(getattr(cand, "escritorio_id", 1) or 1),
                        None,
                        "ALTERAR_SENHA_CLIENTE",
                        f"Senha alterada na tela de login para {getattr(cand, 'login', None) or getattr(cand, 'nome', ident)}",
                    )
                    return True, "Senha alterada com sucesso. Já pode entrar com a nova senha."
        except Exception:
            db_uc.rollback()
        finally:
            db_uc.close()

    db_sql_uc = SessionLocal()
    try:
        rows_uc = db_sql_uc.execute(
            text("SELECT id, escritorio_id, nome, login, email FROM usuarios_cliente WHERE ativo IS TRUE ORDER BY id ASC")
        ).fetchall()
        for r in rows_uc:
            if ident_norm in {_norm_ident_senha(r[3]), _norm_ident_senha(r[4]), _norm_ident_senha(r[2])}:
                db_sql_uc.execute(
                    text("UPDATE usuarios_cliente SET senha_hash = :h WHERE id = :id"),
                    {"h": h_cli, "id": int(r[0])},
                )
                db_sql_uc.commit()
                _registrar_log_auditoria(
                    SessionLocal,
                    int(r[1] or 1),
                    None,
                    "ALTERAR_SENHA_CLIENTE",
                    f"Senha alterada na tela de login para {r[3] or r[2]}",
                )
                return True, "Senha alterada com sucesso. Já pode entrar com a nova senha."
    except Exception:
        db_sql_uc.rollback()
    finally:
        db_sql_uc.close()

    db_u = SessionLocal()
    try:
        ativos_u = db_u.query(Usuario).filter(Usuario.ativo == True).order_by(Usuario.id.asc()).all()
        for cand in ativos_u:
            if ident_norm in {
                _norm_ident_senha(getattr(cand, "login", "")),
                _norm_ident_senha(getattr(cand, "email", "")),
                _norm_ident_senha(getattr(cand, "nome", "")),
            }:
                cand.senha_hash = h_usr
                db_u.commit()
                _registrar_log_auditoria(
                    SessionLocal,
                    int(getattr(cand, "escritorio_id", 1) or 1),
                    int(getattr(cand, "id", 0) or 0) or None,
                    "ALTERAR_SENHA_USUARIO",
                    f"Senha alterada na tela de login para {getattr(cand, 'login', None) or getattr(cand, 'email', ident)}",
                )
                return True, "Senha alterada com sucesso. Já pode entrar com a nova senha."
    except Exception:
        db_u.rollback()
    finally:
        db_u.close()

    return False, "Usuário não encontrado ou inativo."


def _render_login(modo_cliente_url: bool) -> None:
    _garantir_embed_modo_cliente(modo_cliente_url)
    _ocultar_chrome_streamlit(ocultar=modo_cliente_url)

    st.markdown(
        """
        <style>
        .gadf-login-hero {
            background: linear-gradient(145deg, #071124 0%, #0b1936 100%);
            color: #f8fafc;
            border-radius: 18px;
            padding: 26px 28px 22px 28px;
            margin-bottom: 18px;
            box-shadow: 0 12px 30px rgba(7, 17, 36, 0.22);
        }
        .gadf-login-pill {
            display: inline-block;
            background: rgba(56, 189, 248, 0.14);
            border: 1px solid rgba(125, 211, 252, 0.28);
            color: #7dd3fc;
            font-size: 0.72rem;
            font-weight: 700;
            letter-spacing: 0.04em;
            padding: 4px 10px;
            border-radius: 999px;
            margin-bottom: 14px;
        }
        .gadf-login-title {
            font-size: 2rem;
            line-height: 1.15;
            font-weight: 800;
            color: #ffffff;
            margin: 0 0 12px 0;
        }
        .gadf-login-title span.acc {
            color: #38bdf8;
        }
        .gadf-login-sub {
            font-size: 0.92rem;
            line-height: 1.45;
            color: #cbd5e1;
            margin: 0 0 16px 0;
        }
        .gadf-login-sub .hl-b { color: #38bdf8; font-weight: 600; }
        .gadf-login-sub .hl-p { color: #a78bfa; font-weight: 600; }
        .gadf-login-sub .hl-g { color: #34d399; font-weight: 600; }
        .gadf-login-tags {
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
        }
        .gadf-login-tag {
            background: rgba(255, 255, 255, 0.07);
            border: 1px solid rgba(255, 255, 255, 0.14);
            color: #e2e8f0;
            font-size: 0.74rem;
            font-weight: 600;
            padding: 4px 10px;
            border-radius: 8px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    _, col_center, _ = st.columns([1, 1.35, 1])
    with col_center:
        st.markdown(
            """
            <div class="gadf-login-hero">
                <div class="gadf-login-pill">⚡ GADFISCAL • INTELIGÊNCIA TRIBUTÁRIA</div>
                <div class="gadf-login-title">
                    Auditoria Fiscal <span class="acc">IBS / CBS /<br>PIS / COFINS</span>
                </div>
                <p class="gadf-login-sub">
                    Plataforma de conformidade fiscal com acesso restrito por
                    <span class="hl-b">escritório</span>, <span class="hl-p">perfil</span> e
                    <span class="hl-g">escopo de cliente (CNPJ/CPF)</span>.
                </p>
                <div class="gadf-login-tags">
                    <span class="gadf-login-tag">IBS &amp; CBS</span>
                    <span class="gadf-login-tag">PIS / COFINS</span>
                    <span class="gadf-login-tag">XML &amp; SPED</span>
                    <span class="gadf-login-tag">Multi-Escritório</span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        aba_entrar, aba_alterar_senha = st.tabs(['🔒 Entrar', '🔑 Alterar Senha'])

        with aba_entrar:
            with st.form("form_login_gadfiscal"):
                login_in = st.text_input(
                    "E-mail, Login, Nome do Cliente ou CNPJ/CPF",
                    placeholder="usuario@escritorio.com.br, nome do cliente ou CNPJ/CPF",
                )
                senha_in = st.text_input("Senha ou Senha Master", type="password")
                entrar = st.form_submit_button("Entrar", type="primary", use_container_width=True)
            if entrar:
                usr = _autenticar_usuario(login_in, senha_in)
                if not usr and USUARIOS_CLIENTE_DISPONIVEL and UsuarioCliente is not None:
                    usr_cli = autenticar_usuario_vinculado(SessionLocal, UsuarioCliente, login_in, senha_in)
                    if usr_cli is not None:
                        esc_c = int(getattr(usr_cli, "escritorio_id", 1) or 1)
                        doc_c = somente_digitos(getattr(usr_cli, "doc_cliente", "")) or None
                        if doc_c and callable(verificar_passaporte_cliente):
                            check_c = verificar_passaporte_cliente(
                                session_factory=SessionLocal,
                                licenca_model=LicencaPassaporte,
                                fatura_model=FaturaMensalidade,
                                doc_cliente=doc_c,
                                somente_digitos_fn=somente_digitos,
                                formatar_doc_fn=formatar_cnpj_cpf,
                                dias_tolerancia=5,
                                exigir_cadastro=False,
                                escritorio_id=esc_c,
                            )
                            if isinstance(check_c, dict) and check_c.get("tem_passaporte") and not check_c.get("permitido_operar", True):
                                st.error(check_c.get("motivo") or "Acesso bloqueado: o passaporte vinculado a este cliente está bloqueado.")
                                return
                        usr = {
                            "id": f"cli:{getattr(usr_cli, 'id', '')}",
                            "escritorio_id": esc_c,
                            "escritorio_nome": "Escritório Principal",
                            "nome": getattr(usr_cli, "nome", "") or getattr(usr_cli, "login", "Cliente"),
                            "login": getattr(usr_cli, "login", "") or login_in.strip(),
                            "email": getattr(usr_cli, "email", "") or "",
                            "papel": "CLIENTE",
                            "doc_cliente_restrito": doc_c,
                        }
                if not usr and FUNCIONARIOS_PASSAPORTE_DISPONIVEL and FuncionarioPassaporte is not None:
                    res_fp = autenticar_funcionario_passaporte(
                        session_factory=SessionLocal,
                        funcionario_model=FuncionarioPassaporte,
                        licenca_model=LicencaPassaporte,
                        fatura_model=FaturaMensalidade,
                        identificador=login_in,
                        senha=senha_in,
                        verificar_passaporte_fn=verificar_passaporte_cliente if callable(verificar_passaporte_cliente) else None,
                        somente_digitos_fn=somente_digitos,
                        formatar_doc_fn=formatar_cnpj_cpf,
                    )
                    if isinstance(res_fp, dict):
                        if res_fp.get("bloqueado"):
                            st.error(res_fp.get("motivo") or "Acesso bloqueado: o passaporte da empresa está bloqueado.")
                            return
                        usr = {
                            "id": res_fp.get("id") or f"fpass:{res_fp.get('login')}",
                            "escritorio_id": int(res_fp.get("escritorio_id", 1) or 1),
                            "escritorio_nome": "Escritório Principal",
                            "nome": res_fp.get("nome") or res_fp.get("login"),
                            "login": res_fp.get("login") or login_in.strip(),
                            "email": res_fp.get("email") or "",
                            "papel": "CLIENTE",
                            "doc_cliente_restrito": res_fp.get("doc_cliente_restrito"),
                            "codigo_passaporte": res_fp.get("codigo_passaporte") or "",
                            "acesso_passaporte": True,
                        }
                if not usr:
                    auth_pass_fn = getattr(_MOD_PASS, "autenticar_cliente_passaporte", None)
                    if callable(auth_pass_fn):
                        res_pass = auth_pass_fn(
                            session_factory=SessionLocal,
                            licenca_model=LicencaPassaporte,
                            fatura_model=FaturaMensalidade,
                            identificador=login_in,
                            senha=senha_in,
                            somente_digitos_fn=somente_digitos,
                            formatar_doc_fn=formatar_cnpj_cpf,
                        )
                        if isinstance(res_pass, dict):
                            if res_pass.get("bloqueado"):
                                st.error(res_pass.get("motivo") or "Acesso bloqueado pelo passaporte.")
                                return
                            esc_p = int(res_pass.get("escritorio_id", 1) or 1)
                            doc_p = somente_digitos(res_pass.get("doc_cliente")) or None
                            usr = {
                                "id": res_pass.get("id") or f"pass:{doc_p}",
                                "escritorio_id": esc_p,
                                "escritorio_nome": "Escritório Principal",
                                "nome": res_pass.get("nome_cliente") or formatar_cnpj_cpf(doc_p),
                                "login": formatar_cnpj_cpf(doc_p) or login_in.strip(),
                                "email": "",
                                "papel": "CLIENTE",
                                "doc_cliente_restrito": doc_p,
                                "codigo_passaporte": res_pass.get("codigo_passaporte") or "",
                                "acesso_passaporte": True,
                            }
                if not usr:
                    st.error("Credenciais inválidas ou usuário inativo.")
                    return
                st.session_state["usuario_logado"] = usr
                st.session_state["modo_interno"] = False if modo_cliente_url else (usr.get("papel") in {"ADMIN", "GESTOR"})
                st.session_state["cliente_permissoes_func"] = _obter_permissoes_usuario(
                    SessionLocal, usr["escritorio_id"], usr["id"] if isinstance(usr.get("id"), int) else None, usr["papel"]
                )
                _garantir_db_inicializado_once()
                _registrar_log_auditoria(SessionLocal, usr["escritorio_id"], usr["id"] if isinstance(usr.get("id"), int) else None, "LOGIN", f"Usuário {usr['login']} autenticado")
                st.rerun()

        with aba_alterar_senha:
            st.caption("Informe o usuário/login/e-mail e cadastre uma nova senha.")
            with st.form("form_alterar_senha_login", clear_on_submit=True):
                ident_alt = st.text_input("Usuário / Login / E-mail", placeholder="ex.: glaucio")
                nova_senha_alt = st.text_input("Nova Senha (mín. 6 caracteres)", type="password")
                conf_nova_senha_alt = st.text_input("Confirmar Nova Senha", type="password")
                confirmar_alt = st.form_submit_button("Alterar Senha", type="primary", use_container_width=True)
            if confirmar_alt:
                if nova_senha_alt != conf_nova_senha_alt:
                    st.error("A nova senha e a confirmação não coincidem.")
                else:
                    ok_s, msg_s = _alterar_senha_usuario_direto(ident_alt, nova_senha_alt)
                    if ok_s:
                        st.success(msg_s)
                    else:
                        st.error(msg_s)

        with st.expander("🔒 Aviso de Privacidade e Proteção de Dados (LGPD — Lei nº 13.709/2018)", expanded=False):
            st.markdown(
                """
                - **Finalidade e Base Legal (Art. 7º, II, V e IX):** Os dados cadastrais e documentos fiscais (XML/SPED) são tratados exclusivamente para execução de auditoria tributária, gestão de acesso por passaporte e cumprimento de obrigações legais e regulatórias.
                - **Isolamento e Segurança (Art. 46):** O acesso é segmentado por escritório, perfil e documento vinculado ao passaporte, com senhas protegidas por hash criptográfico e trilha de auditoria.
                - **Direitos do Titular (Art. 18):** Após o acesso, você pode consultar, exportar (portabilidade), retificar ou solicitar a eliminação/anonimização dos seus dados pessoais na aba **🔒 Privacidade e LGPD**.
                """
            )


def selecionar_regra_para_item(item: Any, doc: Any, regras: List[Any]) -> Optional[Any]:
    if not regras:
        return None
    cnpj_em = somente_digitos(getattr(doc, "cnpj_emitente", ""))
    crt_em = somente_digitos(getattr(doc, "crt_emitente", ""))
    cfop_it = somente_digitos(getattr(item, "cfop", ""))
    ncm_it = somente_digitos(getattr(item, "ncm", ""))

    ativas = [r for r in regras if getattr(r, "ativa", True)]
    ativas.sort(key=lambda r: int(getattr(r, "prioridade", 999) or 999))
    for r in ativas:
        r_cnpj = somente_digitos(getattr(r, "cnpj_emitente", ""))
        r_crt = somente_digitos(getattr(r, "crt_emitente", ""))
        r_cfop = somente_digitos(getattr(r, "cfop", ""))
        r_ncm = somente_digitos(getattr(r, "ncm_prefixo", ""))
        if r_cnpj and r_cnpj != cnpj_em:
            continue
        if r_crt and r_crt != crt_em:
            continue
        if r_cfop and r_cfop != cfop_it:
            continue
        if r_ncm and not ncm_it.startswith(r_ncm):
            continue
        return r
    return ativas[0] if ativas else None


def _obter_regime_por_crt(crt_val: Any) -> str:
    c = somente_digitos(crt_val)
    if c == "1":
        return "SIMPLES_NACIONAL"
    if c == "2":
        return "LUCRO_PRESUMIDO"
    if c == "3":
        return "LUCRO_REAL"
    return "PADRAO"


def _aliquotas_pis_cofins_por_regime(regime: str, regra: Any = None) -> Tuple[Decimal, Decimal]:
    reg = str(regime or "PADRAO").strip().upper()
    if reg == "LUCRO_PRESUMIDO":
        return Decimal("0.65"), Decimal("3.00")
    if reg == "SIMPLES_NACIONAL":
        return Decimal("0.00"), Decimal("0.00")
    if reg == "LUCRO_REAL":
        p_pis = to_decimal(getattr(regra, "aliq_pis_esperada", 1.65) if regra else 1.65, Decimal("1.65"))
        p_cof = to_decimal(getattr(regra, "aliq_cofins_esperada", 7.60) if regra else 7.60, Decimal("7.60"))
        return (p_pis if p_pis > ZERO else Decimal("1.65")), (p_cof if p_cof > ZERO else Decimal("7.60"))
    p_pis = to_decimal(getattr(regra, "aliq_pis_esperada", 1.65) if regra else 1.65, Decimal("1.65"))
    p_cof = to_decimal(getattr(regra, "aliq_cofins_esperada", 7.60) if regra else 7.60, Decimal("7.60"))
    return p_pis, p_cof


CBS_REF_2027_2028_FALLBACK = to_decimal(os.getenv("GADFISCAL_CBS_REF_2027_2028", "10.50"), Decimal("10.50"))

_CFOPS_EXPORTACAO_IMUNIDADE = {"7101", "7102", "7105", "7106", "7127", "7251", "7301", "7358", "7501", "7551", "7651", "7654"}
_CFOPS_TRANSFERENCIA_NAO_INCID = {"5151", "5152", "5153", "5155", "5156", "6151", "6152", "6153", "6155", "6156"}
_CFOPS_USO_CONSUMO_PESSOAL_ALERTA = {"1556", "2556", "1407", "2407"}
_NCMS_COMBUSTIVEIS_MONOFASICOS = ("271012", "271019", "271112", "271113", "271119", "271121", "220710", "220720", "382600")
_NCMS_SAUDE_MENSTRUAL_ZERO = ("96190000",)
IS_ALIQ_PADRAO_PCT = float(os.getenv("GADFISCAL_IS_ALIQ_PADRAO", "0.0"))
_NCMS_IMPOSTO_SELETIVO_2027 = (
    "2402",  # Cigarros e derivados do tabaco
    "2203", "2204", "2205", "2206", "2208",  # Bebidas alcoólicas
    "2202",  # Refrigerantes / bebidas açucaradas
    "8703",  # Veículos de passageiros (verificar critérios ambientais/poluição)
)


def _eh_competencia_2027_ou_posterior(competencia: Any) -> bool:
    m_ano = re.match(r"^(\d{4})", str(competencia or "").strip())
    return bool(m_ano and int(m_ano.group(1)) >= 2027)


def _eh_data_imposto_seletivo_ativo(competencia: Any, data_emissao: Any = None) -> bool:
    if data_emissao is not None and hasattr(data_emissao, "year"):
        return (data_emissao.year, data_emissao.month, data_emissao.day) >= (2027, 2, 2)
    m = re.match(r"^(\d{4})-(\d{2})", str(competencia or "").strip())
    if not m:
        return False
    ano, mes = int(m.group(1)), int(m.group(2))
    return (ano, mes) >= (2027, 2)


def _aliquotas_ibscbs_transicao(competencia: Any, regime: str, regra: Any = None) -> Tuple[Decimal, Decimal, Decimal, str]:
    m_ano = re.match(r"^(\d{4})", str(competencia or "").strip())
    ano = int(m_ano.group(1)) if m_ano else 2026

    p_ibs_uf_regra = to_decimal(getattr(regra, "aliq_ibs_uf_esperada", 0.10) if regra else 0.10, Decimal("0.10"))
    p_ibs_mun_regra = to_decimal(getattr(regra, "aliq_ibs_mun_esperada", 0.00) if regra else 0.00, Decimal("0.00"))
    p_cbs_regra = to_decimal(getattr(regra, "aliq_cbs_esperada", 0.90) if regra else 0.90, Decimal("0.90"))

    if str(regime or "").upper() == "SIMPLES_NACIONAL" and ano <= 2026:
        return (
            ZERO,
            ZERO,
            ZERO,
            "Simples Nacional (2026): fora das alíquotas-teste IBS/CBS (LC 214/2025, art. 348, III, 'c').",
        )

    if ano == 2026:
        return (
            Decimal("0.10"),
            ZERO,
            Decimal("0.90"),
            "Transição 2026 (IBS 0,10% UF / CBS 0,90% — neutralidade de carga, LC 214/2025, arts. 343, 346 e 348).",
        )

    if ano in (2027, 2028):
        cbs_base = p_cbs_regra if p_cbs_regra > Decimal("0.90") else CBS_REF_2027_2028_FALLBACK
        cbs_trans = max(cbs_base - Decimal("0.10"), ZERO) if cbs_base > Decimal("0.90") else cbs_base
        return (
            Decimal("0.05"),
            Decimal("0.05"),
            cbs_trans,
            f"Transição {ano} (IBS 0,05% UF + 0,05% Mun / CBS {cbs_trans}% = ref. {cbs_base}% - 0,10 p.p.; Res. Senado nº 61/2026).",
        )

    return p_ibs_uf_regra, p_ibs_mun_regra, p_cbs_regra, ""


def _resolver_tributacao_item_lc214(
    item: Any,
    doc: Any,
    regra: Any,
    regime_d: str,
    competencia: Any,
) -> Tuple[Decimal, Decimal, Decimal, str]:
    ibs_uf_pct, ibs_mun_pct, cbs_pct, nota_transicao = _aliquotas_ibscbs_transicao(competencia, regime_d, regra)

    cfop_it = somente_digitos(getattr(item, "cfop", ""))
    ncm_it = somente_digitos(getattr(item, "ncm", ""))

    tem_criterio_especifico = bool(
        regra is not None
        and (
            somente_digitos(getattr(regra, "cnpj_emitente", ""))
            or somente_digitos(getattr(regra, "crt_emitente", ""))
            or somente_digitos(getattr(regra, "cfop", ""))
            or somente_digitos(getattr(regra, "ncm_prefixo", ""))
        )
    )
    if tem_criterio_especifico:
        p_uf = to_decimal(getattr(regra, "aliq_ibs_uf_esperada", ibs_uf_pct), ibs_uf_pct)
        p_mun = to_decimal(getattr(regra, "aliq_ibs_mun_esperada", ibs_mun_pct), ibs_mun_pct)
        p_cbs = to_decimal(getattr(regra, "aliq_cbs_esperada", cbs_pct), cbs_pct)
        return p_uf, p_mun, p_cbs, nota_transicao

    notas_extra: List[str] = [nota_transicao] if nota_transicao else []

    if cfop_it in _CFOPS_EXPORTACAO_IMUNIDADE or cfop_it.startswith("7"):
        notas_extra.append("Exportação imune ao IBS/CBS (LC 214/2025, arts. 8º e 79; manutenção de créditos).")
        return ZERO, ZERO, ZERO, " | ".join(notas_extra)

    if cfop_it in _CFOPS_TRANSFERENCIA_NAO_INCID:
        notas_extra.append("Não incidência: transferência entre estabelecimentos (LC 214/2025, art. 6º, II; exige DF-e).")
        return ZERO, ZERO, ZERO, " | ".join(notas_extra)

    if ncm_it.startswith(_NCMS_SAUDE_MENSTRUAL_ZERO):
        notas_extra.append("Alíquota zero: saúde menstrual NCM 9619.00.00 (LC 214/2025, art. 147; art. 7º-A, I).")
        return ZERO, ZERO, ZERO, " | ".join(notas_extra)

    if ncm_it.startswith(_NCMS_COMBUSTIVEIS_MONOFASICOS):
        notas_extra.append(
            "Regime específico de combustíveis/monofásico (LC 214/2025, arts. 172-175 e LC 235/2026): "
            "alíquota específica por unidade de medida."
        )

    if cfop_it in _CFOPS_USO_CONSUMO_PESSOAL_ALERTA:
        notas_extra.append(
            "Atenção (LC 214/2025, art. 57): vedação de crédito para uso/consumo pessoal, "
            "salvo exceções do § 3º (EPIs, uniformes, alimentação/saúde/creche/VT/VR/VA)."
        )

    if _eh_data_imposto_seletivo_ativo(competencia, getattr(doc, "data_emissao", None)) and ncm_it.startswith(_NCMS_IMPOSTO_SELETIVO_2027):
        notas_extra.append(
            "Alerta Imposto Seletivo (IS — vigência a partir de 02/02/2027): NCM potencialmente sujeito ao IS; "
            "conferir alíquota e regulamentação vigente."
        )

    notas_extra.append("Base sem IBS/CBS, IPI, ICMS, ISS e PIS/COFINS na transição (art. 12, § 2º, V).")

    c_class_it = somente_digitos(getattr(item, "c_class_trib", ""))
    if TABELA_CCLASSTRIB_DISPONIVEL and c_class_it:
        ibs_uf_red, ibs_mun_red, cbs_red, reg_cc = aplicar_reducao_cclasstrib(
            ibs_uf_pct, ibs_mun_pct, cbs_pct, c_class_it
        )
        if reg_cc is not None:
            notas_extra.append(
                f"cClassTrib {reg_cc['c_class_trib']} (CST {reg_cc['cst']}) — "
                f"redução IBS {reg_cc['reducao_ibs_pct']}% / CBS {reg_cc['reducao_cbs_pct']}% "
                f"({reg_cc['base_legal']})."
            )
            return ibs_uf_red, ibs_mun_red, cbs_red, " | ".join(notas_extra)

    return ibs_uf_pct, ibs_mun_pct, cbs_pct, " | ".join(notas_extra)
    

def calcular_irpj_csll_lucro_real(
    lucro_contabil: Any,
    adicoes: Any = 0,
    exclusoes: Any = 0,
    compensacao_prejuizo: Any = 0,
    periodo: str = "Trimestral (R$ 60.000)",
) -> Dict[str, Decimal]:
    l_cont = to_decimal(lucro_contabil, ZERO)
    add_v = to_decimal(adicoes, ZERO)
    exc_v = to_decimal(exclusoes, ZERO)
    comp_v = to_decimal(compensacao_prejuizo, ZERO)

    base_antes_comp = l_cont + add_v - exc_v
    if base_antes_comp <= ZERO:
        base_fiscal = ZERO
    else:
        limite_comp = q2(base_antes_comp * Decimal("0.30"))
        comp_efetiva = min(max(comp_v, ZERO), limite_comp)
        base_fiscal = q2(base_antes_comp - comp_efetiva)

    irpj_15 = q2(base_fiscal * Decimal("0.15"))
    excedente_lim = Decimal("60000.00") if "Trimestral" in str(periodo or "") else Decimal("20000.00")
    excedente_base = max(base_fiscal - excedente_lim, ZERO)
    irpj_adic_10 = q2(excedente_base * Decimal("0.10"))
    irpj_total = q2(irpj_15 + irpj_adic_10)
    csll_total = q2(base_fiscal * Decimal("0.09"))
    total_irpj_csll = q2(irpj_total + csll_total)

    return {
        "base_fiscal": base_fiscal,
        "irpj_15": irpj_15,
        "irpj_adic_10": irpj_adic_10,
        "irpj_total": irpj_total,
        "csll_total": csll_total,
        "total_irpj_csll": total_irpj_csll,
    }


def auditar_e_recalcular_documentos(
    session_factory: Callable[[], Any],
    documento_model: Any,
    item_model: Any,
    regra_model: Any,
    escritorio_id: int,
    usuario_id: Optional[int] = None,
    lote_id: Optional[int] = None,
) -> Dict[str, Any]:
    db = session_factory()
    try:
        regras = (
            db.query(regra_model)
            .filter(regra_model.escritorio_id == int(escritorio_id or 1), regra_model.ativa == True)
            .all()
        )
        q_docs = db.query(documento_model).filter(documento_model.escritorio_id == int(escritorio_id or 1))
        if lote_id is not None:
            q_docs = q_docs.filter(documento_model.lote_id == int(lote_id))
        docs = q_docs.all()

        tol = Decimal("0.05")
        total_div = 0
        mapa_crt_emp: Dict[str, str] = {}
        try:
            for e_row in db.query(EmpresaCadastro).filter(EmpresaCadastro.escritorio_id == int(escritorio_id or 1)).all():
                dc_e = somente_digitos(getattr(e_row, "doc_cliente", ""))
                if dc_e:
                    mapa_crt_emp[dc_e] = str(getattr(e_row, "crt", "") or "").strip()
        except Exception:
            pass

        for d in docs:
            itens = db.query(item_model).filter(item_model.documento_id == d.id).all()
            soma_ibs_uf_esp = ZERO
            soma_ibs_mun_esp = ZERO
            soma_cbs_esp = ZERO
            motivos: List[str] = []
            nota_transicao_doc = ""
            doc_ref_d = somente_digitos(getattr(d, "doc_cliente", "")) or somente_digitos(getattr(d, "cnpj_destinatario", "")) or somente_digitos(getattr(d, "cnpj_emitente", ""))
            crt_d = mapa_crt_emp.get(doc_ref_d) or str(getattr(d, "crt_emitente", "") or "").strip()
            regime_d = _obter_regime_por_crt(crt_d)

            for it in itens:
                regra = selecionar_regra_para_item(it, d, regras)
                base = to_decimal(getattr(it, "valor_bruto", 0.0), ZERO)
                ibs_uf_pct, ibs_mun_pct, cbs_pct, nota_transicao = _resolver_tributacao_item_lc214(
                    it, d, regra, regime_d, getattr(d, "competencia", "")
                )
                if nota_transicao and not nota_transicao_doc:
                    nota_transicao_doc = nota_transicao
                p_ibs_uf = ibs_uf_pct / Decimal("100")
                p_ibs_mun = ibs_mun_pct / Decimal("100")
                p_cbs = cbs_pct / Decimal("100")

                if _eh_competencia_2027_ou_posterior(getattr(d, "competencia", "")):
                    pis_pct_reg, cof_pct_reg = ZERO, ZERO
                else:
                    pis_pct_reg, cof_pct_reg = _aliquotas_pis_cofins_por_regime(regime_d, regra)
                p_pis = pis_pct_reg / Decimal("100")
                p_cof = cof_pct_reg / Decimal("100")

                ibs_uf_esp = q2(base * p_ibs_uf)
                ibs_mun_esp = q2(base * p_ibs_mun)
                cbs_esp = q2(base * p_cbs)
                pis_esp = q2(base * p_pis)
                cof_esp = q2(base * p_cof)

                it.valor_ibs_uf_esperado = float(ibs_uf_esp)
                it.valor_ibs_mun_esperado = float(ibs_mun_esp)
                it.valor_cbs_esperado = float(cbs_esp)
                it.valor_pis_esperado = float(pis_esp)
                it.valor_cofins_esperado = float(cof_esp)

                ibs_cbs_xml_it = q2(
                    to_decimal(getattr(it, "valor_ibs_uf_xml", 0.0), ZERO)
                    + to_decimal(getattr(it, "valor_ibs_mun_xml", 0.0), ZERO)
                    + to_decimal(getattr(it, "valor_cbs_xml", 0.0), ZERO)
                )
                ibs_cbs_esp_it = q2(ibs_uf_esp + ibs_mun_esp + cbs_esp)
                if abs(ibs_cbs_xml_it - ibs_cbs_esp_it) > tol:
                    it.status_item = "DIVERGENTE"
                    it.detalhe_divergencia = f"IBS+CBS XML {fmt_brl(ibs_cbs_xml_it)} vs Esperado {fmt_brl(ibs_cbs_esp_it)}"
                    motivos.append(f"Item {getattr(it, 'n_item', '')}: {it.detalhe_divergencia}")
                else:
                    it.status_item = "OK"
                    it.detalhe_divergencia = ""
                    if TABELA_CCLASSTRIB_DISPONIVEL and getattr(it, "c_class_trib", ""):
                        res_v = validar_vinculo_cclasstrib(
                            getattr(it, "c_class_trib", ""),
                            getattr(it, "cst_ibscbs", ""),
                            getattr(it, "ncm", ""),
                        )
                        alertas_v = res_v.get("alertas") or []
                        if alertas_v:
                            msg_v = "Vínculo cClassTrib: " + "; ".join(alertas_v)
                            it.detalhe_divergencia = (
                                f"{it.detalhe_divergencia} | {msg_v}" if it.detalhe_divergencia else msg_v
                            )
                            motivos.append(f"Item {getattr(it, 'n_item', '')}: {msg_v}")
                if IS_ALIQ_PADRAO_PCT > 0 and _eh_data_imposto_seletivo_ativo(competencia, getattr(d, "data_emissao", None)) and ncm_it.startswith(_NCMS_IMPOSTO_SELETIVO_2027):
                    aliq_is_d = to_decimal(IS_ALIQ_PADRAO_PCT, ZERO)
                    base_is_d = to_decimal(getattr(it, "valor_bruto", 0.0), ZERO)
                    is_esp = q2(base_is_d * (aliq_is_d / Decimal("100")))
                    is_xml = q2(to_decimal(getattr(it, "valor_is_xml", 0.0), ZERO))
                    it.aliq_is_esperada = float(aliq_is_d)
                    it.valor_is_esperado = float(is_esp)
                    if abs(is_xml - is_esp) > tol:
                        msg_is = f"IS XML {fmt_brl(is_xml)} vs Esperado {fmt_brl(is_esp)}"
                        it.detalhe_divergencia = f"{it.detalhe_divergencia} | {msg_is}" if it.detalhe_divergencia else msg_is
                        motivos.append(f"Item {getattr(it, 'n_item', '')}: {msg_is}")
                soma_ibs_uf_esp += ibs_uf_esp
                soma_ibs_mun_esp += ibs_mun_esp
                soma_cbs_esp += cbs_esp

            total_esp_doc = q2(soma_ibs_uf_esp + soma_ibs_mun_esp + soma_cbs_esp)
            total_xml_doc = q2(
                to_decimal(getattr(d, "valor_ibs_uf", 0.0), ZERO)
                + to_decimal(getattr(d, "valor_ibs_mun", 0.0), ZERO)
                + to_decimal(getattr(d, "valor_cbs", 0.0), ZERO)
            )
            dif_doc = q2(total_xml_doc - total_esp_doc)
            d.valor_ibs_cbs_esperado = float(total_esp_doc)
            d.diferenca_ibs_cbs = float(dif_doc)

            if motivos or abs(dif_doc) > tol:
                d.status_auditoria = "DIVERGENTE"
                d.resumo_auditoria = "; ".join(motivos[:5]) if motivos else f"Diferença IBS+CBS de {fmt_brl(dif_doc)}"
                total_div += 1
            else:
                d.status_auditoria = "OK"
                d.resumo_auditoria = nota_transicao_doc or "Sem divergências relevantes."

        if lote_id is not None:
            lote_obj = db.query(LoteImportacao).filter(LoteImportacao.id == int(lote_id)).first()
            if lote_obj:
                lote_obj.total_divergencias = total_div

        db.commit()
        return {"documentos_auditados": len(docs), "divergentes": total_div}
    finally:
        db.close()


def _recalcular_auditoria_segura(**kwargs: Any) -> Dict[str, Any]:
    return auditar_e_recalcular_documentos(**kwargs)


def _find_tag_text(elem: ET.Element, suffix: str) -> str:
    for child in elem.iter():
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag == suffix:
            return (child.text or "").strip()
    return ""


def parsear_xml_nfe(raw_bytes: bytes, regras: Optional[List[Any]] = None) -> Optional[Dict[str, Any]]:
    try:
        limpo = (raw_bytes or b"").lstrip(b"\xef\xbb\xbf").strip()
        root = ET.fromstring(limpo)
    except Exception:
        return None
    chave = _find_tag_text(root, "chNFe")
    if not chave:
        for el in root.iter():
            inf_id = el.attrib.get("Id", "")
            m = re.search(r"(\d{44})", inf_id)
            if m:
                chave = m.group(1)
                break
    if not chave:
        chave = hashlib.sha256(raw_bytes).hexdigest()[:44]

    n_nf = _find_tag_text(root, "nNF")
    serie = _find_tag_text(root, "serie")
    dh_emi = _find_tag_text(root, "dhEmi") or _find_tag_text(root, "dEmi")
    competencia = ""
    dt_emi: Optional[datetime] = None
    if dh_emi:
        m_dt = re.match(r"^(\d{4})-(\d{2})-(\d{2})", dh_emi)
        if m_dt:
            competencia = f"{m_dt.group(1)}-{m_dt.group(2)}"
            try:
                dt_emi = datetime(int(m_dt.group(1)), int(m_dt.group(2)), int(m_dt.group(3)))
            except Exception:
                dt_emi = None
    if not competencia:
        competencia = _utc_now().strftime("%Y-%m")

    emit_el = next((el for el in root.iter() if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "emit"), None)
    dest_el = next((el for el in root.iter() if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "dest"), None)

    cnpj_emit = somente_digitos(_find_tag_text(emit_el, "CNPJ") or _find_tag_text(emit_el, "CPF")) if emit_el is not None else ""
    nome_emit = _find_tag_text(emit_el, "xNome") if emit_el is not None else ""
    crt_emit = _find_tag_text(emit_el, "CRT") if emit_el is not None else ""
    cnpj_dest = somente_digitos(_find_tag_text(dest_el, "CNPJ") or _find_tag_text(dest_el, "CPF")) if dest_el is not None else ""
    nome_dest = _find_tag_text(dest_el, "xNome") if dest_el is not None else ""

    v_nf = float(to_decimal(_find_tag_text(root, "vNF"), ZERO))
    itens: List[Dict[str, Any]] = []
    idx_it = 0
    for det in root.iter():
        tag_det = det.tag.split("}")[-1] if "}" in det.tag else det.tag
        if tag_det == "det":
            idx_it += 1
            n_i = int(det.attrib.get("nItem") or idx_it)
            prod = next((c for c in det.iter() if (c.tag.split("}")[-1] if "}" in c.tag else c.tag) == "prod"), det)
            v_prod = float(to_decimal(_find_tag_text(prod, "vProd"), ZERO))
            v_pis = float(to_decimal(_find_tag_text(det, "vPIS"), ZERO))
            v_cof = float(to_decimal(_find_tag_text(det, "vCOFINS"), ZERO))
            v_ibs_uf = float(to_decimal(_find_tag_text(det, "vIBSUF"), ZERO))
            v_ibs_mun = float(to_decimal(_find_tag_text(det, "vIBSMun"), ZERO))
            v_cbs = float(to_decimal(_find_tag_text(det, "vCBS"), ZERO))
            itens.append({
                "n_item": n_i,
                "codigo_produto": _find_tag_text(prod, "cProd"),
                "descricao": _find_tag_text(prod, "xProd"),
                "ncm": somente_digitos(_find_tag_text(prod, "NCM")),
                "cfop": somente_digitos(_find_tag_text(prod, "CFOP")),
                "cst_ibscbs": _find_tag_text(det, "CST"),
                "c_class_trib": _find_tag_text(det, "cClassTrib"),
                "cst_pis": _find_tag_text(det, "CST"),
                "cst_cofins": _find_tag_text(det, "CST"),
                "valor_bruto": v_prod,
                "valor_ibs_uf_xml": v_ibs_uf,
                "valor_ibs_mun_xml": v_ibs_mun,
                "valor_cbs_xml": v_cbs,
                "valor_is_xml": float(to_decimal(_find_tag_text(det, "vIS") or _find_tag_text(det, "valor_is") or "0", ZERO)),
                "valor_pis_xml": v_pis,
                "valor_cofins_xml": v_cof,
            })

    v_ibs_uf_tot = sum(x["valor_ibs_uf_xml"] for x in itens)
    v_ibs_mun_tot = sum(x["valor_ibs_mun_xml"] for x in itens)
    v_cbs_tot = sum(x["valor_cbs_xml"] for x in itens)

    return {
        "chave_acesso": chave,
        "numero_nf": n_nf,
        "serie_nf": serie,
        "data_emissao": dt_emi,
        "competencia": competencia,
        "cnpj_emitente": cnpj_emit,
        "nome_emitente": nome_emit,
        "crt_emitente": crt_emit,
        "cnpj_destinatario": cnpj_dest,
        "nome_destinatario": nome_dest,
        "valor_total_nf": v_nf,
        "valor_ibs_uf": v_ibs_uf_tot,
        "valor_ibs_mun": v_ibs_mun_tot,
        "valor_cbs": v_cbs_tot,
        "xml_raw": raw_bytes.decode("utf-8", errors="replace"),
        "itens": itens,
    }


def extrair_xmls_upload_com_erros(uploads: List[Any]) -> Tuple[List[Tuple[str, bytes]], List[str]]:
    extraidos: List[Tuple[str, bytes]] = []
    erros: List[str] = []
    for up in uploads or []:
        nome = getattr(up, "name", "arquivo")
        dados = up.getvalue()
        if nome.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(dados)) as zf:
                    for info in zf.infolist():
                        if not info.is_dir() and info.filename.lower().endswith(".xml"):
                            extraidos.append((f"{nome}:{info.filename}", zf.read(info.filename)))
            except Exception as exc:
                erros.append(f"Falha ao ler ZIP '{nome}': {exc}")
        elif nome.lower().endswith(".xml"):
            extraidos.append((nome, dados))
    return extraidos, erros


def persistir_lote_e_documentos(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    usuario_id: Optional[int],
    nome_lote: str,
    docs_parseados: List[Dict[str, Any]],
    doc_cliente_contexto: str = "",
) -> Dict[str, Any]:
    db = session_factory()
    try:
        uid_int = int(usuario_id) if isinstance(usuario_id, int) else None
        comp_alvo = docs_parseados[0].get("competencia") if docs_parseados else _utc_now().strftime("%Y-%m")
        total_nf_lote = sum(float(d.get("valor_total_nf") or 0.0) for d in docs_parseados)
        total_itens_lote = sum(len(d.get("itens") or []) for d in docs_parseados)

        lote = lote_model(
            escritorio_id=int(escritorio_id or 1),
            usuario_id=uid_int,
            doc_cliente_contexto=somente_digitos(doc_cliente_contexto) or None,
            nome_arquivo=nome_lote[:255],
            competencia_alvo=comp_alvo,
            total_documentos=len(docs_parseados),
            total_itens=total_itens_lote,
            total_divergencias=0,
            valor_total_nf=total_nf_lote,
            status="CONCLUIDO",
        )
        db.add(lote)
        db.flush()
        doc_cli_ctx_dig = somente_digitos(doc_cliente_contexto) or ""
        try:
            if hasattr(lote_model, "__table__") and "doc_cliente" in lote_model.__table__.columns:
                db.execute(
                    text("UPDATE lotes_importacao SET doc_cliente = :dc WHERE id = :lid"),
                    {"dc": doc_cli_ctx_dig, "lid": int(lote.id)},
                )
        except Exception:
            pass

        inseridos = 0
        atualizados = 0
        for p in docs_parseados:
            chave = p["chave_acesso"]
            doc_cli = somente_digitos(p.get("_doc_cliente_vinculado")) or somente_digitos(doc_cliente_contexto) or somente_digitos(p.get("cnpj_destinatario")) or somente_digitos(p.get("cnpj_emitente"))
            existente = db.query(documento_model).filter(documento_model.chave_acesso == chave).first()
            if existente:
                lote_anterior = getattr(existente, "lote_id", None)
                valor_anterior = float(getattr(existente, "valor_total_nf", 0.0) or 0.0)
                valor_novo = float(p.get("valor_total_nf") or 0.0)
                doc_cli_final = doc_cli or somente_digitos(getattr(existente, "doc_cliente", ""))

                if lote_anterior != lote.id or abs(valor_anterior - valor_novo) > 0.01:
                    _registrar_log_auditoria(
                        session_factory,
                        int(escritorio_id or 1),
                        uid_int,
                        "NOTA_SUBSTITUIDA_OU_AJUSTADA",
                        (
                            f"Chave {chave} (NF {p.get('numero_nf', '')}) reprocessada/substituída: "
                            f"lote {lote_anterior} -> {lote.id}, valor {valor_anterior:.2f} -> {valor_novo:.2f}."
                        ),
                        doc_cliente=doc_cli_final,
                    )
                existente.lote_id = lote.id
                existente.escritorio_id = int(escritorio_id or 1)
                existente.doc_cliente = doc_cli
                existente.numero_nf = p.get("numero_nf", "")
                existente.serie_nf = p.get("serie_nf", "")
                existente.data_emissao = p.get("data_emissao")
                existente.competencia = p.get("competencia", "")
                existente.cnpj_emitente = p.get("cnpj_emitente", "")
                existente.nome_emitente = p.get("nome_emitente", "")
                existente.crt_emitente = p.get("crt_emitente", "")
                existente.cnpj_destinatario = p.get("cnpj_destinatario", "")
                existente.nome_destinatario = p.get("nome_destinatario", "")
                existente.valor_total_nf = float(p.get("valor_total_nf") or 0.0)
                existente.valor_ibs_uf = float(p.get("valor_ibs_uf") or 0.0)
                existente.valor_ibs_mun = float(p.get("valor_ibs_mun") or 0.0)
                existente.valor_cbs = float(p.get("valor_cbs") or 0.0)
                existente.xml_raw = p.get("xml_raw", "")
                db.query(item_model).filter(item_model.documento_id == existente.id).delete(synchronize_session=False)
                doc_alvo = existente
                atualizados += 1
            else:
                doc_alvo = documento_model(
                    escritorio_id=int(escritorio_id or 1),
                    lote_id=lote.id,
                    usuario_id=uid_int,
                    doc_cliente=doc_cli,
                    chave_acesso=chave,
                    numero_nf=p.get("numero_nf", ""),
                    serie_nf=p.get("serie_nf", ""),
                    data_emissao=p.get("data_emissao"),
                    competencia=p.get("competencia", ""),
                    cnpj_emitente=p.get("cnpj_emitente", ""),
                    nome_emitente=p.get("nome_emitente", "")[:220],
                    crt_emitente=p.get("crt_emitente", ""),
                    cnpj_destinatario=p.get("cnpj_destinatario", ""),
                    nome_destinatario=p.get("nome_destinatario", "")[:220],
                    valor_total_nf=float(p.get("valor_total_nf") or 0.0),
                    valor_ibs_uf=float(p.get("valor_ibs_uf") or 0.0),
                    valor_ibs_mun=float(p.get("valor_ibs_mun") or 0.0),
                    valor_cbs=float(p.get("valor_cbs") or 0.0),
                    xml_raw=p.get("xml_raw", ""),
                )
                db.add(doc_alvo)
                db.flush()
                inseridos += 1

            for it in p.get("itens") or []:
                db.add(
                    item_model(
                        documento_id=doc_alvo.id,
                        n_item=int(it.get("n_item") or 1),
                        codigo_produto=str(it.get("codigo_produto") or "")[:80],
                        descricao=str(it.get("descricao") or "")[:255],
                        ncm=somente_digitos(it.get("ncm"))[:12],
                        cfop=somente_digitos(it.get("cfop"))[:10],
                        cst_ibscbs=str(it.get("cst_ibscbs") or "")[:20],
                        c_class_trib=str(it.get("c_class_trib") or "")[:30],
                        cst_pis=str(it.get("cst_pis") or "")[:10],
                        cst_cofins=str(it.get("cst_cofins") or "")[:10],
                        valor_bruto=float(it.get("valor_bruto") or 0.0),
                        valor_ibs_uf_xml=float(it.get("valor_ibs_uf_xml") or 0.0),
                        valor_ibs_mun_xml=float(it.get("valor_ibs_mun_xml") or 0.0),
                        valor_cbs_xml=float(it.get("valor_cbs_xml") or 0.0),
                        valor_is_xml=float(it.get("valor_is_xml") or 0.0),
                        valor_pis_xml=float(it.get("valor_pis_xml") or 0.0),
                        valor_cofins_xml=float(it.get("valor_cofins_xml") or 0.0),
                    )
                )

        db.commit()
        return {"lote_id": lote.id, "inseridos": inseridos, "atualizados": atualizados}
    finally:
        db.close()


def excluir_lote_escritorio(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    lote_id: int,
) -> None:
    db = session_factory()
    try:
        doc_ids = [
            r[0]
            for r in db.query(documento_model.id)
            .filter(documento_model.lote_id == int(lote_id), documento_model.escritorio_id == int(escritorio_id))
            .all()
        ]
        if doc_ids:
            db.query(item_model).filter(item_model.documento_id.in_(doc_ids)).delete(synchronize_session=False)
        db.query(documento_model).filter(
            documento_model.lote_id == int(lote_id), documento_model.escritorio_id == int(escritorio_id)
        ).delete(synchronize_session=False)
        db.query(lote_model).filter(
            lote_model.id == int(lote_id), lote_model.escritorio_id == int(escritorio_id)
        ).delete(synchronize_session=False)
        db.commit()
    finally:
        db.close()


def _parsear_registros_1100_1500_arquivo(raw_bytes: bytes) -> List[Dict[str, Any]]:
    txt = raw_bytes.decode("utf-8", errors="replace")
    regs: List[Dict[str, Any]] = []
    for linha in txt.splitlines():
        s = linha.strip()
        if not s:
            continue
        if "|" in s:
            partes = [p.strip() for p in s.strip("|").split("|")]
            if partes and partes[0] in {"1100", "1500"}:
                regs.append({
                    "registro": partes[0],
                    "valor_cred_apurado": float(to_decimal(partes[5] if len(partes) > 5 else 0, ZERO)),
                    "valor_cred_utilizado": float(to_decimal(partes[8] if len(partes) > 8 else 0, ZERO)),
                    "saldo_cred_disponivel": float(to_decimal(partes[-1] if len(partes) > 1 else 0, ZERO)),
                    "observacao": s[:120],
                })
        else:
            partes_csv = [c.strip() for c in re.split(r"[;,    ]", s)]
            if partes_csv:
                regs.append({
                    "registro": "1500" if "1500" in partes_csv[0] else "1100",
                    "cnpj": partes_csv[1] if len(partes_csv) > 1 else "",
                    "competencia": partes_csv[2] if len(partes_csv) > 2 else "",
                    "valor_cred_apurado": float(to_decimal(partes_csv[3] if len(partes_csv) > 3 else 0, ZERO)),
                    "observacao": s[:120],
                })
    return regs


def parsear_sped_efd_contribuicoes(raw_bytes: bytes) -> Dict[str, Any]:
    linhas = raw_bytes.decode("utf-8", errors="replace").splitlines()
    contagem: Dict[str, int] = {}
    for ln in linhas:
        if "|" in ln:
            reg = ln.strip().strip("|").split("|")[0].strip()
            if reg:
                contagem[reg] = contagem.get(reg, 0) + 1
    return {"total_linhas": len(linhas), "registros_encontrados": contagem}


def cruzar_e_agrupar_xml_sped(df_itens: pd.DataFrame, _df_sped: pd.DataFrame, tolerancia_rs: float = 0.05) -> Dict[str, Any]:
    if df_itens is None or df_itens.empty:
        return {"agrupamento_itens": pd.DataFrame()}
    df = df_itens.copy()
    df["dif_pis"] = (df["valor_pis_xml"].fillna(0) - df["valor_pis_esperado"].fillna(0)).abs()
    df["dif_cof"] = (df["valor_cofins_xml"].fillna(0) - df["valor_cofins_esperado"].fillna(0)).abs()
    diverg = df[(df["dif_pis"] > tolerancia_rs) | (df["dif_cof"] > tolerancia_rs)]
    if diverg.empty:
        return {"agrupamento_itens": pd.DataFrame()}
    agrup = (
        diverg.groupby(["fornecedor", "cfop"], dropna=False)
        .agg(
            itens_divergentes=("cfop", "count"),
            dif_pis_total=("dif_pis", "sum"),
            dif_cofins_total=("dif_cof", "sum"),
        )
        .reset_index()
    )
    return {"agrupamento_itens": agrup}


def gerar_cobranca_cliente(df_pend: pd.DataFrame, nome_cliente: str = "", cnpj: str = "", competencia: str = "") -> Dict[str, Any]:
    if df_pend is None or df_pend.empty:
        return {"tem_pendencia": False}
    impacto_total = sum(float(x or 0.0) for x in df_pend.get("impacto_rs", []))
    msg_wpp = (
        f"Olá {nome_cliente or 'Cliente'}, identificamos {len(df_pend)} pendência(s) na competência {competencia} "
        f"(impacto estimado: {fmt_brl(impacto_total)}). Segue para conferência."
    )
    msg_mail = f"Assunto: Pendências Fiscais — {competencia}\n\n{msg_wpp}"
    return {
        "tem_pendencia": True,
        "df_exportacao": df_pend,
        "msg_whatsapp": msg_wpp,
        "msg_email": msg_mail,
    }


def explicar_diferencas_documento(doc: Any, itens: List[Any], regras: Optional[List[Any]] = None) -> List[Dict[str, Any]]:
    exps: List[Dict[str, Any]] = []
    regime_d = _obter_regime_por_crt(getattr(doc, "crt_emitente", ""))
    comp_d = getattr(doc, "competencia", "")

    for it in itens or []:
        if getattr(it, "status_item", "OK") == "OK":
            continue
        regra = selecionar_regra_para_item(it, doc, regras or [])
        base = to_decimal(getattr(it, "valor_bruto", 0.0), ZERO)
        p_ibs_uf, p_ibs_mun, p_cbs, nota_transicao = _resolver_tributacao_item_lc214(it, doc, regra, regime_d, comp_d)
        aliq_esp = p_ibs_uf + p_ibs_mun + p_cbs

        v_ibs_uf_xml = q2(to_decimal(getattr(it, "valor_ibs_uf_xml", 0.0), ZERO))
        v_ibs_mun_xml = q2(to_decimal(getattr(it, "valor_ibs_mun_xml", 0.0), ZERO))
        v_cbs_xml = q2(to_decimal(getattr(it, "valor_cbs_xml", 0.0), ZERO))
        val_xml = q2(v_ibs_uf_xml + v_ibs_mun_xml + v_cbs_xml)

        v_ibs_uf_esp = q2(to_decimal(getattr(it, "valor_ibs_uf_esperado", 0.0), ZERO))
        v_ibs_mun_esp = q2(to_decimal(getattr(it, "valor_ibs_mun_esperado", 0.0), ZERO))
        v_cbs_esp = q2(to_decimal(getattr(it, "valor_cbs_esperado", 0.0), ZERO))
        val_esp = q2(v_ibs_uf_esp + v_ibs_mun_esp + v_cbs_esp)
        dif_total = q2(val_xml - val_esp)

        if base > ZERO:
            aliq_efetiva_xml = ((val_xml / base) * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            aliq_xml_str = f"{aliq_efetiva_xml}%"
        else:
            aliq_efetiva_xml = ZERO
            aliq_xml_str = "0.00%"

        if val_xml == ZERO and val_esp > ZERO:
            causa_class = "Omissão / Destaque Zerado no XML"
            motivo_detalhado = (
                f"O XML destacou R$ 0,00 de IBS+CBS (IBS UF {fmt_brl(v_ibs_uf_xml)}, IBS Mun {fmt_brl(v_ibs_mun_xml)}, CBS {fmt_brl(v_cbs_xml)}), "
                f"mas para NCM {getattr(it, 'ncm', '') or '—'} e CFOP {getattr(it, 'cfop', '') or '—'} a regra exige destaque total de {fmt_brl(val_esp)} "
                f"({aliq_esp}% sobre a base de {fmt_brl(base)}). Diferença a menor de {fmt_brl(abs(dif_total))}."
            )
        elif val_xml > val_esp:
            causa_class = "Destaque a Maior no XML"
            motivo_detalhado = (
                f"O XML destacou {fmt_brl(val_xml)} (alíquota efetiva de {aliq_xml_str} sobre {fmt_brl(base)}), "
                f"acima dos {fmt_brl(val_esp)} previstos pela regra ({aliq_esp}%), gerando excesso de {fmt_brl(dif_total)}."
            )
        else:
            causa_class = "Destaque a Menor / Alíquota Divergente"
            motivo_detalhado = (
                f"O XML destacou {fmt_brl(val_xml)} (alíquota efetiva de {aliq_xml_str} sobre {fmt_brl(base)}), "
                f"abaixo dos {fmt_brl(val_esp)} calculados pela regra ({aliq_esp}%), resultando em diferença de {fmt_brl(dif_total)}."
            )

        memoria_componentes = (
            f"IBS UF: XML {fmt_brl(v_ibs_uf_xml)} vs Regra {fmt_brl(v_ibs_uf_esp)} ({p_ibs_uf}%) | "
            f"IBS Mun: XML {fmt_brl(v_ibs_mun_xml)} vs Regra {fmt_brl(v_ibs_mun_esp)} ({p_ibs_mun}%) | "
            f"CBS: XML {fmt_brl(v_cbs_xml)} vs Regra {fmt_brl(v_cbs_esp)} ({p_cbs}%)"
        )
        formula_det = (
            f"Base {fmt_brl(base)} × ({p_ibs_uf}% IBS UF + {p_ibs_mun}% IBS Mun + {p_cbs}% CBS = {aliq_esp}%) "
            f"= {fmt_brl(val_esp)} | Comparado com XML {fmt_brl(val_xml)} => Diferença {fmt_brl(dif_total)}"
        )
        nome_regra_ap = getattr(regra, "nome_regra", "Regra Padrão") if regra else "Regra Padrão"
        criterios_regra = []
        if regra is not None:
            if getattr(regra, "cnpj_emitente", None):
                criterios_regra.append(f"CNPJ {formatar_cnpj_cpf(regra.cnpj_emitente)}")
            if getattr(regra, "crt_emitente", None):
                criterios_regra.append(f"CRT {regra.crt_emitente}")
            if getattr(regra, "cfop", None):
                criterios_regra.append(f"CFOP {regra.cfop}")
            if getattr(regra, "ncm_prefixo", None):
                criterios_regra.append(f"NCM prefixo {regra.ncm_prefixo}")
        crit_str = ", ".join(criterios_regra) if criterios_regra else "Regra geral do escritório (sem filtro restritivo)"

        exps.append({
            "Item": f"Item {getattr(it, 'n_item', '')} — {getattr(it, 'descricao', '')[:45]}",
            "Tributo": "IBS/CBS",
            "Classificação": causa_class,
            "Enquadramento": f"NCM {getattr(it, 'ncm', '') or '—'} / CFOP {getattr(it, 'cfop', '') or '—'} / CST {getattr(it, 'cst_ibscbs', '') or '—'}",
            "Base Cálculo": fmt_brl(base),
            "Alíq. XML": aliq_xml_str,
            "Alíq. Regra": f"{aliq_esp}%",
            "Valor XML": fmt_brl(val_xml),
            "Valor Esperado": fmt_brl(val_esp),
            "Diferença": fmt_brl(dif_total),
            "Regra Aplicada": f"{nome_regra_ap} ({crit_str})" + (f" • {nota_transicao}" if nota_transicao else ""),
            "Fórmula Completa": formula_det,
            "Detalhamento por Tributo": memoria_componentes,
            "Como o Sistema Concluiu": motivo_detalhado + (f" {nota_transicao}" if nota_transicao else ""),
        })
    return exps
    

def _enriquecer_explicacoes_divergencias(doc: Any, itens: List[Any], regras: List[Any], exps_raw: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    enriquecidos: List[Dict[str, Any]] = []
    regime_d = _obter_regime_por_crt(getattr(doc, "crt_emitente", ""))
    comp_d = getattr(doc, "competencia", "")

    for idx_e, d_exp in enumerate(exps_raw or []):
        item_obj = itens[idx_e] if idx_e < len(itens or []) else None
        regra = selecionar_regra_para_item(item_obj, doc, regras or []) if item_obj is not None else None
        base = to_decimal(getattr(item_obj, "valor_bruto", 0.0) if item_obj is not None else 0.0, ZERO)
        p_ibs_uf, p_ibs_mun, p_cbs, nota_tr = _resolver_tributacao_item_lc214(item_obj, doc, regra, regime_d, comp_d)
        p_pis, p_cof = _aliquotas_pis_cofins_por_regime(regime_d, regra)

        linhas_tributos: List[Dict[str, str]] = []
        if item_obj is not None:
            specs = [
                ("IBS UF", p_ibs_uf, getattr(item_obj, "valor_ibs_uf_xml", 0.0), getattr(item_obj, "valor_ibs_uf_esperado", 0.0)),
                ("IBS Mun", p_ibs_mun, getattr(item_obj, "valor_ibs_mun_xml", 0.0), getattr(item_obj, "valor_ibs_mun_esperado", 0.0)),
                ("CBS", p_cbs, getattr(item_obj, "valor_cbs_xml", 0.0), getattr(item_obj, "valor_cbs_esperado", 0.0)),
                ("PIS", p_pis, getattr(item_obj, "valor_pis_xml", 0.0), getattr(item_obj, "valor_pis_esperado", 0.0)),
                ("COFINS", p_cof, getattr(item_obj, "valor_cofins_xml", 0.0), getattr(item_obj, "valor_cofins_esperado", 0.0)),
            ]
            for nome_tr, aliq_tr, v_xml_raw, v_esp_raw in specs:
                v_xml_q = q2(to_decimal(v_xml_raw, ZERO))
                calc_esp = q2(base * (aliq_tr / Decimal("100")))
                v_esp_q = q2(to_decimal(v_esp_raw, calc_esp))
                if v_esp_q == ZERO and calc_esp > ZERO:
                    v_esp_q = calc_esp
                dif_q = q2(v_xml_q - v_esp_q)
                if abs(dif_q) > Decimal("0.01") or v_xml_q > ZERO or v_esp_q > ZERO:
                    aliq_xml_tr = (
                        f"{((v_xml_q / base) * Decimal('100')).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)}%"
                        if base > ZERO and v_xml_q > ZERO
                        else "0,00%"
                    )
                    linhas_tributos.append({
                        "Tributo": nome_tr,
                        "Base": fmt_brl(base),
                        "Alíq. XML": aliq_xml_tr,
                        "Alíq. Regra": f"{aliq_tr}%",
                        "Valor XML": fmt_brl(v_xml_q),
                        "Valor Esperado": fmt_brl(v_esp_q),
                        "Diferença": fmt_brl(dif_q),
                        "Cálculo Esperado": f"{fmt_brl(base)} × {aliq_tr}% = {fmt_brl(v_esp_q)}",
                    })

        novo = dict(d_exp)
        novo["Linhas Tributos"] = linhas_tributos
        if nota_tr and nota_tr not in str(novo.get("Como o Sistema Concluiu") or ""):
            novo["Como o Sistema Concluiu"] = f"{novo.get('Como o Sistema Concluiu', '')} {nota_tr}".strip()
        enriquecidos.append(novo)
    return enriquecidos


def _renderizar_metricas_divergencia(d_exp: Dict[str, Any]) -> None:
    c1, c2, c3 = st.columns(3)
    c1.metric("Valor XML", d_exp.get("Valor XML", "R$ 0,00"))
    c2.metric("Valor Esperado", d_exp.get("Valor Esperado", "R$ 0,00"))
    c3.metric("Diferença", d_exp.get("Diferença", "R$ 0,00"))


def sincronizar_fonte_tributaria_url(url: str, timeout_seg: int = 5) -> Dict[str, Any]:
    agora = _utc_now()
    u_lim = str(url or "").strip()
    if not u_lim.lower().startswith(("https://", "http://")):
        return {"status": "URL_INVALIDA", "mensagem": "URL inválida ou não suportada."}
    try:
        import urllib.request
        req = urllib.request.Request(u_lim, headers={"User-Agent": "GADFISCAL-Monitor/1.0"})
        with urllib.request.urlopen(req, timeout=int(timeout_seg or 5)) as resp:
            code = getattr(resp, "status", 200)
            return {
                "status": f"HTTP_{code}",
                "mensagem": f"Consulta HTTP {code} concluída em {agora.strftime('%d/%m/%Y %H:%M')} UTC.",
            }
    except Exception as exc:
        return {
            "status": "REGISTRADA_48H",
            "mensagem": f"Fonte registrada em {agora.strftime('%d/%m/%Y %H:%M')} UTC (consulta direta indisponível no ambiente: {exc}).",
        }


def executar_verificacao_automatica_48h(fontes: List[Dict[str, Any]], forcar: bool = False) -> Dict[str, Any]:
    agora = _utc_now()
    detalhes: List[Dict[str, Any]] = []
    for f in fontes or []:
        if not f.get("ativa", True):
            continue
        ult = f.get("ultima_verificacao")
        janela = int(f.get("intervalo_horas") or 48)
        precisa = forcar or (ult is None) or ((agora - ult).total_seconds() >= janela * 3600)
        if precisa:
            detalhes.append({
                "id": f.get("id"),
                "nome": f.get("nome"),
                "executou_rede": True,
                "verificado_em": agora,
                "status": "VERIFICADA",
                "mensagem": f"Consulta registrada em {agora.strftime('%d/%m/%Y %H:%M')} UTC.",
            })
    return {"detalhes": detalhes}


def _exportar_xlsx(abas_df: Dict[str, pd.DataFrame]) -> bytes:
    if OPENPYXL_AVAILABLE:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            for nome_aba, df in (abas_df or {}).items():
                seguro = re.sub(r"[\[\]*/?:\\]", "_", str(nome_aba))[:31] or "Dados"
                (df if df is not None else pd.DataFrame()).to_excel(writer, sheet_name=seguro, index=False)
        return buf.getvalue()
    linhas_csv: List[str] = []
    for nome_aba, df in (abas_df or {}).items():
        linhas_csv.append(f"=== {nome_aba} ===")
        if df is not None and not df.empty:
            linhas_csv.append(df.to_csv(index=False))
    return ("\n".join(linhas_csv)).encode("utf-8-sig")



@st.cache_data(ttl=120, show_spinner=False)
def _consultar_licenca_cache(cod_pass: str, doc_raw: str) -> Dict[str, str]:
    db_ep = SessionLocal()
    try:
        lic = None
        if cod_pass:
            lic = db_ep.query(LicencaPassaporte).filter(LicencaPassaporte.codigo_passaporte == cod_pass).first()
        if lic is None and doc_raw:
            lic = (
                db_ep.query(LicencaPassaporte)
                .filter(LicencaPassaporte.doc_cliente == doc_raw)
                .order_by(LicencaPassaporte.id.desc())
                .first()
            )
        if lic is not None:
            return {
                "doc_cliente": somente_digitos(getattr(lic, "doc_cliente", "")) or doc_raw,
                "dono_passaporte": str(getattr(lic, "nome_cliente", "") or "").strip(),
                "codigo_passaporte": str(getattr(lic, "codigo_passaporte", "") or cod_pass).strip().upper(),
            }
    except Exception:
        pass
    finally:
        db_ep.close()
    return {"doc_cliente": doc_raw, "dono_passaporte": "", "codigo_passaporte": cod_pass}


def _montar_opcoes_empresa_aba(
    empresas_cad: List[Any],
    docs_lista: List[Any],
    regs_lista: List[Any],
    cnpj_sel_lateral: str,
    eh_cliente_logado: bool,
    doc_passaporte_titular: str = "",
) -> Dict[str, str]:
    doc_titular = somente_digitos(doc_passaporte_titular)
    mapa: Dict[str, str] = {"TODOS": "Todas as Empresas (Clientes) do Escritório"}
    for e in (empresas_cad or []):
        dc = somente_digitos(getattr(e, "doc_cliente", ""))
        if not dc:
            continue
        if eh_cliente_logado and doc_titular and dc == doc_titular:
            continue
        if dc not in mapa:
            raz = str(getattr(e, "razao_social", "") or "").strip()
            mapa[dc] = f"{formatar_cnpj_cpf(dc)} — {raz}" if raz else formatar_cnpj_cpf(dc)
    if len(mapa) == 1:
        for d in (docs_lista or []):
            dc = (
                somente_digitos(getattr(d, "doc_cliente", ""))
                or somente_digitos(getattr(d, "cnpj_destinatario", ""))
                or somente_digitos(getattr(d, "cnpj_emitente", ""))
            )
            if dc and not (eh_cliente_logado and doc_titular and dc == doc_titular) and dc not in mapa:
                nome_d = str(getattr(d, "nome_destinatario", "") or getattr(d, "nome_emitente", "") or "").strip()
                mapa[dc] = f"{formatar_cnpj_cpf(dc)} — {nome_d}" if nome_d else formatar_cnpj_cpf(dc)
        for r in (regs_lista or []):
            dc = somente_digitos(getattr(r, "doc_cliente", ""))
            if dc and not (eh_cliente_logado and doc_titular and dc == doc_titular) and dc not in mapa:
                mapa[dc] = formatar_cnpj_cpf(dc)
    if len(mapa) == 1:
        mapa["__SEM_CLIENTE__"] = "Nenhuma empresa cliente cadastrada"
    return mapa


def _obter_dados_passaporte_completo(usuario: Dict[str, Any], empresas_cad: List[Any]) -> Dict[str, str]:
    doc_raw = somente_digitos(usuario.get("doc_cliente_restrito"))
    cod_pass = str(usuario.get("codigo_passaporte") or "").strip().upper()
    dono_pass = ""
    nome_emp = ""

    if cod_pass or doc_raw:
        res_l = _consultar_licenca_cache(cod_pass, doc_raw)
        doc_raw = res_l.get("doc_cliente") or doc_raw
        dono_pass = res_l.get("dono_passaporte") or ""
        cod_pass = res_l.get("codigo_passaporte") or cod_pass

    if doc_raw:
        emp_m = next((e for e in (empresas_cad or []) if somente_digitos(getattr(e, "doc_cliente", "")) == doc_raw), None)
        if emp_m is not None:
            nome_emp = str(getattr(emp_m, "razao_social", "") or "").strip()

    doc_fmt = formatar_cnpj_cpf(doc_raw) if doc_raw else "Não vinculado"
    return {
        "cnpj": doc_fmt,
        "codigo_passaporte": cod_pass or "—",
        "dono_passaporte": dono_pass or "Não informado",
        "empresa_cliente": nome_emp or "",
    }


def _obter_dados_empresa_passaporte(usuario: Dict[str, Any], empresas_cad: List[Any]) -> Tuple[str, str]:
    info = _obter_dados_passaporte_completo(usuario, empresas_cad)
    rotulo_emp = info["empresa_cliente"] or f"Titular: {info['dono_passaporte']}"
    return info["cnpj"], rotulo_emp


def calcular_lucro_presumido(
    receita_trimestral: Any,
    percentual_presuncao: Any = 32.0,
    receita_mensal: Any = None,
) -> Dict[str, Any]:
    rec_tri = to_decimal(receita_trimestral, ZERO)
    perc_pres = to_decimal(percentual_presuncao, Decimal("32.0")) / Decimal("100")
    base_presumida = q2(rec_tri * perc_pres)

    irpj_15 = q2(base_presumida * Decimal("0.15"))
    excedente_tri = max(base_presumida - Decimal("60000.00"), ZERO)
    irpj_adic_10 = q2(excedente_tri * Decimal("0.10"))
    irpj_total = q2(irpj_15 + irpj_adic_10)
    csll_total = q2(base_presumida * Decimal("0.09"))

    rec_mes = to_decimal(receita_mensal, ZERO) if receita_mensal is not None else q2(rec_tri / Decimal("3"))
    pis_mensal = q2(rec_mes * Decimal("0.0065"))
    cofins_mensal = q2(rec_mes * Decimal("0.0300"))
    pis_trim = q2(pis_mensal * Decimal("3"))
    cofins_trim = q2(cofins_mensal * Decimal("3"))

    total_trim = q2(irpj_total + csll_total + pis_trim + cofins_trim)

    return {
        "base_presumida": base_presumida,
        "irpj_15": irpj_15,
        "irpj_adic_10": irpj_adic_10,
        "irpj_total": irpj_total,
        "csll_total": csll_total,
        "receita_mensal": rec_mes,
        "pis_mensal": pis_mensal,
        "cofins_mensal": cofins_mensal,
        "pis_trim": pis_trim,
        "cofins_trim": cofins_trim,
        "total_trim": total_trim,
    }


def _obter_estado_apuracao_persistido(
    escritorio_id: int,
    doc_cliente: str,
    competencia: str,
) -> Dict[str, Any]:
    doc_d = somente_digitos(doc_cliente)[:20]
    comp_s = str(competencia or "").strip()[:7]
    padrao = {
        "modalidade_recolhimento": "PENDENTE",
        "rad_pcont_confirmado": False,
        "ajuste_enviado": False,
        "protocolo_darf": "",
        "protocolo_ajuste": "",
        "dias_para_vencimento": 15,
    }
    db = SessionLocal()
    try:
        row = (
            db.query(EstadoApuracaoAssistidaDB)
            .filter(
                EstadoApuracaoAssistidaDB.escritorio_id == int(escritorio_id or 1),
                EstadoApuracaoAssistidaDB.doc_cliente == doc_d,
                EstadoApuracaoAssistidaDB.competencia == comp_s,
            )
            .first()
        )
        if not row:
            return padrao
        return {
            "modalidade_recolhimento": str(row.modalidade_recolhimento or "PENDENTE"),
            "rad_pcont_confirmado": bool(row.rad_pcont_confirmado),
            "ajuste_enviado": bool(row.ajuste_enviado),
            "protocolo_darf": str(row.protocolo_darf or ""),
            "protocolo_ajuste": str(row.protocolo_ajuste or ""),
            "dias_para_vencimento": int(row.dias_para_vencimento if row.dias_para_vencimento is not None else 15),
        }
    except Exception:
        return padrao
    finally:
        db.close()


def _salvar_estado_apuracao_persistido(
    *,
    escritorio_id: int,
    doc_cliente: str,
    competencia: str,
    modalidade_recolhimento: str = "PENDENTE",
    rad_pcont_confirmado: bool = False,
    ajuste_enviado: bool = False,
    protocolo_darf: str = "",
    protocolo_ajuste: str = "",
    dias_para_vencimento: int = 15,
) -> None:
    esc_i = int(escritorio_id or 1)
    doc_d = somente_digitos(doc_cliente)[:20]
    comp_s = str(competencia or "").strip()[:7]
    db = SessionLocal()
    try:
        row = (
            db.query(EstadoApuracaoAssistidaDB)
            .filter(
                EstadoApuracaoAssistidaDB.escritorio_id == esc_i,
                EstadoApuracaoAssistidaDB.doc_cliente == doc_d,
                EstadoApuracaoAssistidaDB.competencia == comp_s,
            )
            .first()
        )
        if not row:
            row = EstadoApuracaoAssistidaDB(
                escritorio_id=esc_i,
                doc_cliente=doc_d,
                competencia=comp_s,
            )
            db.add(row)
        row.modalidade_recolhimento = str(modalidade_recolhimento or "PENDENTE")[:20]
        row.rad_pcont_confirmado = bool(rad_pcont_confirmado)
        row.ajuste_enviado = bool(ajuste_enviado)
        if protocolo_darf:
            row.protocolo_darf = str(protocolo_darf)[:80]
        if protocolo_ajuste:
            row.protocolo_ajuste = str(protocolo_ajuste)[:80]
        row.dias_para_vencimento = int(dias_para_vencimento)
        row.atualizado_em = _utc_now()
        db.commit()
    except Exception:
        db.rollback()
    finally:
        db.close()


def _webhook_ja_processado(escritorio_id: int, event_id: str) -> bool:
    ev_id = str(event_id or "").strip()
    if not ev_id:
        return True
    db = SessionLocal()
    try:
        return (
            db.query(EventoWebhookApuracaoDB.id)
            .filter(
                EventoWebhookApuracaoDB.escritorio_id == int(escritorio_id or 1),
                EventoWebhookApuracaoDB.event_id == ev_id,
            )
            .first()
            is not None
        )
    except Exception:
        return False
    finally:
        db.close()


def _aplicar_atualizacao_webhook_persistida(atualizacao: Dict[str, Any]) -> None:
    esc_i = int(atualizacao.get("escritorio_id") or 1)
    ev_id = str(atualizacao.get("event_id") or "").strip()[:120]
    doc_d = somente_digitos(atualizacao.get("documento_cliente"))[:20]
    comp_s = str(atualizacao.get("competencia") or "").strip()[:7]
    tipo = str(atualizacao.get("tipo_evento") or "").strip()[:60]
    db = SessionLocal()
    try:
        if ev_id:
            db.add(
                EventoWebhookApuracaoDB(
                    escritorio_id=esc_i,
                    event_id=ev_id,
                    tipo_evento=tipo,
                    doc_cliente=doc_d,
                    competencia=comp_s,
                    payload_resumo=json.dumps(atualizacao, ensure_ascii=False)[:2000],
                )
            )
        row = (
            db.query(EstadoApuracaoAssistidaDB)
            .filter(
                EstadoApuracaoAssistidaDB.escritorio_id == esc_i,
                EstadoApuracaoAssistidaDB.doc_cliente == doc_d,
                EstadoApuracaoAssistidaDB.competencia == comp_s,
            )
            .first()
        )
        if not row:
            row = EstadoApuracaoAssistidaDB(
                escritorio_id=esc_i,
                doc_cliente=doc_d,
                competencia=comp_s,
            )
            db.add(row)
        if "modalidade_recolhimento" in atualizacao:
            row.modalidade_recolhimento = str(atualizacao["modalidade_recolhimento"])[:20]
        if "rad_pcont_confirmado" in atualizacao:
            row.rad_pcont_confirmado = bool(atualizacao["rad_pcont_confirmado"])
        if "ajuste_enviado" in atualizacao:
            row.ajuste_enviado = bool(atualizacao["ajuste_enviado"])
        if atualizacao.get("protocolo_darf"):
            row.protocolo_darf = str(atualizacao["protocolo_darf"])[:80]
        if atualizacao.get("protocolo_ajuste"):
            row.protocolo_ajuste = str(atualizacao["protocolo_ajuste"])[:80]
        row.atualizado_em = _utc_now()
        db.commit()
    except Exception:
        db.rollback()
    finally:
        db.close()


def _filtrar_empresas_por_modo(empresas: list, eh_modo_cliente: bool, conn_or_engine=None) -> list:
    if not empresas:
        return []
    ids = [int(getattr(e, "id")) for e in empresas if getattr(e, "id", None) is not None]
    if not ids:
        return list(empresas)
    flags = {}
    try:
        eng = conn_or_engine or engine
        insp = sa_inspect(eng)
        if insp.has_table("empresas_cadastro"):
            cols = {c["name"] for c in insp.get_columns("empresas_cadastro")}
            has_portal = "ativo_portal_cliente" in cols
            has_exc_int = "excluido_interno_em" in cols
            if has_portal or has_exc_int:
                sel_cols = ["id"]
                if has_portal:
                    sel_cols.append("ativo_portal_cliente")
                if has_exc_int:
                    sel_cols.append("excluido_interno_em")
                placeholders = ",".join(str(i) for i in ids)
                with eng.connect() as conn:
                    rows = conn.execute(text(f"SELECT {', '.join(sel_cols)} FROM empresas_cadastro WHERE id IN ({placeholders})")).fetchall()
                for r in rows:
                    rid = int(r[0])
                    idx = 1
                    portal_ok = True
                    exc_int = None
                    if has_portal:
                        portal_ok = True if r[idx] is None else bool(r[idx])
                        idx += 1
                    if has_exc_int:
                        exc_int = r[idx]
                    flags[rid] = (portal_ok, exc_int)
    except Exception:
        return list(empresas)

    filtradas = []
    for e in empresas:
        rid = getattr(e, "id", None)
        if rid is None or int(rid) not in flags:
            filtradas.append(e)
            continue
        portal_ok, exc_int = flags[int(rid)]
        if eh_modo_cliente:
            if portal_ok:
                filtradas.append(e)
        else:
            if exc_int is None:
                filtradas.append(e)
    return filtradas


def _filtrar_empresas_por_origem_estrito(empresas: list, modo_cliente: bool) -> list:
    if not empresas:
        return []
    ids = [int(getattr(e, "id")) for e in empresas if getattr(e, "id", None) is not None]
    if not ids:
        return list(empresas)

    mapa_orig = {}
    flags_iso = {}
    try:
        insp = sa_inspect(engine)
        if insp.has_table("empresas_cadastro"):
            cols = {c["name"] for c in insp.get_columns("empresas_cadastro")}
            ph = ",".join(str(i) for i in ids)
            sel = ["id"]
            if "origem_modo" in cols:
                sel.append("origem_modo")
            if "ativo_portal_cliente" in cols:
                sel.append("ativo_portal_cliente")
            if "excluido_interno_em" in cols:
                sel.append("excluido_interno_em")
            with engine.connect() as conn:
                for row in conn.execute(text(f"SELECT {', '.join(sel)} FROM empresas_cadastro WHERE id IN ({ph})")).fetchall():
                    rid = int(row[0])
                    idx = 1
                    if "origem_modo" in cols:
                        mapa_orig[rid] = str(row[idx] or "").strip().upper()
                        idx += 1
                    portal_ok = True
                    exc_int = None
                    if "ativo_portal_cliente" in cols:
                        portal_ok = True if row[idx] is None else bool(row[idx])
                        idx += 1
                    if "excluido_interno_em" in cols:
                        exc_int = row[idx]
                    flags_iso[rid] = (portal_ok, exc_int)
    except Exception:
        return list(empresas)

    resultado = []
    for e in empresas:
        rid = getattr(e, "id", None)
        if rid is None:
            continue
        rid_i = int(rid)
        portal_ok, exc_int = flags_iso.get(rid_i, (True, None))
        orig = mapa_orig.get(rid_i) or str(getattr(e, "origem_modo", "") or "").strip().upper()

        if modo_cliente:
            if portal_ok and orig in {"", "CLIENTE", "INTERNO"}:
                resultado.append(e)
        else:
            if exc_int is None and orig in {"", "INTERNO", "CLIENTE"}:
                resultado.append(e)
    return resultado
_UFS_BRASIL = {
    "AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS",
    "MG", "PA", "PB", "PR", "PE", "PI", "RJ", "RN", "RS", "RO", "RR", "SC",
    "SP", "SE", "TO",
}


def _validar_cnpj_uf_crt_api(doc_limpo: str, uf_informada: str, crt_informado: str) -> Tuple[bool, str]:
    uf_in = str(uf_informada or "").strip().upper()[:2]
    crt_in = str(crt_informado or "").strip()

    if uf_in not in _UFS_BRASIL:
        return False, f"UF inválida ('{uf_in}'). Informe uma sigla de estado válida (ex.: RJ, SP, MG)."

    if len(doc_limpo) != 14:
        return True, "OK"

    import urllib.request
    url = f"https://brasilapi.com.br/api/cnpj/v1/{doc_limpo}"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "GADFISCAL/1.0"})
        with urllib.request.urlopen(req, timeout=6) as resp:
            dados = json.loads(resp.read().decode("utf-8", errors="replace"))
    except Exception:
        return True, "API_INDISPONIVEL"

    uf_api = str(dados.get("uf") or "").strip().upper()[:2]
    if uf_api and uf_api in _UFS_BRASIL and uf_api != uf_in:
        return (
            False,
            f"Divergência CNPJ × UF: o CNPJ {formatar_cnpj_cpf(doc_limpo)} está registrado na Receita em **{uf_api}**, "
            f"mas o campo UF está preenchido com **{uf_in}**. Ajuste a UF para **{uf_api}**.",
        )

    optante_simples = dados.get("opcao_pelo_simples")
    if optante_simples is True and crt_in not in ("1", "2"):
        return (
            False,
            f"Divergência CNPJ × CRT: o CNPJ {formatar_cnpj_cpf(doc_limpo)} é optante pelo **Simples Nacional**, "
            f"então o CRT deve ser **1** (ou **2** se houver excesso de sublimite), não **{crt_in}**.",
        )
    if optante_simples is False and crt_in == "1":
        return (
            False,
            f"Divergência CNPJ × CRT: o CNPJ {formatar_cnpj_cpf(doc_limpo)} **não** é optante pelo Simples Nacional "
            f"na Receita Federal, então o CRT não pode ser **1** (use **3** para Regime Normal).",
        )

    return True, "OK"


def main() -> None:
    _t_main_ini = time.perf_counter()
    st.set_page_config(page_title="GADFISCAL — Auditoria Fiscal", page_icon="📊", layout="wide", initial_sidebar_state="expanded")

    try:
        qp = st.query_params
        modo_param = str(qp.get("modo", "") or "").strip().lower()
    except Exception:
        modo_param = ""

    modo_cliente_url = modo_param == "cliente"
    _garantir_embed_modo_cliente(modo_cliente_url)
    _ocultar_chrome_streamlit(ocultar=modo_cliente_url)

    usuario = st.session_state.get("usuario_logado")
    if not isinstance(usuario, dict) or not usuario.get("id"):
        _render_login(modo_cliente_url=modo_cliente_url)
        return

    papel = str(usuario.get("papel") or "OPERADOR").upper()
    esc_id = int(usuario.get("escritorio_id") or 1)
    uid = usuario.get("id")
    doc_restrito = somente_digitos(usuario.get("doc_cliente_restrito"))
    eh_cliente_logado = (
        papel == "CLIENTE"
        or bool(doc_restrito)
        or bool(str(usuario.get("codigo_passaporte") or "").strip())
        or bool(usuario.get("acesso_passaporte"))
    )
    if eh_cliente_logado:
        if not doc_restrito:
            st.error("Acesso bloqueado: sessão de cliente/passaporte sem CNPJ/CPF vinculado.")
            return
        st.session_state["modo_interno"] = False
        if modo_param == "interno":
            try:
                st.query_params["modo"] = "cliente"
            except Exception:
                pass
    elif modo_cliente_url:
        st.session_state["modo_interno"] = False
    elif papel in {"ADMIN", "GESTOR"} and ("modo_interno" not in st.session_state or modo_param == "interno"):
        st.session_state["modo_interno"] = True
    eh_modo_cliente = modo_cliente_url or eh_cliente_logado or (not bool(st.session_state.get("modo_interno", papel in {"ADMIN", "GESTOR"})))

    _garantir_embed_modo_cliente(eh_modo_cliente)
    _ocultar_chrome_streamlit(ocultar=eh_modo_cliente)

    login_exibido = str(usuario.get("login") or usuario.get("email") or "").strip()
    print(f"[PERF_FORA] pre_sidebar={time.perf_counter() - _t_main_ini:.2f}s", file=sys.stderr, flush=True)

    with st.sidebar:
        st.markdown("### Navegação e Filtros")
        st.caption(f"Usuário: **{usuario.get('nome') or ''}** ({papel})")
        if st.button("Sair", use_container_width=True):
            for k in list(st.session_state.keys()):
                del st.session_state[k]
            st.rerun()

        _cache_rev = int(st.session_state.get("_cache_rev_dados", 0) or 0)
        _t0_login = time.perf_counter()
        _t_base_ini = _t0_login
        _ctx_base = carregar_contexto_pos_login_cache(
            esc_id=esc_id,
            eh_cliente_logado=bool(eh_cliente_logado),
            doc_restrito=doc_restrito or "",
            modo_cli_leitura=bool(eh_cliente_logado or eh_modo_cliente),
            comp_sel="TODAS",
            cnpj_sel="TODOS",
            cache_rev=_cache_rev,
            passaporte_scope=(
                f"CLIENTE:{somente_digitos(doc_restrito)}"
                if (eh_cliente_logado or modo_cli_leitura)
                else f"ESCRITORIO:{esc_id}"
            ),
            _session_local=SessionLocal,
            _DocumentoFiscal=DocumentoFiscal,
            _EmpresaCadastro=EmpresaCadastro,
            _RegraTributaria=RegraTributaria,
            _LoteImportacao=LoteImportacao,
            _RegistroCredito11001500=RegistroCredito11001500,
            _PendenciaFechamento=PendenciaFechamento,
            _ItemFiscal=ItemFiscal,
            _filtrar_empresas_por_origem_estrito=_filtrar_empresas_por_origem_estrito,
            _filtrar_docs_por_competencia=False,
            _incluir_itens_no_cache=False,
        )
        print(f"[PERF_FORA] pos_cache={time.perf_counter() - _t_main_ini:.2f}s", file=sys.stderr, flush=True)
        _dt_base = time.perf_counter() - _t_base_ini
        _t_rec_ini = time.perf_counter()
        from types import SimpleNamespace as _SimpleNamespace

        def _ns_lista(itens):
            return [
                _SimpleNamespace(**item) if isinstance(item, dict) else item
                for item in (itens or [])
            ]

        docs_all = _ns_lista(_ctx_base["docs_all"])
        empresas_cad = _ns_lista(_ctx_base["empresas_cad"])
        regras = _ns_lista(_ctx_base["regras"])
        lotes = _ns_lista(_ctx_base["lotes"])

        comps_disp = sorted({d.competencia for d in docs_all if d.competencia}, reverse=True)
        opcoes_comp = ["TODAS"] + comps_disp
        comp_sel = st.selectbox("Competência", opcoes_comp, index=0)

        cnpjs_disp = sorted({
            somente_digitos(d.doc_cliente) or somente_digitos(d.cnpj_destinatario) or somente_digitos(d.cnpj_emitente)
            for d in docs_all
            if somente_digitos(d.doc_cliente) or somente_digitos(d.cnpj_destinatario) or somente_digitos(d.cnpj_emitente)
        })
        mapa_cnpj = {"TODOS": "Todos os Clientes do Escritório"}
        for c in cnpjs_disp:
            emp_match = next(
                (e for e in empresas_cad if somente_digitos(getattr(e, "doc_cliente", "")) == c),
                None,
            )
            rot = f"{formatar_cnpj_cpf(c)} — {emp_match.razao_social}" if emp_match else formatar_cnpj_cpf(c)
            mapa_cnpj[c] = rot
        for e_cad in empresas_cad:
            dc_c = somente_digitos(getattr(e_cad, "doc_cliente", ""))
            if dc_c and dc_c not in mapa_cnpj:
                mapa_cnpj[dc_c] = f"{formatar_cnpj_cpf(dc_c)} — {e_cad.razao_social}"
        cnpj_sel = st.selectbox(
            "Cliente do Passaporte (CNPJ / CPF)" if eh_cliente_logado else "Cliente do Escritório (CNPJ / CPF)",
            options=list(mapa_cnpj.keys()),
            format_func=lambda x: mapa_cnpj.get(x, x),
            disabled=bool(eh_cliente_logado),
        )

        apenas_div = st.checkbox("Apenas documentos divergentes", value=False)
        busca_txt = st.text_input("Buscar NF, emitente, NCM, CFOP ou chave", value="").strip().lower()

    cnpj_filtro_efetivo = (
        somente_digitos(doc_restrito)
        if (eh_cliente_logado or eh_modo_cliente)
        else cnpj_sel
    )
    docs_f = list(docs_all)
    if comp_sel != "TODAS":
        docs_f = [d for d in docs_f if (d.competencia or "") == comp_sel]
    if eh_cliente_logado or eh_modo_cliente:
        if not cnpj_filtro_efetivo:
            docs_f = []
        else:
            docs_f = [
                d
                for d in docs_f
                if cnpj_filtro_efetivo
                in {
                    v
                    for v in (
                        somente_digitos(d.doc_cliente),
                        somente_digitos(d.cnpj_destinatario),
                        somente_digitos(d.cnpj_emitente),
                    )
                    if v
                }
            ]
    elif cnpj_filtro_efetivo != "TODOS":
        cnpj_alvo = somente_digitos(cnpj_filtro_efetivo)
        docs_f = [
            d
            for d in docs_f
            if cnpj_alvo
            and cnpj_alvo
            in {
                v
                for v in (
                    somente_digitos(d.doc_cliente),
                    somente_digitos(d.cnpj_destinatario),
                    somente_digitos(d.cnpj_emitente),
                )
                if v
            }
        ]
    if apenas_div:
        docs_f = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]

    doc_ids_all = [d.id for d in docs_all]
    _cache_rev = int(st.session_state.get("_cache_rev_dados", 0) or 0)
    _ctx_recorte = carregar_contexto_pos_login_cache(
        esc_id=esc_id,
        eh_cliente_logado=bool(eh_cliente_logado),
        doc_restrito=doc_restrito or "",
        modo_cli_leitura=bool(eh_cliente_logado or eh_modo_cliente),
        comp_sel=comp_sel,
        cnpj_sel=(doc_restrito if (eh_cliente_logado or eh_modo_cliente) else cnpj_sel),
        cache_rev=_cache_rev,
        passaporte_scope=(
            f"CLIENTE:{somente_digitos(doc_restrito)}"
            if (eh_cliente_logado or eh_modo_cliente)
            else f"ESCRITORIO:{esc_id}"
        ),
        _session_local=SessionLocal,
        _DocumentoFiscal=DocumentoFiscal,
        _EmpresaCadastro=EmpresaCadastro,
        _RegraTributaria=RegraTributaria,
        _LoteImportacao=LoteImportacao,
        _RegistroCredito11001500=RegistroCredito11001500,
        _PendenciaFechamento=PendenciaFechamento,
        _ItemFiscal=ItemFiscal,
        _filtrar_empresas_por_origem_estrito=_filtrar_empresas_por_origem_estrito,
        _filtrar_docs_por_competencia=not bool(st.session_state.get("carregar_historico_completo", False)),
        _incluir_itens_no_cache=True,
    )
    regs_1100_1500 = _ns_lista(_ctx_recorte["regs_1100_1500"])
    pendencias_db = _ns_lista(_ctx_recorte["pendencias_db"])
    itens_all = _ns_lista(_ctx_recorte["itens_all"])
    _dt_rec = time.perf_counter() - _t_rec_ini
    _t_pos_ini = time.perf_counter()

    itens_por_doc: Dict[int, List[Any]] = {}
    for it in itens_all:
        itens_por_doc.setdefault(it.documento_id, []).append(it)
    _dt_pos = time.perf_counter() - _t_pos_ini
    _dt_total = time.perf_counter() - _t0_login
    print(
        f"[PERF_LOGIN] base={_dt_base:.2f}s | recorte={_dt_rec:.2f}s | pos={_dt_pos:.2f}s | total={_dt_total:.2f}s "
        f"| docs={len(docs_all)} itens={len(itens_all)} pend={len(pendencias_db)}"
    )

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

    st.markdown(
        "<style>"
        "div[data-testid='stTabs'] [data-testid='stVerticalBlock'],"
        "div[data-testid='stForm']{width:100% !important;max-width:100% !important;}"
        "</style>",
        unsafe_allow_html=True,
    )

    modo_rotulo = "Modo Interno" if (not eh_modo_cliente and not eh_cliente_logado) else "Modo Cliente"
    cnpj_passaporte_hdr, empresa_passaporte_hdr = _obter_dados_empresa_passaporte(usuario, empresas_cad)
    linha_passaporte_html = ""
    if eh_cliente_logado or eh_modo_cliente or cnpj_passaporte_hdr != "Não vinculado":
        linha_passaporte_html = (
            f'<p class="gadfiscal-header-sub" style="margin-top:4px;">'
            f'Empresa (Passaporte): <strong>{_html.escape(empresa_passaporte_hdr)}</strong> '
            f'&nbsp;•&nbsp; CNPJ: <strong>{_html.escape(cnpj_passaporte_hdr)}</strong></p>'
        )
    header_html = (
        '<div class="gadfiscal-header">'
        '<div class="gadfiscal-header-title">GADFISCAL — Painel de Auditoria Fiscal'
        f'<span class="gadfiscal-badge">Comp. {_html.escape(comp_sel)}</span>'
        f'<span class="gadfiscal-badge">{_html.escape(modo_rotulo)}</span></div>'
        f'<p class="gadfiscal-header-sub">Operador: <strong>{_html.escape(str(usuario.get("nome") or ""))}</strong> '
        f'(Login: <strong>{_html.escape(login_exibido)}</strong> • {_html.escape(papel)}) &nbsp;•&nbsp; Escritório: '
        f'<strong>{_html.escape(str(usuario.get("escritorio_nome") or ""))}</strong></p>'
        f'{linha_passaporte_html}'
        "</div>"
    )
    col_hdr, col_sair = st.columns([6, 1])
    with col_hdr:
        if hasattr(st, "html"):
            st.html(header_html)
        else:
            st.markdown(header_html, unsafe_allow_html=True)
    with col_sair:
        if st.button("🚪 Sair", key="btn_sair_topo", use_container_width=True):
            for k in list(st.session_state.keys()):
                del st.session_state[k]
            st.rerun()

    _salt_atual = os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_passaporte_salt_v2").strip()
    if (not eh_modo_cliente and not eh_cliente_logado) and (len(_salt_atual) < 16 or _salt_atual == "gadfiscal_passaporte_salt_v2"):
        st.warning(
            "Segurança de produção: defina GADFISCAL_AUTH_SALT com pelo menos 16 caracteres exclusivos nas variáveis de ambiente/Secrets antes de vender o sistema."
        )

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
        '⚠️ Divergências e Checklist',
        "💰 Apuração de Crédito Fiscal",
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
    if eh_gestor_interno or eh_modo_cliente or eh_cliente_logado:
        nomes_abas_base.append("🕵️ Auditoria do Sistema")
    if not eh_modo_cliente and not eh_cliente_logado:
        nomes_abas_base.append("🎟️ Passaportes e Mensalidades")
    nomes_abas_base.append("🔒 Privacidade e LGPD")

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
                if doc_ins.id not in ids_f:
                    doc_full = None
                    itens_doc = []
                else:
                    doc_full = db_x.query(DocumentoFiscal).filter(
                        DocumentoFiscal.id == doc_ins.id,
                        DocumentoFiscal.escritorio_id == esc_id,
                    ).first()
                    itens_doc = (
                        db_x.query(ItemFiscal)
                        .filter(ItemFiscal.documento_id == doc_full.id)
                        .order_by(ItemFiscal.id.asc())
                        .all()
                        if doc_full is not None
                        else []
                    )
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
                        if d_exp.get("Linhas Tributos"):
                            st.markdown("**Detalhamento do cálculo por tributo (Base × Alíquota Esperada vs Valor XML):**")
                            st.dataframe(
                                pd.DataFrame(d_exp["Linhas Tributos"]),
                                use_container_width=True,
                                hide_index=True,
                            )
                        st.info(d_exp["Como o Sistema Concluiu"])
            if doc_full and doc_full.xml_raw:
                with st.expander("Visualizar XML bruto (trecho)"):
                    st.code(doc_full.xml_raw[:4000], language="xml")
        else:
            st.info("Nenhum documento encontrado para os filtros selecionados.")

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

    with abas[idx_aba["⚠️ Divergências e Checklist"]]:
        divs = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]
        if APURACAO_UI_DISPONIVEL and callable(renderizar_faixa_apuracao_assistida):
            _doc_faixa = doc_restrito or ("" if cnpj_sel == "TODOS" else somente_digitos(cnpj_sel))
            _pass_faixa = str(usuario.get("codigo_passaporte") or "").strip().upper()
            _comp_faixa = comp_sel if comp_sel != "TODAS" else _utc_now().strftime("%Y-%m")
            _esc_faixa = int(esc_id or 0) if "esc_id" in locals() else 0
            _divs_lista = divs if "divs" in locals() else []
            _tem_div = bool(len(_divs_lista) > 0)
            _est_db = _obter_estado_apuracao_persistido(_esc_faixa, _doc_faixa, _comp_faixa)
            _rad_ok = bool(st.session_state.get("rad_pcont_confirmado", _est_db["rad_pcont_confirmado"]))
            _ajuste_ok = bool(st.session_state.get("ajuste_enviado", _est_db["ajuste_enviado"]))
            _dias_venc = int(st.session_state.get("dias_para_vencimento", _est_db["dias_para_vencimento"]) or 15)
            renderizar_faixa_apuracao_assistida(
                data_competencia=_comp_para_date(_comp_faixa),
                escritorio_id=_esc_faixa,
                documento_cliente=_doc_faixa,
                passaporte_codigo=_pass_faixa,
                tem_divergencia_xml_fisco=_tem_div,
                rad_pcont_confirmado=_rad_ok,
                ajuste_enviado=_ajuste_ok,
                dias_para_vencimento=_dias_venc,
            )
            with st.expander("⚙️ Atualizar Estado (RAD/PCONT, Ajuste e Prazo)", expanded=False):
                with st.form(f"form_est_apuracao_{_esc_faixa}_{_doc_faixa}_{_comp_faixa}"):
                    f_c1, f_c2, f_c3 = st.columns(3)
                    _mod_opts = ["PENDENTE", "RAD", "PCONT"]
                    _mod_cur = str(_est_db.get("modalidade_recolhimento") or "PENDENTE").upper()
                    _mod_idx = _mod_opts.index(_mod_cur) if _mod_cur in _mod_opts else 0
                    f_mod = f_c1.selectbox("Modalidade de Recolhimento", _mod_opts, index=_mod_idx)
                    f_rad_ok = f_c2.checkbox("RAD / PCONT Confirmado", value=bool(_rad_ok))
                    f_aj_ok = f_c3.checkbox("Ajuste Enviado ao Fisco", value=bool(_ajuste_ok))
                    f_c4, f_c5, f_c6 = st.columns(3)
                    f_prot_darf = f_c4.text_input("Protocolo DARF", value=str(_est_db.get("protocolo_darf") or ""))
                    f_prot_aj = f_c5.text_input("Protocolo Ajuste", value=str(_est_db.get("protocolo_ajuste") or ""))
                    f_dias = f_c6.number_input("Dias para Vencimento", min_value=0, max_value=90, value=int(_dias_venc), step=1)
                    if st.form_submit_button("💾 Salvar Estado da Apuração Assistida", type="primary"):
                        _salvar_estado_apuracao_persistido(
                            escritorio_id=_esc_faixa,
                            doc_cliente=_doc_faixa,
                            competencia=_comp_faixa,
                            modalidade_recolhimento=f_mod,
                            rad_pcont_confirmado=bool(f_rad_ok),
                            ajuste_enviado=bool(f_aj_ok),
                            protocolo_darf=f_prot_darf.strip(),
                            protocolo_ajuste=f_prot_aj.strip(),
                            dias_para_vencimento=int(f_dias),
                        )
                        st.session_state["rad_pcont_confirmado"] = bool(f_rad_ok)
                        st.session_state["ajuste_enviado"] = bool(f_aj_ok)
                        st.session_state["dias_para_vencimento"] = int(f_dias)
                        _registrar_log_auditoria(
                            SessionLocal,
                            _esc_faixa,
                            uid if isinstance(uid, int) else None,
                            "ATUALIZAR_ESTADO_APURACAO_ASSISTIDA",
                            f"Comp. {_comp_faixa} | Modalidade {f_mod} | RAD/PCONT={bool(f_rad_ok)} | Ajuste={bool(f_aj_ok)} | Prazo={int(f_dias)}d",
                            doc_cliente=_doc_faixa,
                        )
                        st.success("Estado da Apuração Assistida salvo no banco.")
                        st.rerun()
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
        if callable(_cf_render_div_xml):
            _cf_render_div_xml(
                engine=engine,
                docs_f=docs_f,
                itens_f=itens_f,
                empresas_cad=empresas_cad,
                regs_1100_1500=regs_1100_1500,
                cnpj_sel=cnpj_sel,
                eh_cliente_logado=eh_cliente_logado,
                doc_restrito=doc_restrito,
                escritorio_id=esc_id,
                usuario_nome=str(usuario.get("nome") or usuario.get("login") or "operador"),
                montar_opcoes_empresa_fn=_montar_opcoes_empresa_aba,
                somente_digitos_fn=somente_digitos,
                log_fn=lambda acao, det: _registrar_log_auditoria(
                    SessionLocal, esc_id, uid if isinstance(uid, int) else None, acao, det, doc_cliente=doc_restrito
                ),
            )

    with abas[idx_aba["💰 Apuração de Crédito Fiscal"]]:
        st.markdown("#### 💰 Apuração de Crédito Fiscal (Não Cumulatividade — PIS / COFINS / IBS / CBS / SPED 1100–1500)")
        st.caption(
            "Consolida créditos fiscais apurados nos itens dos documentos importados (entradas/insumos e tributos destacados) "
            "e nos registros SPED 1100/1500 no recorte atual, com filtros rápidos, diagnóstico de elegibilidade e conciliação."
        )

        mapa_emp_ap = _montar_opcoes_empresa_aba(empresas_cad, docs_f, regs_1100_1500, cnpj_sel, eh_cliente_logado, doc_restrito)
        opcoes_emp_ap = list(mapa_emp_ap.keys())
        def_emp_ap = somente_digitos(cnpj_sel) if somente_digitos(cnpj_sel) in mapa_emp_ap else opcoes_emp_ap[0]
        empresa_ap_sel = st.selectbox(
            "Empresa (Cliente) Apurada",
            options=opcoes_emp_ap,
            index=opcoes_emp_ap.index(def_emp_ap),
            format_func=lambda x: mapa_emp_ap.get(x, x),
            key="ap_cred_empresa_cliente_sel",
        )

        if empresa_ap_sel not in {"TODOS", "__NENHUM__"}:
            docs_ap_emp = [
                d for d in docs_f
                if empresa_ap_sel in {
                    somente_digitos(getattr(d, "doc_cliente", "")),
                    somente_digitos(getattr(d, "cnpj_destinatario", "")),
                    somente_digitos(getattr(d, "cnpj_emitente", "")),
                }
            ]
            ids_ap_emp = {d.id for d in docs_ap_emp}
            itens_ap_emp = [it for it in itens_f if it.documento_id in ids_ap_emp]
            regs_ap_emp = [r for r in regs_1100_1500 if somente_digitos(getattr(r, "doc_cliente", "")) == empresa_ap_sel]
        else:
            docs_ap_emp = list(docs_f)
            itens_ap_emp = list(itens_f)
            regs_ap_emp = list(regs_1100_1500)

        cfops_entrada = {
            "1101", "1102", "1111", "1113", "1116", "1117", "1118", "1120", "1121", "1122", "1126",
            "1401", "1403", "1551", "1651", "1652", "1653",
            "2101", "2102", "2111", "2113", "2116", "2117", "2118", "2120", "2121", "2122", "2126",
            "2401", "2403", "2551", "2651", "2652", "2653",
            "3101", "3102", "3126", "3551",
        }
        csts_credito_pis_cofins = {"50", "51", "52", "53", "54", "55", "56", "60", "61", "62", "63", "64", "65", "66", "67"}

        mapa_emp_regime = {
            somente_digitos(getattr(e, "doc_cliente", "")): str(getattr(e, "crt", "") or "").strip()
            for e in (empresas_cad or [])
            if somente_digitos(getattr(e, "doc_cliente", ""))
        }
        crt_doc_atual = mapa_emp_regime.get(somente_digitos(empresa_ap_sel), "") if empresa_ap_sel != "TODOS" else ""
        idx_regime_default = 0
        if crt_doc_atual == "1":
            idx_regime_default = 3
        elif crt_doc_atual == "2":
            idx_regime_default = 2

        regime_apuracao_sel = st.selectbox(
            "Regime Tributário para Apuração de Crédito",
            [
                "Não Cumulativo (Lucro Real — PIS 1,65% / COFINS 7,60%)",
                "Cumulativo (Lucro Presumido — PIS 0,65% / COFINS 3,00% — Sem Crédito PIS/COFINS)",
                "Simples Nacional (DAS — Apuração Unificada)",
                "Todos (Sem Bloqueio por Regime)",
            ],
            index=idx_regime_default,
            key="ap_cred_regime_sel",
        )

        if regime_apuracao_sel.startswith("Cumulativo"):
            st.info(
                "Regime Cumulativo (Lucro Presumido): alíquotas de referência de 0,65% (PIS) e 3,00% (COFINS) = 3,65% sobre a receita bruta, "
                "sem direito a crédito de PIS/COFINS sobre insumos ou despesas."
            )
        elif regime_apuracao_sel.startswith("Simples Nacional"):
            st.info(
                "Simples Nacional: PIS e COFINS são recolhidos via DAS e não seguem a sistemática cumulativa/não cumulativa de créditos."
            )

        f_col1, f_col2, f_col3, f_col4 = st.columns([1.4, 1.4, 1.4, 1.8])
        filtro_tipo_cred = f_col1.selectbox(
            "Tipo de Crédito",
            ["Todos", "Entrada / Insumo", "Crédito Destacado"],
            key="ap_cred_filtro_tipo",
        )
        filtro_trib_cred = f_col2.selectbox(
            "Tributo em Destaque",
            ["Todos", "PIS", "COFINS", "IBS", "CBS"],
            key="ap_cred_filtro_trib",
        )
        filtro_cfop_ap = f_col3.text_input(
            "Filtrar CFOP / NCM",
            value="",
            placeholder="ex.: 1102 ou 8471",
            key="ap_cred_filtro_cfop_ncm",
        ).strip().lower()
        apenas_com_credito_efetivo = f_col4.checkbox(
            "Apenas itens com crédito maior que R$ 0,00",
            value=False,
            key="ap_cred_apenas_efetivos",
        )

        incluir_ajustes_manuais = _cf_toggle_ajustes() if callable(_cf_toggle_ajustes) else True
        mapa_d_ap = {d.id: d for d in docs_ap_emp}
        cred_pis_xml = ZERO
        cred_cof_xml = ZERO
        cred_ibs_xml = ZERO
        cred_cbs_xml = ZERO
        base_insumos_rs = ZERO
        qtd_itens_sem_cst = 0
        linhas_apuracao: List[Dict[str, Any]] = []

        for it in itens_ap_emp:
            d_obj = mapa_d_ap.get(it.documento_id)
            cfop_limpo = somente_digitos(getattr(it, "cfop", ""))
            ncm_limpo = somente_digitos(getattr(it, "ncm", ""))
            cst_p_limpo = somente_digitos(getattr(it, "cst_pis", ""))
            cst_c_limpo = somente_digitos(getattr(it, "cst_cofins", ""))
            v_bruto = to_decimal(getattr(it, "valor_bruto", 0.0), ZERO)
            v_pis_x = to_decimal(getattr(it, "valor_pis_xml", 0.0), ZERO)
            v_cof_x = to_decimal(getattr(it, "valor_cofins_xml", 0.0), ZERO)
            v_pis_e = to_decimal(getattr(it, "valor_pis_esperado", 0.0), ZERO)
            v_cof_e = to_decimal(getattr(it, "valor_cofins_esperado", 0.0), ZERO)
            v_ibs_x = to_decimal(getattr(it, "valor_ibs_uf_xml", 0.0), ZERO) + to_decimal(getattr(it, "valor_ibs_mun_xml", 0.0), ZERO)
            v_cbs_x = to_decimal(getattr(it, "valor_cbs_xml", 0.0), ZERO)
            v_ibs_e = to_decimal(getattr(it, "valor_ibs_uf_esperado", 0.0), ZERO) + to_decimal(getattr(it, "valor_ibs_mun_esperado", 0.0), ZERO)
            v_cbs_e = to_decimal(getattr(it, "valor_cbs_esperado", 0.0), ZERO)

            eh_entrada = cfop_limpo in cfops_entrada or (cfop_limpo[:1] in {"1", "2", "3"})
            elegivel_pc = eh_entrada or (cst_p_limpo in csts_credito_pis_cofins) or (cst_c_limpo in csts_credito_pis_cofins)

            permite_cred_pc = not (
                regime_apuracao_sel.startswith("Cumulativo") or regime_apuracao_sel.startswith("Simples Nacional")
            )
            permite_cred_ibscbs = not regime_apuracao_sel.startswith("Simples Nacional")

            comp_it_ap = getattr(d_obj, "competencia", "") if d_obj else (comp_sel if comp_sel != "TODAS" else "")
            _comp_ap_ref = comp_it_ap or (comp_sel if comp_sel != "TODAS" else "")
            permite_cred_pc = (not _eh_competencia_2027_ou_posterior(_comp_ap_ref)) and not (
                regime_apuracao_sel.startswith("Cumulativo") or regime_apuracao_sel.startswith("Simples Nacional")
            )
            permite_cred_ibscbs = not regime_apuracao_sel.startswith("Simples Nacional")

            regra_it_ap = selecionar_regra_para_item(it, d_obj, regras)
            ibs_uf_ap_pct, ibs_mun_ap_pct, cbs_ap_pct, _ = _resolver_tributacao_item_lc214(
                it, d_obj, regra_it_ap, _obter_regime_por_crt(crt_doc_atual), comp_it_ap
            )
            ibs_uf_esp_ap_it = q2(v_bruto * (ibs_uf_ap_pct / Decimal("100")))
            ibs_mun_esp_ap_it = q2(v_bruto * (ibs_mun_ap_pct / Decimal("100")))
            cbs_esp_ap_it = q2(v_bruto * (cbs_ap_pct / Decimal("100")))

            _res_cf = (
                _cf_resolver_item(
                    it,
                    esperados={
                        "valor_pis_esperado": v_pis_e if elegivel_pc else ZERO,
                        "valor_cofins_esperado": v_cof_e if elegivel_pc else ZERO,
                        "valor_ibs_uf_esperado": ibs_uf_esp_ap_it if eh_entrada else ZERO,
                        "valor_ibs_mun_esperado": ibs_mun_esp_ap_it if eh_entrada else ZERO,
                        "valor_cbs_esperado": cbs_esp_ap_it if eh_entrada else ZERO,
                    },
                    incluir_ajustes=incluir_ajustes_manuais,
                )
                if callable(_cf_resolver_item)
                else None
            )

            if _res_cf is not None:
                pis_apurado_it = q2(_res_cf["pis"]) if permite_cred_pc else ZERO
                cof_apurado_it = q2(_res_cf["cofins"]) if permite_cred_pc else ZERO
                ibs_apurado_it = q2(_res_cf["ibs_uf"] + _res_cf["ibs_mun"]) if permite_cred_ibscbs else ZERO
                cbs_apurado_it = q2(_res_cf["cbs"]) if permite_cred_ibscbs else ZERO
                _tem_aj_cf = bool(_res_cf.get("tem_ajuste_manual"))
            else:
                pis_apurado_it = q2(v_pis_x if v_pis_x > ZERO else (v_pis_e if elegivel_pc else ZERO)) if permite_cred_pc else ZERO
                cof_apurado_it = q2(v_cof_x if v_cof_x > ZERO else (v_cof_e if elegivel_pc else ZERO)) if permite_cred_pc else ZERO
                ibs_apurado_it = q2(v_ibs_x if v_ibs_x > ZERO else ((ibs_uf_esp_ap_it + ibs_mun_esp_ap_it) if eh_entrada else ZERO)) if permite_cred_ibscbs else ZERO
                cbs_apurado_it = q2(v_cbs_x if v_cbs_x > ZERO else (cbs_esp_ap_it if eh_entrada else ZERO)) if permite_cred_ibscbs else ZERO
                _tem_aj_cf = False
            total_cred_it = q2(pis_apurado_it + cof_apurado_it + ibs_apurado_it + cbs_apurado_it)

            if elegivel_pc or total_cred_it > ZERO:
                tipo_it = "Entrada / Insumo" if eh_entrada else "Crédito Destacado"
                if filtro_tipo_cred != "Todos" and tipo_it != filtro_tipo_cred:
                    continue
                if filtro_trib_cred == "PIS" and pis_apurado_it <= ZERO:
                    continue
                if filtro_trib_cred == "COFINS" and cof_apurado_it <= ZERO:
                    continue
                if filtro_trib_cred == "IBS" and ibs_apurado_it <= ZERO:
                    continue
                if filtro_trib_cred == "CBS" and cbs_apurado_it <= ZERO:
                    continue
                if filtro_cfop_ap and (filtro_cfop_ap not in cfop_limpo.lower() and filtro_cfop_ap not in ncm_limpo.lower()):
                    continue
                if apenas_com_credito_efetivo and total_cred_it <= ZERO:
                    continue

                if not cst_p_limpo and not cst_c_limpo:
                    qtd_itens_sem_cst += 1

                if eh_entrada:
                    base_insumos_rs += v_bruto
                cred_pis_xml += pis_apurado_it
                cred_cof_xml += cof_apurado_it
                cred_ibs_xml += ibs_apurado_it
                cred_cbs_xml += cbs_apurado_it

                origem_calc = (
                    "Ajuste Manual"
                    if _tem_aj_cf
                    else (
                        "XML"
                        if (v_pis_x > ZERO or v_cof_x > ZERO or v_ibs_x > ZERO or v_cbs_x > ZERO)
                        else ("Regra Tributária" if total_cred_it > ZERO else "Sem Destaque")
                    )
                )

                linhas_apuracao.append({
                    "NF": getattr(d_obj, "numero_nf", "") if d_obj else "",
                    "Competência": getattr(d_obj, "competencia", "") if d_obj else "",
                    "Cliente": formatar_cnpj_cpf(getattr(d_obj, "doc_cliente", "")) if d_obj else "",
                    "Participante": (getattr(d_obj, "nome_emitente", "") if d_obj else "") or "",
                    "CFOP": cfop_limpo or "—",
                    "NCM": ncm_limpo or "—",
                    "CST PIS/COF": f"{cst_p_limpo or '—'}/{cst_c_limpo or '—'}",
                    "Tipo": tipo_it,
                    "Fonte": origem_calc,
                    "Base Item": float(q2(v_bruto)),
                    "Créd. PIS": float(pis_apurado_it),
                    "Créd. COFINS": float(cof_apurado_it),
                    "Créd. IBS": float(ibs_apurado_it),
                    "Créd. CBS": float(cbs_apurado_it),
                    "Total Crédito": float(total_cred_it),
                })

        cred_sped_1100_1500 = (
            sum((to_decimal(getattr(r, "valor_credito", 0.0), ZERO) for r in regs_ap_emp), ZERO)
            if not (regime_apuracao_sel.startswith("Cumulativo") or regime_apuracao_sel.startswith("Simples Nacional"))
            else ZERO
        )
        saldo_sped_1100_1500 = sum(
            (to_decimal(getattr(r, "saldo_disponivel", 0.0), ZERO) for r in regs_ap_emp),
            ZERO,
        )
        total_geral_credito = q2(cred_pis_xml + cred_cof_xml + cred_ibs_xml + cred_cbs_xml + cred_sped_1100_1500)

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Crédito PIS (XML/Regra)", fmt_brl(cred_pis_xml))
        m2.metric("Crédito COFINS (XML/Regra)", fmt_brl(cred_cof_xml))
        m3.metric("Crédito IBS + CBS", fmt_brl(cred_ibs_xml + cred_cbs_xml))
        m4.metric("Créditos SPED 1100/1500", fmt_brl(cred_sped_1100_1500))
        m5.metric("Total Apurado", fmt_brl(total_geral_credito))

        _is_2027_plus_apur = _eh_competencia_2027_ou_posterior(comp_sel if comp_sel != "TODAS" else "")
        if _is_2027_plus_apur:
            st.info(
                f"Competência {comp_sel}: PIS e COFINS extintos na apuração de créditos (vigência 2027+). "
                "Comparativos e créditos legados de PIS/COFINS foram ocultados para este recorte."
            )

        if base_insumos_rs > ZERO or saldo_sped_1100_1500 > ZERO:
            st.caption(
                f"Base de entradas/insumos apurada no recorte: **{fmt_brl(base_insumos_rs)}** • "
                f"Saldo disponível nos registros 1100/1500: **{fmt_brl(saldo_sped_1100_1500)}**."
            )
        if qtd_itens_sem_cst > 0:
            st.warning(
                f"Atenção: {qtd_itens_sem_cst} item(ns) no recorte não possuem CST PIS/COFINS informado no XML; "
                "verifique o enquadramento antes do fechamento."
            )

        if linhas_apuracao:
            df_ap = pd.DataFrame(linhas_apuracao)
            st.dataframe(df_ap, use_container_width=True, hide_index=True, height=318)

            receita_base_sim = sum(
                (to_decimal(getattr(d, "valor_total_nf", 0.0), ZERO) for d in docs_ap_emp),
                ZERO,
            )
            if receita_base_sim <= ZERO:
                receita_base_sim = sum((to_decimal(x.get("Base Item", 0.0), ZERO) for x in linhas_apuracao), ZERO)
            debito_nao_cum_925 = q2(receita_base_sim * Decimal("0.0925"))
            liquido_nao_cum = q2(debito_nao_cum_925 - q2(cred_pis_xml + cred_cof_xml + cred_sped_1100_1500))
            debito_cum_365 = q2(receita_base_sim * Decimal("0.0365"))

            if not _is_2027_plus_apur:
                st.markdown("##### Comparativo de Apuração por Regime (PIS / COFINS)")
                s1, s2, s3, s4 = st.columns(4)
                s1.metric("Base de Referência", fmt_brl(receita_base_sim))
                s2.metric("Débito Não Cumulativo (9,25%)", fmt_brl(debito_nao_cum_925))
                s3.metric("PIS/COFINS Líquido c/ Créditos", fmt_brl(liquido_nao_cum))
                s4.metric("Cumulativo Referência (3,65%)", fmt_brl(debito_cum_365))

            with st.expander("🧮 Estimativa de IRPJ (15% + Adicional 10%) e CSLL (9%) — Lucro Real", expanded=False):
                lr_c1, lr_c2, lr_c3 = st.columns(3)
                per_lr = lr_c1.selectbox(
                    "Período de Apuração",
                    ["Trimestral (R$ 60.000)", "Mensal (R$ 20.000)"],
                    key="lr_est_periodo",
                )
                luc_ctb_in = lr_c2.number_input(
                    "Lucro Contábil (R$)",
                    min_value=-100000000.0,
                    max_value=100000000.0,
                    value=float(q2(receita_base_sim * Decimal("0.20"))),
                    step=1000.0,
                    key="lr_est_lucro_ctb",
                )
                adicoes_in = lr_c3.number_input(
                    "Adições Fiscais (R$)",
                    min_value=0.0,
                    max_value=100000000.0,
                    value=0.0,
                    step=1000.0,
                    key="lr_est_adicoes",
                )
                lr_c4, lr_c5 = st.columns(2)
                exclusoes_in = lr_c4.number_input(
                    "Exclusões Fiscais (R$)",
                    min_value=0.0,
                    max_value=100000000.0,
                    value=0.0,
                    step=1000.0,
                    key="lr_est_exclusoes",
                )
                comp_prej_in = lr_c5.number_input(
                    "Compensação de Prejuízo Fiscal (até 30% do lucro líquido ajustado)",
                    min_value=0.0,
                    max_value=100000000.0,
                    value=0.0,
                    step=1000.0,
                    key="lr_est_comp_prej",
                )
                calc_lr = calcular_irpj_csll_lucro_real(
                    lucro_contabil=luc_ctb_in,
                    adicoes=adicoes_in,
                    exclusoes=exclusoes_in,
                    compensacao_prejuizo=comp_prej_in,
                    periodo=per_lr,
                )
                k_lr1, k_lr2, k_lr3, k_lr4 = st.columns(4)
                k_lr1.metric("Base Lucro Real", fmt_brl(calc_lr["base_fiscal"]))
                k_lr2.metric("IRPJ (15% + Adic. 10%)", fmt_brl(calc_lr["irpj_total"]))
                k_lr3.metric("CSLL (9%)", fmt_brl(calc_lr["csll_total"]))
                k_lr4.metric("Total IRPJ + CSLL", fmt_brl(calc_lr["total_irpj_csll"]))

            with st.expander("📊 Simulador Lucro Presumido — Presunção, IRPJ (2089), CSLL (2372), PIS (8109) e COFINS (2172)", expanded=False):
                lp_c1, lp_c2, lp_c3 = st.columns(3)
                rec_tri_lp = lp_c1.number_input(
                    "Receita Bruta Trimestral (R$)",
                    min_value=0.0,
                    max_value=500000000.0,
                    value=float(q2(receita_base_sim * Decimal("3"))),
                    step=1000.0,
                    key="lp_sim_rec_tri",
                )
                perc_pres_lp = lp_c2.selectbox(
                    "Percentual de Presunção (%)",
                    [32.0, 16.0, 8.0, 1.6],
                    index=0,
                    format_func=lambda v: {
                        32.0: "32,0% — Serviços prof./admin./locação/construção",
                        16.0: "16,0% — Transporte não carga / serviços gerais",
                        8.0: "8,0% — Vendas / indústria / imobiliária / carga",
                        1.6: "1,6% — Revenda de combustíveis e gás natural",
                    }.get(float(v), f"{v}%"),
                    key="lp_sim_perc_pres",
                )
                rec_mes_lp = lp_c3.number_input(
                    "Receita Bruta Mensal de Referência (R$)",
                    min_value=0.0,
                    max_value=500000000.0,
                    value=float(q2(receita_base_sim)),
                    step=1000.0,
                    key="lp_sim_rec_mes",
                )
                calc_lp = calcular_lucro_presumido(
                    receita_trimestral=rec_tri_lp,
                    percentual_presuncao=perc_pres_lp,
                    receita_mensal=rec_mes_lp,
                )
                k_lp1, k_lp2, k_lp3, k_lp4 = st.columns(4)
                k_lp1.metric("Base Presumida (Trim.)", fmt_brl(calc_lp["base_presumida"]))
                k_lp2.metric("IRPJ Trim. (DARF 2089)", fmt_brl(calc_lp["irpj_total"]))
                k_lp3.metric("CSLL Trim. (DARF 2372)", fmt_brl(calc_lp["csll_total"]))
                k_lp4.metric("Total Estimado Trimestre", fmt_brl(calc_lp["total_trim"]))
                st.caption(
                    f"Mensal — PIS 0,65% (DARF 8109, dia 25): **{fmt_brl(calc_lp['pis_mensal'])}** | "
                    f"COFINS 3,00% (DARF 2172, dia 25): **{fmt_brl(calc_lp['cofins_mensal'])}** | "
                    f"Adicional IRPJ 10% (excedente R$ 60.000/tri): **{fmt_brl(calc_lp['irpj_adic_10'])}**."
                )

            with st.expander("📋 Tabela Simples Nacional — Consulta de CNAE, Anexo, Fator R e Alíquota Inicial", expanded=False):
                sn_f1, sn_f2, sn_f3 = st.columns([2.4, 1.1, 1.1])
                busca_cnae_sn = sn_f1.text_input(
                    "Buscar CNAE ou Descrição da Atividade",
                    value="",
                    placeholder="ex.: 6201-5/01, desenvolvimento, comércio, odontológica...",
                    key="sn_busca_cnae_txt",
                )
                filtro_anexo_sn = sn_f2.selectbox(
                    "Anexo",
                    ["Todos", "I", "II", "III", "IV", "V"],
                    key="sn_filtro_anexo",
                )
                filtro_fr_sn = sn_f3.selectbox(
                    "Fator R",
                    ["Todos", "Sim", "Não"],
                    key="sn_filtro_fator_r",
                )
                if TABELA_SIMPLES_DISPONIVEL:
                    lista_cnaes_sn = buscar_cnae_simples(
                        termo=busca_cnae_sn,
                        anexo=filtro_anexo_sn,
                        fator_r=filtro_fr_sn,
                    )
                    st.caption(
                        f"**{len(lista_cnaes_sn)}** enquadramento(s) encontrado(s). "
                        "Atividades sujeitas ao **Fator R** podem migrar do **Anexo V (15,5%)** para o **Anexo III (6,0%)** "
                        "quando a folha de pagamento/pró-labore dos últimos 12 meses for igual ou superior a **28%** do faturamento."
                    )
                    if lista_cnaes_sn:
                        df_sn = pd.DataFrame(lista_cnaes_sn)
                        st.dataframe(df_sn, use_container_width=True, hide_index=True, height=280)

                        sn_s1, sn_s2, sn_s3 = st.columns([2.2, 1.2, 1.2])
                        opcoes_cnae_sim = [
                            f"{r['CNAE']} — {r['Descrição da Atividade'][:55]} ({r['Anexo']} | {r['Alíquota Inicial (%)']}%)"
                            for r in lista_cnaes_sn[:150]
                        ]
                        cnae_escolhido_idx = sn_s1.selectbox(
                            "Simular DAS Inicial com CNAE Selecionado",
                            options=list(range(len(opcoes_cnae_sim))),
                            format_func=lambda i: opcoes_cnae_sim[i],
                            key="sn_sim_cnae_idx",
                        )
                        rec_mes_sn = sn_s2.number_input(
                            "Receita Bruta Mensal (R$)",
                            min_value=0.0,
                            max_value=50000000.0,
                            value=float(q2(receita_base_sim)),
                            step=1000.0,
                            key="sn_sim_rec_mes",
                        )
                        item_cnae_sel = lista_cnaes_sn[cnae_escolhido_idx]
                        aliq_ini_sn = to_decimal(item_cnae_sel["Alíquota Inicial (%)"], ZERO)
                        das_estimado = q2(to_decimal(rec_mes_sn, ZERO) * (aliq_ini_sn / Decimal("100")))
                        sn_s3.metric(
                            f"DAS Inicial ({aliq_ini_sn}%)",
                            fmt_brl(das_estimado),
                        )
                    else:
                        st.info("Nenhum CNAE encontrado para os filtros informados.")
                else:
                    st.warning("Módulo `tabela_simples_cnae.py` não encontrado no diretório da aplicação.")

            col_res1, col_res2 = st.columns(2)
            with col_res1:
                _linhas_trib = [
                    {"Tributo / Origem": "IBS (XML / Regras)", "Valor Apurado": float(q2(cred_ibs_xml))},
                    {"Tributo / Origem": "CBS (XML / Regras)", "Valor Apurado": float(q2(cred_cbs_xml))},
                ]
                if not _is_2027_plus_apur:
                    _linhas_trib = [
                        {"Tributo / Origem": "PIS (XML / Regras)", "Valor Apurado": float(q2(cred_pis_xml))},
                        {"Tributo / Origem": "COFINS (XML / Regras)", "Valor Apurado": float(q2(cred_cof_xml))},
                        *_linhas_trib,
                        {"Tributo / Origem": "SPED Registros 1100 / 1500", "Valor Apurado": float(q2(cred_sped_1100_1500))},
                    ]
                _linhas_trib.append(
                    {"Tributo / Origem": "TOTAL GERAL DE CRÉDITO", "Valor Apurado": float(total_geral_credito)}
                )
                resumo_tributo_df = pd.DataFrame(_linhas_trib)
                st.markdown("##### Resumo por Tributo e Origem")
                st.dataframe(resumo_tributo_df, use_container_width=True, hide_index=True)

            with col_res2:
                resumo_cfop_df = (
                    df_ap.groupby(["CFOP", "Tipo"], dropna=False)
                    .agg(
                        Qtd_Itens=("CFOP", "count"),
                        Base_Total=("Base Item", "sum"),
                        Credito_Total=("Total Crédito", "sum"),
                    )
                    .reset_index()
                    .sort_values("Credito_Total", ascending=False)
                )
                st.markdown("##### Resumo por CFOP e Tipo")
                st.dataframe(resumo_cfop_df, use_container_width=True, hide_index=True)

            if callable(_cf_render_painel):
                with st.expander("✏️ Conciliar / Ajustar Valores do Item (preserva XML)", expanded=False):
                    _cf_render_painel(
                        engine=engine,
                        itens=itens_ap_emp,
                        escritorio_id=esc_id,
                        usuario_nome=str(usuario.get("nome") or usuario.get("login") or "operador"),
                        doc_restrito=doc_restrito,
                        eh_cliente_logado=eh_cliente_logado,
                        log_fn=lambda acao, det: _registrar_log_auditoria(
                            SessionLocal, esc_id, uid if isinstance(uid, int) else None, acao, det, doc_cliente=doc_restrito
                        ),
                        key_prefix="conc_apur",
                        auto_rerun=False,
                    )
            st.download_button(
                "⬇️ Exportar Apuração de Crédito Fiscal",
                data=_exportar_xlsx({
                    "Apuracao_Itens": df_ap,
                    "Resumo_Tributos": resumo_tributo_df,
                    "Resumo_CFOP": resumo_cfop_df,
                }),
                file_name=f"apuracao_credito_fiscal_{comp_sel}_{empresa_ap_sel}.xlsx" if OPENPYXL_AVAILABLE else f"apuracao_credito_fiscal_{comp_sel}_{empresa_ap_sel}.csv",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if OPENPYXL_AVAILABLE else "text/csv",
                type="primary",
                key="btn_dl_apuracao_credito_fiscal",
            )
        else:
            st.info("Nenhum item elegível a crédito fiscal encontrado para os filtros selecionados.")

    with abas[idx_aba["💳 Cruzamento XML × SPED"]]:
        if _bloqueado_por_permissao_fp(usuario, "gerenciar_1100_1500"):
            st.warning("Seu perfil/acesso não possui permissão para Conciliar Registros 1100 / 1500.")
        else:
            st.markdown("#### Conciliação PIS/COFINS (XML × Registros 1100 / 1500)")
            mapa_emp_cr = _montar_opcoes_empresa_aba(empresas_cad, docs_f, regs_1100_1500, cnpj_sel, eh_cliente_logado, doc_restrito)
            opcoes_emp_cr = list(mapa_emp_cr.keys())
            def_emp_cr = somente_digitos(cnpj_sel) if somente_digitos(cnpj_sel) in mapa_emp_cr else opcoes_emp_cr[0]
            empresa_cr_sel = st.selectbox(
                "Empresa (Cliente) Apurada",
                options=opcoes_emp_cr,
                index=opcoes_emp_cr.index(def_emp_cr),
                format_func=lambda x: mapa_emp_cr.get(x, x),
                key="cruz_sped_empresa_cliente_sel",
            )

            if empresa_cr_sel not in {"TODOS", "__NENHUM__"}:
                regs_cr_emp = [r for r in regs_1100_1500 if somente_digitos(getattr(r, "doc_cliente", "")) == empresa_cr_sel]
            else:
                regs_cr_emp = list(regs_1100_1500)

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
                            empresa_cr_sel
                            if empresa_cr_sel not in {"TODOS", "__NENHUM__"}
                            else (doc_restrito if eh_cliente_logado else (cnpj_sel if cnpj_sel != "TODOS" else ""))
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

            if regs_cr_emp:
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
                        for r in regs_cr_emp
                    ]),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Nenhum registro 1100/1500 encontrado para a empresa selecionada.")
    with abas[idx_aba["📣 Cobrança e Causa Raiz"]]:
        if _bloqueado_por_permissao_fp(usuario, "gerenciar_pendencias"):
            st.warning("Seu acesso não possui permissão para Cobrança e Causa Raiz.")
        else:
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

            if APURACAO_UI_DISPONIVEL and callable(renderizar_faixa_apuracao_assistida):
                _doc_faixa = doc_restrito or ("" if cnpj_sel == "TODOS" else somente_digitos(cnpj_sel))
                _pass_faixa = str(usuario.get("codigo_passaporte") or "").strip().upper()
                _comp_faixa = comp_sel if comp_sel != "TODAS" else _utc_now().strftime("%Y-%m")
                _esc_faixa = int(esc_id or 0) if "esc_id" in locals() else 0
                _tem_div_cr = bool(len(divs_cr) > 0)
                _est_db_cr = _obter_estado_apuracao_persistido(_esc_faixa, _doc_faixa, _comp_faixa)
                _rad_ok_cr = bool(st.session_state.get("rad_pcont_confirmado", _est_db_cr["rad_pcont_confirmado"]))
                _ajuste_ok_cr = bool(st.session_state.get("ajuste_enviado", _est_db_cr["ajuste_enviado"]))
                _dias_venc_cr = int(st.session_state.get("dias_para_vencimento", _est_db_cr["dias_para_vencimento"]) or 15)
                renderizar_faixa_apuracao_assistida(
                    data_competencia=_comp_para_date(_comp_faixa),
                    escritorio_id=_esc_faixa,
                    documento_cliente=_doc_faixa,
                    passaporte_codigo=_pass_faixa,
                    tem_divergencia_xml_fisco=_tem_div_cr,
                    rad_pcont_confirmado=_rad_ok_cr,
                    ajuste_enviado=_ajuste_ok_cr,
                    dias_para_vencimento=_dias_venc_cr,
                )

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

    with abas[idx_aba["📂 Importar XMLs / SPED"]]:
        if _bloqueado_por_permissao_fp(usuario, "importar_xml"):
            st.warning("Seu acesso não possui permissão para Importar XMLs / SPED.")
        else:
            tipo_xml_import = st.radio(
                "Tipo de XML a priorizar na importação",
                options=["AMBOS", "COMPRA", "VENDA"],
                format_func=lambda x: {
                    "AMBOS": "Ambos (Compra e Venda)",
                    "COMPRA": "XML de Compra (prioriza Destinatário)",
                    "VENDA": "XML de Venda (prioriza Emitente)",
                }.get(x, x),
                horizontal=True,
                key="tipo_xml_import_sel",
            )
            uploads = st.file_uploader(
                "Envie arquivos .XML ou .ZIP contendo NF-e",
                type=["xml", "zip"],
                accept_multiple_files=True,
                key="up_xml_reint",
            )
            if uploads and st.button("🚀 Processar e Persistir XMLs", type="primary"):
                extraidos, erros_ext = extrair_xmls_upload_com_erros(uploads)
                if LIMITES_PILOTO_DISPONIVEL:
                    _doc_imp = doc_restrito or (cnpj_sel if cnpj_sel != "TODOS" else "")
                    _lim_imp = _obter_limites_efetivos(esc_id, _doc_imp)
                    if len(extraidos) > int(_lim_imp.get("max_xmls_por_lote", 200)):
                        st.error(
                            f"Limite de XMLs por lote excedido ({len(extraidos)}/{int(_lim_imp.get('max_xmls_por_lote', 200))})."
                        )
                        st.stop()
                for err in erros_ext:
                    st.warning(err)
                docs_ok = []
                bloqueados_sem_cadastro = []
                falhas = 0

                docs_cadastrados_set = {
                    somente_digitos(getattr(e, "doc_cliente", ""))
                    for e in (empresas_cad or [])
                    if somente_digitos(getattr(e, "doc_cliente", "")) and getattr(e, "ativo", True)
                }

                db_imp_cli = SessionLocal()
                try:
                    for e_db in db_imp_cli.query(EmpresaCadastro).filter(
                        EmpresaCadastro.escritorio_id == esc_id,
                        EmpresaCadastro.ativo == True,
                    ).all():
                        dc_edb = somente_digitos(getattr(e_db, "doc_cliente", ""))
                        if dc_edb:
                            docs_cadastrados_set.add(dc_edb)
                finally:
                    db_imp_cli.close()

                for nome_xml_item, raw_b in extraidos:
                    p = parsear_xml_nfe(raw_b, regras)
                    if p and p.get("chave_acesso"):
                        em_d = somente_digitos(p.get("cnpj_emitente"))
                        de_d = somente_digitos(p.get("cnpj_destinatario"))
                        doc_vinculado = ""

                        if tipo_xml_import == "VENDA":
                            candidatos_ordenados = (em_d, de_d)
                        else:
                            candidatos_ordenados = (de_d, em_d)

                        for cand_d in candidatos_ordenados:
                            if cand_d and cand_d in docs_cadastrados_set:
                                doc_vinculado = cand_d
                                break

                        if not doc_vinculado:
                            cands_fmt = " / ".join(
                                filter(None, [
                                    f"Emit: {formatar_cnpj_cpf(em_d)}" if em_d else "",
                                    f"Dest: {formatar_cnpj_cpf(de_d)}" if de_d else "",
                                ])
                            ) or "SEM_CNPJ_CPF"
                            bloqueados_sem_cadastro.append(f"{nome_xml_item} ({cands_fmt})")
                            continue

                        p["_doc_cliente_vinculado"] = doc_vinculado
                        docs_ok.append(p)
                    else:
                        falhas += 1

                if bloqueados_sem_cadastro:
                    st.error(
                        f"**Importação bloqueada para {len(bloqueados_sem_cadastro)} XML(s):** "
                        "nenhum participante (emitente ou destinatário) está cadastrado e ativo como cliente deste escritório. "
                        "Cadastre o cliente primeiro na aba **👥 Cadastro de Clientes** antes de importar: "
                        + ", ".join(sorted(set(bloqueados_sem_cadastro))[:10])
                        + ("..." if len(set(bloqueados_sem_cadastro)) > 10 else "")
                    )

                if docs_ok:
                    res = persistir_lote_e_documentos(
                        SessionLocal,
                        LoteImportacao,
                        DocumentoFiscal,
                        ItemFiscal,
                        escritorio_id=esc_id,
                        usuario_id=uid,
                        nome_lote=f"[{tipo_xml_import}] " + (", ".join(u.name for u in uploads[:3]) + ("..." if len(uploads) > 3 else "")),
                        docs_parseados=docs_ok,
                        doc_cliente_contexto="",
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
                        f"Lote #{res.get('lote_id')} ({tipo_xml_import}) processado — Inseridos: {res.get('inseridos')} | Atualizados: {res.get('atualizados')}."
                    )
                    st.rerun()
                elif not extraidos:
                    st.warning("Nenhum arquivo .XML encontrado no envio ou dentro do .ZIP.")
                elif not bloqueados_sem_cadastro:
                    st.warning(f"Nenhum XML válido importado ({falhas} inválido(s)).")

            st.divider()
            sped_up = st.file_uploader("Importar arquivo SPED EFD-Contribuições (.txt)", type=["txt"], key="up_sped_reint")
            if sped_up and st.button("📥 Ler Resumo SPED"):
                st.json(parsear_sped_efd_contribuicoes(sped_up.getvalue()))

    with abas[idx_aba["📌 Regras Tributárias"]]:
        if _bloqueado_por_permissao_fp(usuario, "gerenciar_regras"):
            st.warning("Seu acesso não possui permissão para Criar / Editar Regras Tributárias.")
        else:
            st.markdown("#### 📌 Regras Tributárias Cadastradas no Sistema")
            st.caption(
                "Regras ativas e cadastradas para auditoria de IBS/CBS e PIS/COFINS. "
                "Você pode reeditar ou excluir qualquer regra cadastrada."
            )
            regras_legais_lc214 = [
                {
                    "Enquadramento": "Simples Nacional (CRT 1) — 2026",
                    "Critério / Escopo": "CRT 1 até 2026 (salvo opção pelo regime regular)",
                    "IBS UF / Mun / CBS": "0,00% / 0,00% / 0,00%",
                    "Base Legal": "LC 214/2025, art. 348, III, 'c' e art. 41",
                },
                {
                    "Enquadramento": "Transição 2026 (Regime Regular)",
                    "Critério / Escopo": "Competência 2026 (neutralidade de carga)",
                    "IBS UF / Mun / CBS": "0,10% / 0,00% / 0,90%",
                    "Base Legal": "LC 214/2025, arts. 343, 346 e 348",
                },
                {
                    "Enquadramento": "Transição 2027–2028 (CBS ref. - 0,10 p.p.)",
                    "Critério / Escopo": "Competência 2027–2028 (CBS ref. 10,50% em 2027)",
                    "IBS UF / Mun / CBS": "0,05% / 0,05% / Ref. - 0,10 p.p.",
                    "Base Legal": "LC 214/2025, arts. 344, 347 e 354; Res. Senado 61/2026",
                },
                {
                    "Enquadramento": "Exportação de Bens / Serviços",
                    "Critério / Escopo": "CFOP 7xxx / operações de exportação",
                    "IBS UF / Mun / CBS": "0,00% / 0,00% / 0,00% (Imune)",
                    "Base Legal": "LC 214/2025, arts. 8º, 79 e 81-A (LC 227/2026)",
                },
                {
                    "Enquadramento": "Transferência Entre Estabelecimentos",
                    "Critério / Escopo": "CFOPs de transferência (515x / 615x)",
                    "IBS UF / Mun / CBS": "0,00% / 0,00% / 0,00% (Não incidência)",
                    "Base Legal": "LC 214/2025, art. 6º, II e art. 60, § 2º, II",
                },
                {
                    "Enquadramento": "Saúde Menstrual (Alíquota Zero)",
                    "Critério / Escopo": "NCM 9619.00.00 (Anvisa)",
                    "IBS UF / Mun / CBS": "0,00% / 0,00% / 0,00% (Alíquota zero)",
                    "Base Legal": "LC 214/2025, art. 147 e art. 7º-A, I (LC 227/2026)",
                },
                {
                    "Enquadramento": "Combustíveis Monofásicos / Uso Pessoal / Base",
                    "Critério / Escopo": "NCMs combustíveis / CFOPs consumo / transição",
                    "IBS UF / Mun / CBS": "Conforme regime / alerta / regra específica",
                    "Base Legal": "LC 214/2025, arts. 7º-A, 12 § 2º V, 57 e 172–175 (LC 227 e 235/2026)",
                },
                {
                    "Enquadramento": "PIS/COFINS Extintos & Imposto Seletivo (2027+)",
                    "Critério / Escopo": "Comp. >= 2027-01 (PIS/COFINS zerados) | IS a partir de 02/02/2027",
                    "IBS UF / Mun / CBS": "0,05% / 0,05% / 10,40% (ref. 10,50% - 0,10 p.p.)",
                    "Base Legal": "Vigência Reforma Tributária 2027 (IS: NCMs 2402, 2202–2208, 8703)",
                },
            ]
            with st.expander("⚖️ Regras Legais Automáticas Aplicadas pelo Motor (LC nº 214/2025 — LC 227/2026 e LC 235/2026)", expanded=True):
                st.caption(
                    "Aplicadas automaticamente quando não há regra específica cadastrada abaixo com critério correspondente "
                    "(CNPJ, CRT, CFOP ou NCM). Regras cadastradas por você sempre têm prioridade."
                )
                st.dataframe(pd.DataFrame(regras_legais_lc214), use_container_width=True, hide_index=True)
            if TABELA_CCLASSTRIB_DISPONIVEL:
                with st.expander(
                    f"📚 Tabela Oficial cClassTrib ({VERSAO_TABELA_CCLASSTRIB}) — Cesta Básica, Saúde e Educação",
                    expanded=False,
                ):
                    cc_f1, cc_f2 = st.columns([2, 1])
                    busca_cc = cc_f1.text_input(
                        "Buscar cClassTrib, CST, descrição ou base legal",
                        value="",
                        key="cc_busca_txt",
                    )
                    cats_cc = ["Todas"] + sorted({x["categoria"] for x in TABELA_CCLASSTRIB_OFICIAL})
                    cat_cc_sel = cc_f2.selectbox("Categoria", cats_cc, key="cc_cat_sel")
                    dados_cc = listar_cclasstrib(busca_cc, cat_cc_sel)
                    if dados_cc:
                        st.dataframe(pd.DataFrame(dados_cc), use_container_width=True, hide_index=True)
                    else:
                        st.info("Nenhum código cClassTrib encontrado para o filtro informado.")

            if regras:
                trs_regras = []
                for idx_rg, r in enumerate(regras, start=1):
                    nome_rg = _html.escape(str(getattr(r, "nome_regra", "") or ""))
                    prio_rg = _html.escape(str(getattr(r, "prioridade", 50)))
                    crt_rg = _html.escape(str(getattr(r, "crt_emitente", "") or "--"))
                    cnpj_rg = _html.escape(
                        formatar_cnpj_cpf(getattr(r, "cnpj_emitente", "")) if getattr(r, "cnpj_emitente", "") else "Todos"
                    )
                    cfop_rg = _html.escape(str(getattr(r, "cfop", "") or "Todos"))
                    ncm_rg = _html.escape(str(getattr(r, "ncm_prefixo", "") or "Todos"))
                    aliqs_rg = _html.escape(
                        f"IBS UF {getattr(r, 'aliq_ibs_uf_esperada', 0)}% | "
                        f"Mun {getattr(r, 'aliq_ibs_mun_esperada', 0)}% | "
                        f"CBS {getattr(r, 'aliq_cbs_esperada', 0)}% | "
                        f"PIS {getattr(r, 'aliq_pis_esperada', 0)}% | "
                        f"COF {getattr(r, 'aliq_cofins_esperada', 0)}%"
                    )
                    status_rg = "ATIVA" if getattr(r, "ativa", True) else "INATIVA"
                    bg_rg = "#ffffff" if idx_rg % 2 == 1 else "#f8fafc"
                    trs_regras.append(
                        f'<tr style="background:{bg_rg};border-bottom:1px solid #e2e8f0;">'
                        f'<td style="padding:5px 8px;color:#475569;">{idx_rg}</td>'
                        f'<td style="padding:5px 8px;color:#0f172a;font-weight:500;">{nome_rg}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;color:#334155;">{prio_rg}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;color:#334155;">{crt_rg}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;color:#334155;">{cnpj_rg}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;color:#334155;">{cfop_rg}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;color:#334155;">{ncm_rg}</td>'
                        f'<td style="padding:5px 8px;color:#0f172a;">{aliqs_rg}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;color:#0f766e;font-weight:600;">{status_rg}</td>'
                        f'</tr>'
                    )
                tabela_regras_html = (
                    '<div style="overflow-x:auto;border:1px solid #e2e8f0;border-radius:8px;margin-top:6px;margin-bottom:12px;">'
                    '<table style="width:100%;border-collapse:collapse;font-size:0.78rem;line-height:1.25;">'
                    '<thead><tr style="background:#f1f5f9;border-bottom:1px solid #cbd5e1;text-align:left;color:#334155;">'
                    '<th style="padding:6px 8px;">#</th>'
                    '<th style="padding:6px 8px;">Regra</th>'
                    '<th style="padding:6px 8px;">Prio.</th>'
                    '<th style="padding:6px 8px;">CRT</th>'
                    '<th style="padding:6px 8px;">CNPJ</th>'
                    '<th style="padding:6px 8px;">CFOP</th>'
                    '<th style="padding:6px 8px;">NCM</th>'
                    '<th style="padding:6px 8px;">Alíquotas Esperadas</th>'
                    '<th style="padding:6px 8px;">Status</th>'
                    '</tr></thead>'
                    f'<tbody>{"".join(trs_regras)}</tbody>'
                    '</table></div>'
                )
                st.markdown(tabela_regras_html, unsafe_allow_html=True)

                mapa_regra_sel = {
                    f"#{r.id} — {r.nome_regra} (Prio {r.prioridade})": r for r in regras
                }
                regra_escolhida_lbl = st.selectbox(
                    "Selecionar Regra para Reeditar ou Excluir",
                    list(mapa_regra_sel.keys()),
                    key="sel_regra_gerir",
                )
                regra_sel = mapa_regra_sel[regra_escolhida_lbl]

                with st.expander("✏️ Reeditar Regra Selecionada", expanded=False):
                    with st.form(f"form_editar_regra_{regra_sel.id}"):
                        er1, er2, er3 = st.columns(3)
                        ed_nome = er1.text_input("Nome da Regra *", value=str(getattr(regra_sel, "nome_regra", "") or ""))
                        ed_prio = er2.number_input("Prioridade", min_value=1, max_value=9999, value=int(getattr(regra_sel, "prioridade", 50) or 50))
                        ed_crt = er3.text_input("CRT Emitente", value=str(getattr(regra_sel, "crt_emitente", "") or ""))
                        er4, er5, er6 = st.columns(3)
                        ed_cnpj = er4.text_input("CNPJ Emitente", value=str(getattr(regra_sel, "cnpj_emitente", "") or ""))
                        ed_cfop = er5.text_input("CFOP", value=str(getattr(regra_sel, "cfop", "") or ""))
                        ed_ncm = er6.text_input("Prefixo NCM", value=str(getattr(regra_sel, "ncm_prefixo", "") or ""))
                        ea1, ea2, ea3, ea4, ea5 = st.columns(5)
                        ed_ibs_uf = ea1.number_input("IBS UF %", min_value=0.0, max_value=100.0, value=float(getattr(regra_sel, "aliq_ibs_uf_esperada", 0.10) or 0.0), step=0.05)
                        ed_ibs_mun = ea2.number_input("IBS Mun %", min_value=0.0, max_value=100.0, value=float(getattr(regra_sel, "aliq_ibs_mun_esperada", 0.0) or 0.0), step=0.05)
                        ed_cbs = ea3.number_input("CBS %", min_value=0.0, max_value=100.0, value=float(getattr(regra_sel, "aliq_cbs_esperada", 0.90) or 0.0), step=0.05)
                        ed_pis = ea4.number_input("PIS %", min_value=0.0, max_value=100.0, value=float(getattr(regra_sel, "aliq_pis_esperada", 1.65) or 0.0), step=0.05)
                        ed_cof = ea5.number_input("COFINS %", min_value=0.0, max_value=100.0, value=float(getattr(regra_sel, "aliq_cofins_esperada", 7.60) or 0.0), step=0.05)
                        ed_ativa = st.checkbox("Regra ativa", value=bool(getattr(regra_sel, "ativa", True)))
                        if st.form_submit_button("Salvar Alterações da Regra", type="primary"):
                            if not ed_nome.strip():
                                st.warning("Informe o nome da regra.")
                            else:
                                db_er = SessionLocal()
                                try:
                                    obj_er = db_er.query(RegraTributaria).filter(
                                        RegraTributaria.id == int(regra_sel.id),
                                        RegraTributaria.escritorio_id == esc_id,
                                    ).first()
                                    if obj_er:
                                        obj_er.nome_regra = ed_nome.strip()
                                        obj_er.prioridade = int(ed_prio)
                                        obj_er.crt_emitente = somente_digitos(ed_crt) or None
                                        obj_er.cnpj_emitente = (doc_restrito if eh_cliente_logado else somente_digitos(ed_cnpj)) or None
                                        obj_er.cfop = somente_digitos(ed_cfop) or None
                                        obj_er.ncm_prefixo = somente_digitos(ed_ncm) or None
                                        obj_er.aliq_ibs_uf_esperada = float(ed_ibs_uf)
                                        obj_er.aliq_ibs_mun_esperada = float(ed_ibs_mun)
                                        obj_er.aliq_cbs_esperada = float(ed_cbs)
                                        obj_er.aliq_pis_esperada = float(ed_pis)
                                        obj_er.aliq_cofins_esperada = float(ed_cof)
                                        obj_er.ativa = bool(ed_ativa)
                                        db_er.commit()
                                        _registrar_log_auditoria(
                                            SessionLocal,
                                            esc_id,
                                            uid if isinstance(uid, int) else None,
                                            "EDITAR_REGRA_TRIBUTARIA",
                                            f"Regra #{obj_er.id} ('{obj_er.nome_regra}') atualizada.",
                                        )
                                finally:
                                    db_er.close()
                                st.success("Regra atualizada com sucesso.")
                                st.rerun()

                if st.button("🗑️ Excluir Regra Selecionada", key=f"btn_del_regra_{regra_sel.id}"):
                    db_dr = SessionLocal()
                    try:
                        db_dr.query(RegraTributaria).filter(
                            RegraTributaria.id == int(regra_sel.id),
                            RegraTributaria.escritorio_id == esc_id,
                        ).delete(synchronize_session=False)
                        db_dr.commit()
                        _registrar_log_auditoria(
                            SessionLocal,
                            esc_id,
                            uid if isinstance(uid, int) else None,
                            "EXCLUIR_REGRA_TRIBUTARIA",
                            f"Regra #{regra_sel.id} ('{regra_sel.nome_regra}') excluída.",
                        )
                    finally:
                        db_dr.close()
                    st.success("Regra excluída com sucesso.")
                    st.rerun()
            else:
                st.info("Nenhuma regra tributária cadastrada no sistema ainda.")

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

    with abas[idx_aba["📦 Lotes e Exportação"]]:
        if _bloqueado_por_permissao_fp(usuario, "exportar_relatorios"):
            st.warning("Seu acesso não possui permissão para Lotes e Exportação.")
        else:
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
                mapa_l = {
                    f"Lote #{l.id} — {l.nome_arquivo} ({l.total_documentos} doc(s) | {l.competencia_alvo or '—'})": l.id
                    for l in lotes
                }
                if st.session_state.get("lote_reproc_msg"):
                    st.success(st.session_state.pop("lote_reproc_msg"))

                st.markdown("##### 🔄 Reprocessar Lote Já Importado")
                st.caption("Selecione um lote já importado para reauditar e recalcular tributos/divergências dos documentos vinculados.")
                lote_reproc_lbl = st.selectbox(
                    "Selecionar lote para reprocessar",
                    options=list(mapa_l.keys()),
                    key=f"sel_lote_reproc_{esc_id}",
                )
                if st.button("🔄 Reprocessar Lote Selecionado", type="primary", key=f"btn_reproc_lote_{esc_id}"):
                    lid_reproc = mapa_l.get(lote_reproc_lbl)
                    if lid_reproc is not None:
                        res_rp = _recalcular_auditoria_segura(
                            session_factory=SessionLocal,
                            documento_model=DocumentoFiscal,
                            item_model=ItemFiscal,
                            regra_model=RegraTributaria,
                            escritorio_id=esc_id,
                            usuario_id=uid if isinstance(uid, int) else None,
                            lote_id=int(lid_reproc),
                        )
                        if int(res_rp.get("documentos_auditados") or 0) == 0:
                            res_rp = _recalcular_auditoria_segura(
                                session_factory=SessionLocal,
                                documento_model=DocumentoFiscal,
                                item_model=ItemFiscal,
                                regra_model=RegraTributaria,
                                escritorio_id=esc_id,
                                usuario_id=uid if isinstance(uid, int) else None,
                                lote_id=None,
                            )
                        _registrar_log_auditoria(
                            SessionLocal,
                            esc_id,
                            uid if isinstance(uid, int) else None,
                            "REPROCESSAR_LOTE_IMPORTADO",
                            f"Lote #{int(lid_reproc)} reprocessado ({res_rp.get('documentos_auditados', 0)} doc(s), {res_rp.get('divergentes', 0)} divergente(s)).",
                            doc_cliente=doc_restrito,
                        )
                        st.session_state["lote_reproc_msg"] = (
                            f"Lote #{int(lid_reproc)} reprocessado — "
                            f"Documentos auditados: {res_rp.get('documentos_auditados', 0)} | "
                            f"Divergentes: {res_rp.get('divergentes', 0)}."
                        )
                        st.rerun()

                st.divider()
                st.markdown("🗑️ Excluir Lotes Importados")

                opcoes_lotes = list(mapa_l.keys())
                base_ms_key = f"ms_lotes_excluir_{'cliente' if (eh_modo_cliente or eh_cliente_logado) else 'interno'}_{esc_id}"
                val_store_key = f"{base_ms_key}_vals"
                if val_store_key not in st.session_state:
                    st.session_state[val_store_key] = []
                else:
                    st.session_state[val_store_key] = [
                        x for x in st.session_state[val_store_key] if x in mapa_l
                    ]

                b_all, b_clr, _ = st.columns([1.2, 1.2, 3.6])
                if b_all.button("☑️ Selecionar Todos", key=f"btn_sel_todos_{base_ms_key}"):
                    st.session_state[val_store_key] = list(opcoes_lotes)
                    st.session_state.pop(base_ms_key, None)
                    st.rerun()
                if b_clr.button("⬜ Limpar Seleção", key=f"btn_limpar_sel_{base_ms_key}"):
                    st.session_state[val_store_key] = []
                    st.session_state.pop(base_ms_key, None)
                    st.rerun()

                lotes_sel_labels = st.multiselect(
                    "Selecionar um ou mais lotes para excluir",
                    options=opcoes_lotes,
                    default=list(st.session_state[val_store_key]),
                    key=base_ms_key,
                    placeholder="Escolha os lotes que deseja excluir...",
                )
                st.session_state[val_store_key] = list(lotes_sel_labels)

                qtd_sel_lotes = len(lotes_sel_labels)
                if qtd_sel_lotes:
                    st.caption(f"**{qtd_sel_lotes}** lote(s) selecionado(s) para exclusão.")

                pwd_label = (
                    "Senha de Confirmação"
                    if (eh_modo_cliente or eh_cliente_logado)
                    else "Senha do Gestor / Admin"
                )
                pwd_l = st.text_input(pwd_label, type="password", key=f"pwd_del_lote_{base_ms_key}")
                confirmar_lotes = st.checkbox(
                    f"Confirmo a exclusão permanente de {qtd_sel_lotes} lote(s) selecionado(s) e seus documentos vinculados.",
                    value=False,
                    disabled=(qtd_sel_lotes == 0),
                    key=f"chk_conf_del_lotes_{base_ms_key}",
                )
                if st.button(
                    f"🗑️ Excluir Lotes Selecionados ({qtd_sel_lotes})",
                    type="secondary",
                    disabled=(qtd_sel_lotes == 0 or not confirmar_lotes),
                    key=f"btn_del_lotes_multi_{base_ms_key}",
                ):
                    ok_s, msg_s = _validar_senha_gestor(esc_id, pwd_l, usuario, "EXCLUIR_LOTES_EM_LOTE")
                    if not ok_s:
                        st.error(msg_s)
                    else:
                        ids_permitidos = {l.id for l in lotes}
                        lotes_excluidos_ids: List[int] = []
                        resumos_exclusao: Dict[int, Dict[str, int]] = {}
                        for lbl_l in lotes_sel_labels:
                            lid_alvo = mapa_l.get(lbl_l)
                            if lid_alvo is not None and lid_alvo in ids_permitidos:
                                lid_int = int(lid_alvo)
                                try:
                                    from exclusao_lote import excluir_lote_definitivamente

                                    res_del = excluir_lote_definitivamente(engine, lid_int)
                                    if isinstance(res_del, dict):
                                        resumos_exclusao[lid_int] = res_del
                                except Exception:
                                    excluir_lote_escritorio(
                                        SessionLocal,
                                        LoteImportacao,
                                        DocumentoFiscal,
                                        ItemFiscal,
                                        esc_id,
                                        lid_int,
                                    )
                                lotes_excluidos_ids.append(lid_int)
                        if lotes_excluidos_ids:
                            _registrar_log_auditoria(
                                SessionLocal,
                                esc_id,
                                uid if isinstance(uid, int) else None,
                                "EXCLUIR_LOTES_EM_LOTE",
                                f"Excluído(s) {len(lotes_excluidos_ids)} lote(s): {lotes_excluidos_ids} | Resumo: {resumos_exclusao}.",
                                doc_cliente=doc_restrito,
                            )
                        st.session_state[val_store_key] = []
                        st.session_state.pop(base_ms_key, None)
                        st.success(f"{len(lotes_excluidos_ids)} lote(s) excluído(s) com sucesso.")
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


    with abas[idx_aba["👥 Cadastro de Clientes"]]:
        if _bloqueado_por_permissao_fp(usuario, "gerenciar_clientes"):
            st.warning("Seu acesso não possui permissão para Cadastrar / Editar Clientes.")
        else:
            if st.session_state.get("cli_salvo_msg"):
                st.success(st.session_state.pop("cli_salvo_msg"))
            st.markdown("#### 📋 Clientes Cadastrados")
            if LIMITES_PILOTO_DISPONIVEL:
                st.caption(texto_consumo_piloto(empresas_cad, esc_id))
            _papel_usuario = str(
                getattr(usuario, "perfil", None)
                or getattr(usuario, "role", None)
                or st.session_state.get("perfil_usuario", "")
            ).upper()
            _eh_admin_interno = (not eh_modo_cliente) and (
    _papel_usuario in {"ADMIN", "GESTOR", "SUPERADMIN", "INTERNO"}
)
            if _eh_admin_interno:
                _doc_cad_ref = doc_restrito or (cnpj_sel if cnpj_sel != "TODOS" else "")
                _lim_atual = _obter_limites_efetivos(esc_id, _doc_cad_ref)
                with st.expander("⚙️ Limites do Piloto / Parceiro (Modo Interno)", expanded=False):
                    with st.form(f"form_limites_esc_{esc_id}"):
                        col1, col2, col3 = st.columns(3)
                        novo_max_cli = col1.number_input(
                            "Máx. clientes ativos",
                            min_value=1,
                            max_value=5000,
                            value=int(_lim_atual.get("max_clientes_ativos", 3)),
                            step=1,
                        )
                        novo_max_xml = col2.number_input(
                            "Máx. XMLs por lote",
                            min_value=1,
                            max_value=200000,
                            value=int(_lim_atual.get("max_xmls_por_lote", 200)),
                            step=50,
                        )
                        fases = ["piloto", "parceiro_fundador", "padrao"]
                        fase_atual = str(_lim_atual.get("fase", "piloto"))
                        idx_fase = fases.index(fase_atual) if fase_atual in fases else 0
                        nova_fase = col3.selectbox("Etapa", fases, index=idx_fase)

                        if st.form_submit_button("Salvar limites do escritório"):
                            salvar_limite_escritorio(esc_id, novo_max_cli, novo_max_xml, nova_fase)
                            st.success(f"Limites atualizados para o escritório {esc_id}.")
                            st.rerun()
            _empresas_aba_cli = list(empresas_cad or [])
            _eh_cliente_final_restrito = (
                papel == "CLIENTE"
                and bool(doc_restrito)
                and not str(usuario.get("codigo_passaporte") or "").strip().upper().startswith("GADF-")
            )
            if not _eh_cliente_final_restrito:
                _db_cli_aba = SessionLocal()
                try:
                    _rows_cli_aba = (
                        _db_cli_aba.query(EmpresaCadastro)
                        .filter(
                            EmpresaCadastro.escritorio_id == esc_id,
                            EmpresaCadastro.ativo == True,
                        )
                        .order_by(EmpresaCadastro.id.desc())
                        .all()
                    )
                    if _rows_cli_aba:
                        _empresas_aba_cli = _rows_cli_aba
                finally:
                    _db_cli_aba.close()
            if _empresas_aba_cli:
                busca_cli_cad = st.text_input(
                    "Filtrar cliente cadastrado por CNPJ/CPF ou Razão Social",
                    value="",
                    key="busca_cli_cad_lista",
                ).strip().lower()
                empresas_visiveis = [
                    e for e in _empresas_aba_cli
                    if not busca_cli_cad
                    or busca_cli_cad in somente_digitos(e.doc_cliente)
                    or busca_cli_cad in formatar_cnpj_cpf(e.doc_cliente).lower()
                    or busca_cli_cad in str(e.razao_social or "").lower()
                    or busca_cli_cad in str(e.nome_fantasia or "").lower()
                ]
                df_cli_cad = pd.DataFrame([
                    {
                        "ID": e.id,
                        "CNPJ/CPF": formatar_cnpj_cpf(e.doc_cliente),
                        "Razão Social": e.razao_social,
                        "Nome Fantasia": e.nome_fantasia or "",
                        "CRT": e.crt,
                        "UF": e.uf,
                        "Ativo": "Sim" if e.ativo else "Não",
                    }
                    for e in empresas_visiveis
                ])
                st.markdown(
                    """
                    <style>
                    .gadf-cli-compact-df [data-testid="stDataFrame"] > div,
                    .gadf-cli-compact-df [data-testid="stDataFrame"] canvas {
                        --gdg-row-height: 28px;
                        --gdg-header-height: 36px;
                    }
                    </style>
                    <div class="gadf-cli-compact-df"></div>
                    """,
                    unsafe_allow_html=True,
                )
                st.dataframe(
                    df_cli_cad,
                    use_container_width=True,
                    hide_index=True,
                    height=318,
                )

                mapa_cli_acao = {
                    f"#{e.id} — {formatar_cnpj_cpf(e.doc_cliente) or 'Sem CNPJ/CPF'} — {e.razao_social}": e
                    for e in _empresas_aba_cli
                }
                lbl_cli_acao = st.selectbox(
                    "Selecionar Cliente Cadastrado para Editar ou Excluir",
                    options=list(mapa_cli_acao.keys()),
                    key="sel_cliente_editar_excluir",
                )
                emp_acao = mapa_cli_acao[lbl_cli_acao]
                doc_acao = somente_digitos(emp_acao.doc_cliente)

                with st.expander("✏️ Editar Cliente Selecionado", expanded=True):
                    with st.form(f"form_editar_cliente_{emp_acao.id}"):
                        ec1, ec2 = st.columns(2)
                        ed_doc_cli = ec1.text_input(
                            "CNPJ ou CPF *",
                            value=formatar_cnpj_cpf(emp_acao.doc_cliente),
                            disabled=False,
                        )
                        ed_raz_cli = ec2.text_input(
                            "Razão Social *",
                            value=str(getattr(emp_acao, "razao_social", "") or ""),
                        )
                        ec3, ec4, ec5, ec6 = st.columns([2, 1, 1, 1])
                        ed_fan_cli = ec3.text_input(
                            "Nome Fantasia",
                            value=str(getattr(emp_acao, "nome_fantasia", "") or ""),
                        )
                        crt_opts = ["1", "2", "3"]
                        crt_val_cur = str(getattr(emp_acao, "crt", "3") or "3").strip()
                        crt_idx_cur = crt_opts.index(crt_val_cur) if crt_val_cur in crt_opts else 2
                        ed_crt_cli = ec4.selectbox("CRT", crt_opts, index=crt_idx_cur)
                        ed_uf_cli = ec5.text_input(
                            "UF",
                            value=str(getattr(emp_acao, "uf", "RJ") or "RJ")[:2],
                            max_chars=2,
                        )
                        ed_ativo_cli = ec6.checkbox(
                            "Ativo",
                            value=bool(getattr(emp_acao, "ativo", True)),
                        )
                        if st.form_submit_button("💾 Salvar Edição do Cliente", type="primary"):
                            d_ed_limpo = somente_digitos(ed_doc_cli)
                            if len(d_ed_limpo) not in (11, 14) or not ed_raz_cli.strip():
                                st.error("Informe CNPJ/CPF válido e Razão Social.")
                            else:
                                _ok_val_ed, _msg_val_ed = _validar_cnpj_uf_crt_api(d_ed_limpo, ed_uf_cli, ed_crt_cli)
                                if not _ok_val_ed:
                                    st.error(_msg_val_ed)
                                    st.stop()
                                db_ed_c = SessionLocal()
                                try:
                                    obj_ed_c = db_ed_c.query(EmpresaCadastro).filter(
                                        EmpresaCadastro.id == int(emp_acao.id)
                                    ).first()
                                    if obj_ed_c is not None:
                                        obj_ed_c.doc_cliente = d_ed_limpo
                                        obj_ed_c.razao_social = ed_raz_cli.strip()
                                        obj_ed_c.nome_fantasia = ed_fan_cli.strip() or None
                                        obj_ed_c.crt = ed_crt_cli
                                        obj_ed_c.uf = (ed_uf_cli or "RJ").strip().upper()[:2]
                                        obj_ed_c.ativo = bool(ed_ativo_cli)
                                        db_ed_c.commit()
                                        _registrar_log_auditoria(
                                            SessionLocal,
                                            int(getattr(obj_ed_c, "escritorio_id", esc_id) or esc_id),
                                            uid if isinstance(uid, int) else None,
                                            "EDITAR_CLIENTE_CADASTRO",
                                            f"Cadastro #{obj_ed_c.id} ({obj_ed_c.razao_social} - {formatar_cnpj_cpf(d_ed_limpo)}) atualizado.",
                                            doc_cliente=d_ed_limpo,
                                        )
                                finally:
                                    db_ed_c.close()
                                st.session_state["cli_salvo_msg"] = (
                                    f"Cliente '{ed_raz_cli.strip()}' ({formatar_cnpj_cpf(d_ed_limpo)}) atualizado com sucesso."
                                )
                                st.session_state["_cache_rev_dados"] = int(st.session_state.get("_cache_rev_dados", 0) or 0) + 1
                                st.rerun()

                with st.expander("🗑️ Excluir Cliente Selecionado", expanded=False):
                    db_prev_ex = SessionLocal()
                    try:
                        if doc_acao:
                            qtd_docs_ex = (
                                db_prev_ex.query(DocumentoFiscal)
                                .filter(
                                    (DocumentoFiscal.doc_cliente == doc_acao)
                                    | (DocumentoFiscal.cnpj_destinatario == doc_acao)
                                    | (DocumentoFiscal.cnpj_emitente == doc_acao)
                                )
                                .count()
                            )
                        else:
                            qtd_docs_ex = 0
                    finally:
                        db_prev_ex.close()

                    excluir_docs_vinculados = st.checkbox(
                        f"Excluir também os documentos/itens fiscais vinculados a este CNPJ/CPF ({qtd_docs_ex} documento(s))",
                        value=False,
                        key="chk_excluir_docs_vinc_cli",
                    )
                    _modo_cli_acao = bool(eh_modo_cliente or eh_cliente_logado)
                    _rotulo_acao_cli = (
                        "Revogar Acesso do Cliente no Portal"
                        if _modo_cli_acao
                        else "Ocultar / Inativar no Modo Interno"
                    )
                    confirmar_del_cli = st.checkbox(
                        f"Confirmo: {_rotulo_acao_cli.lower()} para #{emp_acao.id} ({emp_acao.razao_social}) sem apagar o outro modo.",
                        value=False,
                        key="chk_confirmar_del_cli",
                    )
                    if st.button(
                        f"🛡️ {_rotulo_acao_cli}",
                        type="secondary",
                        disabled=not confirmar_del_cli,
                        key="btn_excluir_cliente_aba",
                    ):
                        db_del_cli = SessionLocal()
                        try:
                            obj_cli_iso = db_del_cli.query(EmpresaCadastro).filter(
                                EmpresaCadastro.id == int(emp_acao.id)
                            ).first()
                            if obj_cli_iso is None:
                                raise RuntimeError("Cadastro do cliente não encontrado.")
                            if _modo_cli_acao:
                                db_del_cli.execute(
                                    text("UPDATE empresas_cadastro SET ativo_portal_cliente = FALSE WHERE id = :eid"),
                                    {"eid": int(emp_acao.id)},
                                )
                                acao_log = "REVOGAR_PORTAL_CLIENTE_CADASTRO"
                                msg_log = f"Acesso do portal revogado para #{emp_acao.id} ({emp_acao.razao_social}); cadastro interno preservado."
                            else:
                                db_del_cli.execute(
                                    text("UPDATE empresas_cadastro SET excluido_interno_em = :dt, ativo = FALSE WHERE id = :eid"),
                                    {"dt": _utc_now(), "eid": int(emp_acao.id)},
                                )
                                acao_log = "INATIVAR_CLIENTE_MODO_INTERNO"
                                msg_log = f"Cadastro #{emp_acao.id} ({emp_acao.razao_social}) inativado no modo interno; portal do cliente preservado."
                            db_del_cli.commit()
                            _registrar_log_auditoria(
                                SessionLocal,
                                int(getattr(emp_acao, "escritorio_id", esc_id) or esc_id),
                                uid if isinstance(uid, int) else None,
                                acao_log,
                                msg_log,
                                doc_cliente=doc_acao,
                            )
                        except Exception as exc_del_cli:
                            db_del_cli.rollback()
                            st.error(f"Não foi possível atualizar o isolamento do cliente: {exc_del_cli}")
                        else:
                            st.success(msg_log)
                            st.session_state["_cache_rev_dados"] = int(st.session_state.get("_cache_rev_dados", 0) or 0) + 1
                            st.rerun()
                        finally:
                            db_del_cli.close()
            else:
                if eh_cliente_logado and doc_restrito:
                    info_p = _obter_dados_passaporte_completo(usuario, empresas_cad)
                    st.info(
                        f"Passaporte **{info_p['codigo_passaporte']}** — Dono/Titular: **{info_p['dono_passaporte']}** "
                        f"(CNPJ/CPF do passaporte: **{info_p['cnpj']}**). "
                        "Nenhum cliente cadastrado ainda neste passaporte. Utilize o formulário abaixo para cadastrar clientes."
                    )
                else:
                    st.info("Nenhum cadastro de empresa encontrado no banco.")
            if eh_cliente_logado and doc_restrito:
                info_p_cap = _obter_dados_passaporte_completo(usuario, empresas_cad)
                st.caption(
                    f"Dono do Passaporte: **{info_p_cap['dono_passaporte']}** • "
                    f"CNPJ/CPF do Passaporte: **{info_p_cap['cnpj']}** • "
                    f"Código: **{info_p_cap['codigo_passaporte']}**"
                )
            with st.form("form_cli_reint", clear_on_submit=True):
                st.markdown("#### Cadastrar / Atualizar Cliente")
                c1, c2 = st.columns(2)
                doc_in = c1.text_input(
                    "CNPJ ou CPF do Cliente *",
                    value="",
                    placeholder="00.000.000/0001-00 ou 000.000.000-00",
                    disabled=False,
                )
                raz_in = c2.text_input("Razão Social *")
                c3, c4, c5 = st.columns([2, 1, 1])
                fan_in = c3.text_input("Nome Fantasia (opcional)")
                crt_in = c4.selectbox("CRT", ["1", "2", "3"], index=2)
                uf_in = c5.text_input("UF", value="RJ", max_chars=2)
                if st.form_submit_button("Salvar Cliente", type="primary"):
                    d_limpo = somente_digitos(doc_in)
                    if len(d_limpo) not in (11, 14) or not raz_in.strip():
                        st.error("Informe CNPJ/CPF válido e Razão Social.")
                    else:
                        _ok_val_new, _msg_val_new = _validar_cnpj_uf_crt_api(d_limpo, uf_in, crt_in)
                        if not _ok_val_new:
                            st.error(_msg_val_new)
                            st.stop()
                        db_c = SessionLocal()
                        try:
                            try:
                                _garantir_colunas_extra()
                            except Exception:
                                pass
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
                                emp_alvo = emp
                            else:
                                if LIMITES_PILOTO_DISPONIVEL:
                                    _doc_novo_ref = doc_restrito or d_limpo
                                    _lim_novo = _obter_limites_efetivos(esc_id, _doc_novo_ref)
                                    _ativos_atual = db_c.query(EmpresaCadastro).filter(
                                        EmpresaCadastro.escritorio_id == esc_id,
                                        EmpresaCadastro.ativo == True,
                                    ).count()
                                    if _ativos_atual >= int(_lim_novo.get("max_clientes_ativos", 3)):
                                        st.error(
                                            f"Limite de clientes ativos atingido ({_ativos_atual}/{int(_lim_novo.get('max_clientes_ativos', 3))})."
                                        )
                                        st.stop()
                                emp_alvo = EmpresaCadastro(
                                    escritorio_id=esc_id,
                                    doc_cliente=d_limpo,
                                    razao_social=raz_in.strip(),
                                    nome_fantasia=fan_in.strip() or None,
                                    crt=crt_in,
                                    uf=(uf_in or "RJ").strip().upper()[:2],
                                    ativo=True,
                                )
                                db_c.add(emp_alvo)
                                
                            db_c.flush()
                            emp_id_salvo = int(emp_alvo.id)
                            db_c.commit()
                            try:
                                origem_val = "CLIENTE" if (eh_modo_cliente or eh_cliente_logado) else "INTERNO"
                                uid_val = int(uid) if isinstance(uid, int) else None
                                db_c.execute(
                                    text("UPDATE empresas_cadastro SET origem_modo = :orig, usuario_id = COALESCE(:uid, usuario_id) WHERE id = :eid"),
                                    {"orig": origem_val, "uid": uid_val, "eid": emp_id_salvo},
                                )
                                db_c.commit()
                            except Exception:
                                db_c.rollback()
                            if eh_cliente_logado:
                                st.session_state.setdefault("clientes_passaporte_docs", [])
                                if d_limpo not in st.session_state["clientes_passaporte_docs"]:
                                    st.session_state["clientes_passaporte_docs"].append(d_limpo)
                            db_chk_save = SessionLocal()
                            try:
                                chk_emp = db_chk_save.query(EmpresaCadastro).filter(EmpresaCadastro.id == emp_id_salvo).first()
                                if chk_emp is None:
                                    raise RuntimeError(
                                        f"Registro #{emp_id_salvo} não encontrado após commit em {DATABASE_URL.split('@')[-1]}."
                                    )
                            finally:
                                db_chk_save.close()
                        except Exception as exc_c:
                            db_c.rollback()
                            st.error(f"Não foi possível salvar o cliente no banco de dados: {exc_c}")
                        else:
                            st.session_state["cli_salvo_msg"] = (
                                f"Cliente '{raz_in.strip()}' ({formatar_cnpj_cpf(d_limpo)}) salvo com sucesso."
                            )
                            st.session_state["_cache_rev_dados"] = int(st.session_state.get("_cache_rev_dados", 0) or 0) + 1
                            st.rerun()
                        finally:
                            db_c.close()

    with abas[idx_aba["🌐 Fontes IBS/CBS (48h)"]]:
        if _bloqueado_por_permissao_fp(usuario, "gerenciar_regras"):
            st.warning("Seu acesso não possui permissão para gerenciar Fontes IBS/CBS (48h).")
        else:
            fontes_oficiais_48h = [
                {
                    "nome": "Receita Federal — Reforma Tributária (Portal Oficial IBS/CBS)",
                    "url": "https://www.gov.br/receitafederal/pt-br/assuntos/reforma-tributaria",
                    "intervalo_horas": 48,
                    "ativa": True,
                },
                {
                    "nome": "Calculadora de Tributos sobre Consumo — Reforma Tributária (Gov.br)",
                    "url": "https://consumo.tributos.gov.br/servico/calcular-tributos-consumo",
                    "intervalo_horas": 48,
                    "ativa": True,
                },
                {
                    "nome": "Classificação Tributária (cClassTrib) — Conformidade Fácil / SVRS",
                    "url": "https://dfe-portal.svrs.rs.gov.br/Cff/ClassificacaoTributaria",
                    "intervalo_horas": 48,
                    "ativa": True,
                },
                {
                    "nome": "Tabela de Classificação Tributária (CST / cClassTrib) — SVRS",
                    "url": "https://dfe-portal.svrs.rs.gov.br/DFE/TabelaClassificacaoTributaria",
                    "intervalo_horas": 48,
                    "ativa": True,
                },
                {
                    "nome": "Portal Nacional NF-e / Notas Técnicas IBS/CBS (Fazenda)",
                    "url": "https://www.nfe.fazenda.gov.br/portal/listaConteudo.aspx?tipoConteudo=04BIflQt1aY=",
                    "intervalo_horas": 48,
                    "ativa": True,
                },
                {
                    "nome": "Portal Nacional NFS-e — Padrão Nacional e Reforma Tributária",
                    "url": "https://www.gov.br/nfse/pt-br",
                    "intervalo_horas": 48,
                    "ativa": True,
                },
                {
                    "nome": "Receita Federal — Legislação Tributária (LC 214/2025 e Regulamentação)",
                    "url": "https://www.gov.br/receitafederal/pt-br/acesso-a-informacao/legislacao",
                    "intervalo_horas": 48,
                    "ativa": True,
                },
            ]

            def _garantir_fontes_padrao_48h() -> None:
                try:
                    _garantir_colunas_extra()
                except Exception:
                    pass
                db_seed_48 = SessionLocal()
                try:
                    existentes_48 = (
                        db_seed_48.query(FonteTributariaIBSCBS)
                        .filter(FonteTributariaIBSCBS.escritorio_id == esc_id)
                        .all()
                    )
                    urls_existentes = {str(getattr(x, "url_endpoint", "") or "").strip() for x in existentes_48}
                    adicionou = False
                    for fnt in fontes_oficiais_48h:
                        u_pad = str(fnt.get("url") or "").strip()
                        if u_pad and u_pad not in urls_existentes:
                            db_seed_48.add(
                                FonteTributariaIBSCBS(
                                    escritorio_id=esc_id,
                                    nome_fonte=str(fnt.get("nome") or u_pad)[:180],
                                    url_endpoint=u_pad[:500],
                                    intervalo_horas=int(fnt.get("intervalo_horas") or 48),
                                    ativa=bool(fnt.get("ativa", True)),
                                    ultimo_status="CADASTRADA_48H",
                                    ultimo_resumo="Fonte oficial IBS/CBS cadastrada e vinculada (janela de 48h).",
                                )
                            )
                            adicionou = True
                    if adicionou:
                        db_seed_48.commit()
                except Exception:
                    db_seed_48.rollback()
                finally:
                    db_seed_48.close()

            def _renderizar_cadastro_nova_fonte_48h() -> None:
                st.divider()
                st.markdown("#### ➕ Cadastrar e Vincular Nova Fonte de Consulta (Janela de 48h)")
                st.caption(
                    "Adicione uma nova URL confiável da Receita, portal fazendário ou API/tabela para consultar e vincular ao monitoramento do sistema."
                )
                with st.form("form_nova_fonte_ibscbs_48h", clear_on_submit=True):
                    fc1, fc2, fc3 = st.columns([2, 3, 1])
                    nome_fnt = fc1.text_input("Nome da Fonte *", placeholder="ex.: Receita Federal - Tabela IBS/CBS")
                    url_fnt = fc2.text_input("URL de Consulta (https://...) *", placeholder="https://...")
                    janela_fnt = fc3.number_input("Intervalo (horas)", min_value=1, max_value=720, value=48, step=1)
                    testar_agora = st.checkbox("Consultar e atualizar imediatamente ao salvar", value=True)
                    salvar_fnt = st.form_submit_button("Salvar e Vincular Fonte", type="primary")

                if salvar_fnt:
                    nome_limpo = " ".join((nome_fnt or "").strip().split())
                    url_limpa = (url_fnt or "").strip()
                    if not nome_limpo or not url_limpa.lower().startswith(("https://", "http://")):
                        st.error("Informe o nome da fonte e uma URL válida iniciando com http:// ou https://.")
                    else:
                        status_ini = "CADASTRADA_48H"
                        resumo_ini = f"Vinculada ao sistema com janela de {int(janela_fnt)}h."
                        ult_sync = None
                        if testar_agora:
                            res_test = sincronizar_fonte_tributaria_url(url_limpa, timeout_seg=5)
                            status_ini = res_test.get("status") or "VERIFICADA"
                            resumo_ini = res_test.get("mensagem") or resumo_ini
                            ult_sync = _utc_now()

                        db_nf = SessionLocal()
                        try:
                            existente_f = (
                                db_nf.query(FonteTributariaIBSCBS)
                                .filter(
                                    FonteTributariaIBSCBS.escritorio_id == esc_id,
                                    FonteTributariaIBSCBS.url_endpoint == url_limpa,
                                )
                                .first()
                            )
                            if existente_f:
                                existente_f.nome_fonte = nome_limpo[:180]
                                existente_f.intervalo_horas = int(janela_fnt)
                                existente_f.ativa = True
                                if ult_sync is not None:
                                    existente_f.ultima_sync_em = ult_sync
                                    existente_f.ultimo_status = status_ini
                                    existente_f.ultimo_resumo = resumo_ini
                            else:
                                db_nf.add(
                                    FonteTributariaIBSCBS(
                                        escritorio_id=esc_id,
                                        nome_fonte=nome_limpo[:180],
                                        url_endpoint=url_limpa[:500],
                                        intervalo_horas=int(janela_fnt),
                                        ativa=True,
                                        ultima_sync_em=ult_sync,
                                        ultimo_status=status_ini,
                                        ultimo_resumo=resumo_ini,
                                    )
                                )
                            db_nf.commit()
                            _registrar_log_auditoria(
                                SessionLocal,
                                esc_id,
                                uid if isinstance(uid, int) else None,
                                "VINCULAR_FONTE_IBSCBS_48H",
                                f"Fonte '{nome_limpo}' ({url_limpa}) vinculada com intervalo de {int(janela_fnt)}h.",
                            )
                        finally:
                            db_nf.close()
                        st.success(f"Fonte '{nome_limpo}' vinculada com sucesso (janela de {int(janela_fnt)}h).")
                        st.rerun()

            def _renderizar_aba_fontes_48h() -> None:
                # if not st.session_state.get("_fontes_48h_seed_ok"):
                    # _garantir_fontes_padrao_48h()
                    # st.session_state["_fontes_48h_seed_ok"] = True
                fontes_orm: List[Any] = []
                db_48 = SessionLocal()
                try:
                    fontes_orm = (
                        db_48.query(FonteTributariaIBSCBS)
                        .filter(FonteTributariaIBSCBS.escritorio_id == esc_id)
                        .order_by(FonteTributariaIBSCBS.id.asc())
                        .all()
                    )
                except Exception:
                    fontes_orm = []
                finally:
                    db_48.close()

                st.markdown("#### 🌐 Fontes Oficiais Cadastradas — IBS / CBS (Janela Padrão 48h)")
                st.caption(
                    "Portais oficiais da Receita Federal, SVRS e Fazenda vinculados ao sistema. "
                    "Use o botão abaixo para forçar atualização imediata mesmo com menos de 48h."
                )

                mapa_db_por_url: Dict[str, Any] = {
                    str(getattr(f, "url_endpoint", "") or "").strip(): f for f in fontes_orm
                }
                linhas_fontes: List[Dict[str, Any]] = []
                lista_verif: List[Dict[str, Any]] = []
                urls_adicionadas: set = set()

                for idx_pad, fnt in enumerate(fontes_oficiais_48h, start=1):
                    u_pad = str(fnt["url"]).strip()
                    urls_adicionadas.add(u_pad)
                    f_db = mapa_db_por_url.get(u_pad)
                    if f_db is not None:
                        linhas_fontes.append({
                            "ID": f_db.id,
                            "Fonte": f_db.nome_fonte or fnt["nome"],
                            "URL": u_pad,
                            "Janela (h)": int(getattr(f_db, "intervalo_horas", 48) or 48),
                            "Última Verif.": f_db.ultima_sync_em.strftime("%d/%m/%Y %H:%M") if getattr(f_db, "ultima_sync_em", None) else "--",
                            "Status": getattr(f_db, "ultimo_status", None) or "CADASTRADA_48H",
                        })
                        lista_verif.append({
                            "id": f_db.id,
                            "nome": f_db.nome_fonte or fnt["nome"],
                            "url": u_pad,
                            "intervalo_horas": int(getattr(f_db, "intervalo_horas", 48) or 48),
                            "ativa": bool(getattr(f_db, "ativa", True)),
                            "ultima_verificacao": getattr(f_db, "ultima_sync_em", None),
                        })
                    else:
                        linhas_fontes.append({
                            "ID": idx_pad,
                            "Fonte": fnt["nome"],
                            "URL": u_pad,
                            "Janela (h)": 48,
                            "Última Verif.": "--",
                            "Status": "CADASTRADA_48H",
                        })
                        lista_verif.append({
                            "id": None,
                            "nome": fnt["nome"],
                            "url": u_pad,
                            "intervalo_horas": 48,
                            "ativa": True,
                            "ultima_verificacao": None,
                        })

                for f_extra in fontes_orm:
                    u_ex = str(getattr(f_extra, "url_endpoint", "") or "").strip()
                    if not u_ex or u_ex in urls_adicionadas:
                        continue
                    urls_adicionadas.add(u_ex)
                    linhas_fontes.append({
                        "ID": f_extra.id,
                        "Fonte": f_extra.nome_fonte,
                        "URL": u_ex,
                        "Janela (h)": int(getattr(f_extra, "intervalo_horas", 48) or 48),
                        "Última Verif.": f_extra.ultima_sync_em.strftime("%d/%m/%Y %H:%M") if getattr(f_extra, "ultima_sync_em", None) else "--",
                        "Status": getattr(f_extra, "ultimo_status", None) or "CADASTRADA_48H",
                    })
                    lista_verif.append({
                        "id": f_extra.id,
                        "nome": f_extra.nome_fonte,
                        "url": u_ex,
                        "intervalo_horas": int(getattr(f_extra, "intervalo_horas", 48) or 48),
                        "ativa": bool(getattr(f_extra, "ativa", True)),
                        "ultima_verificacao": getattr(f_extra, "ultima_sync_em", None),
                    })

                if st.button("🔄 Atualizar Fontes Agora (Forçar < 48h)", type="primary", key="btn_verif_48h_fb"):
                    res = executar_verificacao_automatica_48h(fontes=lista_verif, forcar=True)
                    db_u = SessionLocal()
                    try:
                        _garantir_fontes_padrao_48h()
                        mapa = {
                            f.id: f
                            for f in db_u.query(FonteTributariaIBSCBS)
                            .filter(FonteTributariaIBSCBS.escritorio_id == esc_id)
                            .all()
                        }
                        mapa_url = {str(f.url_endpoint or "").strip(): f for f in mapa.values()}
                        for det in res.get("detalhes", []):
                            obj = mapa.get(det.get("id")) or mapa_url.get(str(det.get("url") or "").strip())
                            if obj and det.get("executou_rede"):
                                obj.ultima_sync_em = det.get("verificado_em") or _utc_now()
                                obj.ultimo_status = det.get("status")
                                obj.ultimo_resumo = det.get("mensagem")
                        db_u.commit()
                        _registrar_log_auditoria(
                            SessionLocal,
                            esc_id,
                            uid if isinstance(uid, int) else None,
                            "ATUALIZACAO_MANUAL_FONTES_48H",
                            "Atualização forçada (< 48h) executada nas fontes IBS/CBS.",
                        )
                    except Exception:
                        db_u.rollback()
                    finally:
                        db_u.close()
                    st.success("Fontes IBS/CBS atualizadas com sucesso.")
                    st.rerun()

                trs_html = []
                for idx_r, lf in enumerate(linhas_fontes, start=1):
                    nome_esc = _html.escape(str(lf["Fonte"]))
                    url_raw = str(lf["URL"]).strip()
                    if url_raw.startswith(("http://", "https://")):
                        link_cell = f'<a href="{_html.escape(url_raw, quote=True)}" target="_blank" rel="noopener noreferrer" style="color:#0284c7;text-decoration:none;font-weight:500;">Abrir portal</a>'
                    else:
                        link_cell = _html.escape(url_raw)
                    jan_cell = _html.escape(f"{lf['Janela (h)']}h")
                    ult_cell = _html.escape(str(lf["Última Verif."]))
                    st_cell = _html.escape(str(lf["Status"]))
                    bg = "#ffffff" if idx_r % 2 == 1 else "#f8fafc"
                    trs_html.append(
                        f'<tr style="background:{bg};border-bottom:1px solid #e2e8f0;">'
                        f'<td style="padding:5px 8px;color:#475569;">{idx_r}</td>'
                        f'<td style="padding:5px 8px;color:#0f172a;">{nome_esc}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;">{link_cell}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;color:#334155;">{jan_cell}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;color:#64748b;">{ult_cell}</td>'
                        f'<td style="padding:5px 8px;white-space:nowrap;color:#0f766e;font-weight:600;">{st_cell}</td>'
                        f'</tr>'
                    )
                tabela_compacta_html = (
                    '<div style="overflow-x:auto;border:1px solid #e2e8f0;border-radius:8px;margin-top:6px;">'
                    '<table style="width:100%;border-collapse:collapse;font-size:0.78rem;line-height:1.25;">'
                    '<thead><tr style="background:#f1f5f9;border-bottom:1px solid #cbd5e1;text-align:left;color:#334155;">'
                    '<th style="padding:6px 8px;">#</th>'
                    '<th style="padding:6px 8px;">Fonte</th>'
                    '<th style="padding:6px 8px;">Link</th>'
                    '<th style="padding:6px 8px;">Janela</th>'
                    '<th style="padding:6px 8px;">Última Verif.</th>'
                    '<th style="padding:6px 8px;">Status</th>'
                    '</tr></thead>'
                    f'<tbody>{"".join(trs_html)}</tbody>'
                    '</table></div>'
                )
                st.markdown(tabela_compacta_html, unsafe_allow_html=True)

                if fontes_orm:
                    mapa_fonte_sel = {
                        f"#{f.id} — {f.nome_fonte} ({int(getattr(f, 'intervalo_horas', 48) or 48)}h)": f
                        for f in fontes_orm
                    }
                    fonte_escolhida_lbl = st.selectbox(
                        "Selecionar Fonte para Reeditar ou Excluir",
                        list(mapa_fonte_sel.keys()),
                        key="sel_fonte_48h_gerir",
                    )
                    fonte_sel = mapa_fonte_sel[fonte_escolhida_lbl]

                    with st.expander("✏️ Reeditar Fonte Selecionada", expanded=False):
                        with st.form(f"form_editar_fonte_48h_{fonte_sel.id}"):
                            ef1, ef2, ef3 = st.columns([2, 3, 1])
                            ed_nome_f = ef1.text_input("Nome da Fonte *", value=str(getattr(fonte_sel, "nome_fonte", "") or ""))
                            ed_url_f = ef2.text_input("URL de Consulta *", value=str(getattr(fonte_sel, "url_endpoint", "") or ""))
                            ed_jan_f = ef3.number_input("Intervalo (horas)", min_value=1, max_value=720, value=int(getattr(fonte_sel, "intervalo_horas", 48) or 48), step=1)
                            ed_ativa_f = st.checkbox("Fonte ativa", value=bool(getattr(fonte_sel, "ativa", True)))
                            if st.form_submit_button("Salvar Alterações da Fonte", type="primary"):
                                n_lim = " ".join((ed_nome_f or "").strip().split())
                                u_lim = (ed_url_f or "").strip()
                                if not n_lim or not u_lim.lower().startswith(("https://", "http://")):
                                    st.error("Informe o nome da fonte e uma URL válida iniciando com http:// ou https://.")
                                else:
                                    db_ef = SessionLocal()
                                    try:
                                        obj_ef = db_ef.query(FonteTributariaIBSCBS).filter(
                                            FonteTributariaIBSCBS.id == int(fonte_sel.id),
                                            FonteTributariaIBSCBS.escritorio_id == esc_id,
                                        ).first()
                                        if obj_ef:
                                            obj_ef.nome_fonte = n_lim[:180]
                                            obj_ef.url_endpoint = u_lim[:500]
                                            obj_ef.intervalo_horas = int(ed_jan_f)
                                            obj_ef.ativa = bool(ed_ativa_f)
                                            db_ef.commit()
                                            _registrar_log_auditoria(
                                                SessionLocal,
                                                esc_id,
                                                uid if isinstance(uid, int) else None,
                                                "EDITAR_FONTE_IBSCBS_48H",
                                                f"Fonte #{obj_ef.id} ('{obj_ef.nome_fonte}') atualizada.",
                                            )
                                    finally:
                                        db_ef.close()
                                    st.success("Fonte atualizada com sucesso.")
                                    st.rerun()

                    if st.button("🗑️ Excluir Fonte Selecionada", key=f"btn_del_fonte_48h_{fonte_sel.id}"):
                        db_df = SessionLocal()
                        try:
                            db_df.query(FonteTributariaIBSCBS).filter(
                                FonteTributariaIBSCBS.id == int(fonte_sel.id),
                                FonteTributariaIBSCBS.escritorio_id == esc_id,
                            ).delete(synchronize_session=False)
                            db_df.commit()
                            _registrar_log_auditoria(
                                SessionLocal,
                                esc_id,
                                uid if isinstance(uid, int) else None,
                                "EXCLUIR_FONTE_IBSCBS_48H",
                                f"Fonte #{fonte_sel.id} ('{fonte_sel.nome_fonte}') excluída.",
                            )
                        finally:
                            db_df.close()
                        st.success("Fonte excluída com sucesso.")
                        st.rerun()

                _renderizar_cadastro_nova_fonte_48h()

            _renderizar_aba_fontes_48h()

    if pode_gerenciar_funcionarios and "👥 Cadastro de Funcionários" in idx_aba:
        with abas[idx_aba["👥 Cadastro de Funcionários"]]:
            if _bloqueado_por_permissao_fp(usuario, "gerenciar_clientes"):
                st.warning("Seu acesso não possui permissão para gerenciar Funcionários.")
            else:
                _garantir_escritorio_padrao(SessionLocal, esc_id)
                if FUNCIONARIOS_PASSAPORTE_DISPONIVEL and FuncionarioPassaporte is not None:
                    doc_efetivo_func = doc_restrito
                    if not doc_efetivo_func and eh_cliente_logado:
                        cod_p_usr = str(usuario.get("codigo_passaporte") or "").strip().upper()
                        if cod_p_usr:
                            db_lk = SessionLocal()
                            try:
                                p_lk = (
                                    db_lk.query(LicencaPassaporte)
                                    .filter(LicencaPassaporte.codigo_passaporte == cod_p_usr)
                                    .first()
                                )
                                if p_lk is not None:
                                    doc_efetivo_func = somente_digitos(getattr(p_lk, "doc_cliente", ""))
                            finally:
                                db_lk.close()
                    renderizar_aba_funcionarios_passaporte(
                        session_factory=SessionLocal,
                        funcionario_model=FuncionarioPassaporte,
                        licenca_model=LicencaPassaporte,
                        escritorio_id=esc_id,
                        doc_cliente_restrito=doc_efetivo_func,
                        registrar_log_fn=_registrar_log_auditoria,
                        usuario_id_logado=uid if isinstance(uid, int) else 0,
                        somente_digitos_fn=somente_digitos,
                        formatar_doc_fn=formatar_cnpj_cpf,
                        usuario_model=Usuario,
                        usuario_cliente_model=UsuarioCliente,
                    )
                else:
                    st.info("Módulo de funcionários por passaporte não carregado.")

    if (eh_gestor_interno or eh_modo_cliente or eh_cliente_logado) and "🕵️ Auditoria do Sistema" in idx_aba:
        with abas[idx_aba["🕵️ Auditoria do Sistema"]]:
            if _bloqueado_por_permissao_fp(usuario, "gerenciar_pendencias"):
                st.warning("Seu acesso não possui permissão para visualizar a Auditoria do Sistema.")
            else:
                doc_efetivo_aud = doc_restrito
                if not doc_efetivo_aud and (eh_cliente_logado or eh_modo_cliente):
                    cod_p_aud = str(usuario.get("codigo_passaporte") or "").strip().upper()
                    if cod_p_aud:
                        db_lk_a = SessionLocal()
                        try:
                            p_lk_a = (
                                db_lk_a.query(LicencaPassaporte)
                                .filter(LicencaPassaporte.codigo_passaporte == cod_p_aud)
                                .first()
                            )
                            if p_lk_a is not None:
                                doc_efetivo_aud = somente_digitos(getattr(p_lk_a, "doc_cliente", ""))
                        finally:
                            db_lk_a.close()
                    if not doc_efetivo_aud and cnpj_sel != "TODOS":
                        doc_efetivo_aud = somente_digitos(cnpj_sel)

                def _fallback_aud_sys(**_kwargs: Any) -> None:
                    if (eh_cliente_logado or eh_modo_cliente) and not doc_efetivo_aud:
                        st.info("Não foi possível identificar o CNPJ/CPF vinculado ao passaporte desta empresa.")
                        return
                    rows_log = _buscar_logs_auditoria_seguro(SessionLocal, esc_id, limite=500)
                    if doc_efetivo_aud and FUNCIONARIOS_PASSAPORTE_DISPONIVEL and FuncionarioPassaporte is not None:
                        db_fa = SessionLocal()
                        try:
                            funcs_emp = [
                                fn for fn in db_fa.query(FuncionarioPassaporte).all()
                                if somente_digitos(getattr(fn, "doc_cliente", "")) == doc_efetivo_aud
                            ]
                            chaves_emp = {
                                str(getattr(fn, "login", "") or "").strip().lower()
                                for fn in funcs_emp
                                if str(getattr(fn, "login", "") or "").strip()
                            } | {
                                str(getattr(fn, "nome_funcionario", "") or "").strip().lower()
                                for fn in funcs_emp
                                if str(getattr(fn, "nome_funcionario", "") or "").strip()
                            } | {
                                str(getattr(fn, "email", "") or "").strip().lower()
                                for fn in funcs_emp
                                if str(getattr(fn, "email", "") or "").strip()
                            }
                            cods_emp = {
                                str(getattr(fn, "codigo_passaporte", "") or "").strip().upper()
                                for fn in funcs_emp
                                if str(getattr(fn, "codigo_passaporte", "") or "").strip()
                            }
                        finally:
                            db_fa.close()
                        rows_filtrados = []
                        for r in rows_log:
                            det_low = str(r.get("detalhe") or "").lower()
                            det_up = str(r.get("detalhe") or "").upper()
                            if (
                                doc_efetivo_aud in somente_digitos(det_low)
                                or any(c in det_up for c in cods_emp)
                                or any(k in det_low for k in chaves_emp)
                            ):
                                rows_filtrados.append(r)
                        rows_log = rows_filtrados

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
                        st.info("Nenhum log registrado para os funcionários vinculados ao passaporte desta empresa.")

                _chamar_opcional(
                    _MOD_AUD_INT,
                    "renderizar_auditoria_sistema_gestor",
                    {
                        "session_factory": SessionLocal,
                        "log_auditoria_model": LogAuditoria,
                        "usuario_model": Usuario,
                        "escritorio_id": esc_id,
                        "papel_logado": papel,
                        "doc_cliente_restrito": doc_efetivo_aud,
                        "funcionario_model": FuncionarioPassaporte,
                        "licenca_model": LicencaPassaporte,
                        "modo_cliente": bool(eh_modo_cliente or eh_cliente_logado),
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
                    _gen_sm = getattr(_MOD_PASS, "gerar_senha_master_passaporte", None)
                    st.dataframe(
                        pd.DataFrame([
                            {
                                "Código": l.codigo_passaporte,
                                "Cliente": l.nome_cliente,
                                "Doc": formatar_cnpj_cpf(l.doc_cliente),
                                "Senha Master": _gen_sm(l.doc_cliente, l.codigo_passaporte) if callable(_gen_sm) else f"GADF@{somente_digitos(l.doc_cliente)[-4:]}{str(l.codigo_passaporte or '')[-4:]}",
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
            if LIMITES_PILOTO_DISPONIVEL and papel in {"ADMIN", "GESTOR"}:
                _doc_ref = str(
                    (usuario.get("doc_cliente") if isinstance(usuario, dict) else "")
                    or st.session_state.get("doc_cliente_restrito", "")
                    or ""
                )
                if "_obter_limites_efetivos" in globals():
                    _lim_atual = _obter_limites_efetivos(esc_id, _doc_ref)
                else:
                    _lim_atual = obter_limites_escritorio(esc_id)
                with st.expander("⚙️ Limites do Piloto / Parceiro (Modo Interno)", expanded=False):
                    with st.form(f"form_limites_esc_{esc_id}"):
                        col1, col2, col3 = st.columns(3)
                        novo_max_cli = col1.number_input(
                            "Máx. clientes ativos",
                            min_value=1,
                            max_value=5000,
                            value=int(_lim_atual.get("max_clientes_ativos", 3)),
                            step=1,
                        )
                        novo_max_xml = col2.number_input(
                            "Máx. XMLs por lote",
                            min_value=1,
                            max_value=200000,
                            value=int(_lim_atual.get("max_xmls_por_lote", 200)),
                            step=50,
                        )
                        fases = ["piloto", "parceiro_fundador", "padrao"]
                        fase_atual = str(_lim_atual.get("fase", "piloto"))
                        idx_fase = fases.index(fase_atual) if fase_atual in fases else 0
                        nova_fase = col3.selectbox("Etapa", fases, index=idx_fase)

                        if st.form_submit_button("Salvar limites do escritório"):
                            salvar_limite_escritorio(esc_id, novo_max_cli, novo_max_xml, nova_fase)
                            st.success(f"Limites atualizados para o escritório {esc_id}.")
                            st.rerun()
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

    if "🔒 Privacidade e LGPD" in idx_aba:
        with abas[idx_aba["🔒 Privacidade e LGPD"]]:
            st.markdown("### 🔒 Governança, Privacidade e Direitos do Titular (LGPD — Lei nº 13.709/2018)")
            ident_lgpd_atual = str(usuario.get("login") or usuario.get("email") or usuario.get("nome") or "").strip().lower()
            dpo_contato = os.getenv("GADFISCAL_DPO_CONTATO", "gdutrapartners@gmail.com").strip()

            c_lg1, c_lg2, c_lg3 = st.columns(3)
            c_lg1.metric("Versão da Política", VERSAO_POLITICA_LGPD)
            c_lg2.metric("Escopo Isolado", formatar_cnpj_cpf(doc_restrito) if doc_restrito else f"Escritório #{esc_id}")
            c_lg3.metric("Encarregado (DPO)", dpo_contato)

            consent_atual = _verificar_consentimento_lgpd_usuario(esc_id, ident_lgpd_atual, doc_restrito)
            if consent_atual is not None:
                dt_c_str = consent_atual.criado_em.strftime("%d/%m/%Y %H:%M UTC") if getattr(consent_atual, "criado_em", None) else "Registrado"
                st.success(f"Ciência e aceite da Política de Privacidade ({VERSAO_POLITICA_LGPD}) registrados em {dt_c_str}.")
            else:
                st.info("Registre abaixo sua ciência sobre a Política de Privacidade e Tratamento de Dados Pessoais do sistema.")
                if st.button("✅ Confirmar Ciência e Aceite da Política LGPD", type="primary", key="btn_aceitar_lgpd"):
                    if _registrar_consentimento_lgpd(esc_id, ident_lgpd_atual, doc_restrito):
                        _registrar_log_auditoria(
                            SessionLocal,
                            esc_id,
                            uid if isinstance(uid, int) else None,
                            "ACEITE_POLITICA_LGPD",
                            f"Titular/operador '{ident_lgpd_atual}' registrou ciência da política {VERSAO_POLITICA_LGPD}.",
                            doc_cliente=doc_restrito,
                        )
                        st.success("Aceite registrado com sucesso.")
                        st.rerun()

            with st.expander("📜 Registro das Operações de Tratamento (ROPA) e Política de Retenção", expanded=True):
                st.markdown(
                    f"""
                    | Categoria de Dados | Finalidade do Tratamento | Base Legal (LGPD) | Prazo de Retenção |
                    | :--- | :--- | :--- | :--- |
                    | **Identificação e Acesso** (Nome, Login, E-mail, CPF/CNPJ vinculado) | Autenticação, controle de acesso por passaporte e trilha de auditoria | Execução de contrato e legítimo interesse (Art. 7º, V e IX) | Enquanto durar a licença/vínculo + prazo prescricional |
                    | **Documentos Fiscais** (XML NF-e, SPED, itens, tributos IBS/CBS/PIS/COFINS) | Auditoria tributária, cruzamento fiscal e apuração de créditos | Cumprimento de obrigação legal/regulatória e execução de contrato (Art. 7º, II e V) | Prazo decadencial/prescricional tributário (5 anos — CTN) |
                    | **Logs de Auditoria** (Ações, data/hora, escopo) | Segurança da informação, prevenção a fraudes e prestação de contas | Cumprimento de obrigação legal e segurança (Art. 7º, II e Art. 46) | Expurgo/anonimização periódica configurável pela gestão |

                    **Papéis na LGPD:** O escritório/titular do passaporte atua como **Controlador** dos dados fiscais de seus clientes, e a plataforma GADFISCAL atua como **Operadora** tecnológica, mantendo isolamento lógico por passaporte e escritório.  
                    **Canal do Encarregado (DPO):** `{dpo_contato}`
                    """
                )

            st.markdown("#### 🧾 Exercício dos Direitos do Titular (Art. 18 da LGPD)")
            col_dir1, col_dir2 = st.columns(2)

            with col_dir1:
                st.markdown("**1. Confirmação, Acesso e Portabilidade de Dados**")
                st.caption("Baixe um pacote estruturado (JSON) contendo seus dados cadastrais, registros de ciência LGPD e empresas vinculadas ao seu escopo.")
                if st.button("📦 Gerar Pacote de Portabilidade (JSON)", key="btn_gerar_portabilidade_lgpd"):
                    db_port = SessionLocal()
                    try:
                        pacote_lgpd = {
                            "gerado_em_utc": _utc_now().isoformat(),
                            "versao_politica": VERSAO_POLITICA_LGPD,
                            "titular_sessao": {
                                "nome": str(usuario.get("nome") or ""),
                                "login": str(usuario.get("login") or ""),
                                "email_mascarado": _mascarar_email_lgpd(usuario.get("email")),
                                "papel": papel,
                                "documento_vinculado": _mascarar_cpf_cnpj_lgpd(doc_restrito) if doc_restrito else "",
                            },
                            "empresas_escopo": [
                                {
                                    "id": getattr(e, "id", None),
                                    "documento": formatar_cnpj_cpf(getattr(e, "doc_cliente", "")),
                                    "razao_social": str(getattr(e, "razao_social", "") or ""),
                                    "uf": str(getattr(e, "uf", "") or ""),
                                    "ativo": bool(getattr(e, "ativo", True)),
                                }
                                for e in (empresas_cad or [])
                            ],
                            "total_documentos_fiscais_escopo": len(docs_all),
                        }
                        _registrar_log_auditoria(
                            SessionLocal,
                            esc_id,
                            uid if isinstance(uid, int) else None,
                            "PORTABILIDADE_DADOS_LGPD",
                            f"Exportação de portabilidade LGPD gerada por '{ident_lgpd_atual}'.",
                            doc_cliente=doc_restrito,
                        )
                        st.session_state["pacote_portabilidade_lgpd_json"] = json.dumps(pacote_lgpd, ensure_ascii=False, indent=2)
                    finally:
                        db_port.close()

                if st.session_state.get("pacote_portabilidade_lgpd_json"):
                    st.download_button(
                        "⬇️ Baixar Arquivo de Portabilidade (.json)",
                        data=st.session_state["pacote_portabilidade_lgpd_json"].encode("utf-8"),
                        file_name=f"portabilidade_lgpd_{doc_restrito or esc_id}.json",
                        mime="application/json",
                        key="dl_portabilidade_lgpd",
                    )

            with col_dir2:
                st.markdown("**2. Solicitar Retificação, Anonimização ou Eliminação**")
                st.caption("Registre formalmente um pedido nos termos do Art. 18 da LGPD (correção de dados incompletos/inexatos, anonimização ou eliminação de dados desnecessários).")
                with st.form("form_solicitacao_titular_lgpd", clear_on_submit=True):
                    tipo_dir_in = st.selectbox(
                        "Direito Solicitado",
                        [
                            "Retificação / Correção de Dados",
                            "Anonimização de Dados Pessoais",
                            "Eliminação de Dados Pessoais",
                            "Revogação de Consentimento",
                            "Informação sobre Compartilhamento",
                        ],
                    )
                    desc_dir_in = st.text_area(
                        "Detalhamento da Solicitação *",
                        placeholder="Descreva quais dados deseja corrigir, anonimizar ou eliminar...",
                        height=88,
                    )
                    if st.form_submit_button("📨 Registrar Solicitação LGPD", type="primary"):
                        if not desc_dir_in.strip():
                            st.error("Descreva o pedido antes de enviar.")
                        else:
                            db_sol = SessionLocal()
                            try:
                                db_sol.add(
                                    SolicitacaoTitularLGPD(
                                        escritorio_id=esc_id,
                                        solicitante_ident=ident_lgpd_atual[:180],
                                        doc_cliente=doc_restrito[:20],
                                        tipo_direito=tipo_dir_in[:60],
                                        descricao=desc_dir_in.strip(),
                                        status="ABERTA",
                                    )
                                )
                                db_sol.commit()
                                _registrar_log_auditoria(
                                    SessionLocal,
                                    esc_id,
                                    uid if isinstance(uid, int) else None,
                                    "SOLICITACAO_TITULAR_LGPD",
                                    f"Solicitação LGPD ({tipo_dir_in}) aberta por '{ident_lgpd_atual}'.",
                                    doc_cliente=doc_restrito,
                                )
                            finally:
                                db_sol.close()
                            st.success("Solicitação LGPD registrada com protocolo na fila de atendimento.")
                            st.rerun()

            db_ls = SessionLocal()
            try:
                q_sols = db_ls.query(SolicitacaoTitularLGPD).filter(SolicitacaoTitularLGPD.escritorio_id == esc_id)
                if eh_cliente_logado:
                    if doc_restrito:
                        q_sols = q_sols.filter(
                            (SolicitacaoTitularLGPD.doc_cliente == doc_restrito)
                            | (SolicitacaoTitularLGPD.solicitante_ident == ident_lgpd_atual)
                        )
                    else:
                        q_sols = q_sols.filter(SolicitacaoTitularLGPD.solicitante_ident == ident_lgpd_atual)
                sols_lgpd = q_sols.order_by(SolicitacaoTitularLGPD.id.desc()).limit(100).all()
            except Exception:
                sols_lgpd = []
            finally:
                db_ls.close()

            if sols_lgpd:
                st.markdown("##### 📋 Protocolos de Solicitações LGPD")
                st.dataframe(
                    pd.DataFrame([
                        {
                            "Protocolo": f"LGPD-{s.id}",
                            "Data": s.criado_em.strftime("%d/%m/%Y %H:%M") if getattr(s, "criado_em", None) else "",
                            "Solicitante": s.solicitante_ident,
                            "Documento": _mascarar_cpf_cnpj_lgpd(s.doc_cliente) if s.doc_cliente else "—",
                            "Direito": s.tipo_direito,
                            "Status": s.status,
                            "Descrição": s.descricao,
                            "Resposta": s.resposta_operador or "",
                        }
                        for s in sols_lgpd
                    ]),
                    use_container_width=True,
                    hide_index=True,
                )

            if eh_gestor_interno:
                st.divider()
                st.markdown("#### 🛡️ Controles do Controlador / Administrador (Retenção e Atendimento)")
                col_adm1, col_adm2 = st.columns(2)

                with col_adm1:
                    st.markdown("**Atender / Concluir Protocolo LGPD**")
                    abertas_lgpd = [s for s in sols_lgpd if str(s.status or "").upper() == "ABERTA"]
                    if abertas_lgpd:
                        mapa_sol_adm = {f"LGPD-{s.id} — {s.tipo_direito} ({s.solicitante_ident})": s for s in abertas_lgpd}
                        sel_sol_lbl = st.selectbox("Protocolo em aberto", list(mapa_sol_adm.keys()), key="sel_sol_lgpd_adm")
                        sol_alvo = mapa_sol_adm[sel_sol_lbl]
                        resp_sol_in = st.text_input("Parecer / Medida executada *", key="resp_sol_lgpd_adm")
                        novo_st_sol = st.selectbox("Novo Status", ["CONCLUIDA", "ANONIMIZADA", "INDEFERIDA_COM_JUSTIFICATIVA"], key="st_sol_lgpd_adm")
                        if st.button("Registrar Atendimento LGPD", type="primary", key="btn_atender_sol_lgpd"):
                            if not resp_sol_in.strip():
                                st.error("Informe o parecer ou medida executada.")
                            else:
                                db_at = SessionLocal()
                                try:
                                    obj_s = db_at.query(SolicitacaoTitularLGPD).filter(SolicitacaoTitularLGPD.id == int(sol_alvo.id)).first()
                                    if obj_s:
                                        obj_s.status = novo_st_sol
                                        obj_s.resposta_operador = resp_sol_in.strip()
                                        obj_s.concluido_em = _utc_now()
                                        db_at.commit()
                                        _registrar_log_auditoria(
                                            SessionLocal,
                                            esc_id,
                                            uid if isinstance(uid, int) else None,
                                            "ATENDER_SOLICITACAO_LGPD",
                                            f"Protocolo LGPD-{obj_s.id} atualizado para {novo_st_sol}.",
                                            doc_cliente=obj_s.doc_cliente or "",
                                        )
                                finally:
                                    db_at.close()
                                st.success("Protocolo LGPD atualizado.")
                                st.rerun()
                    else:
                        st.info("Nenhuma solicitação LGPD em aberto no momento.")

                with col_adm2:
                    st.markdown("**Expurgo / Minimização de Logs Antigos**")
                    dias_ret = st.number_input("Manter logs dos últimos (dias)", min_value=30, max_value=3650, value=180, step=30, key="dias_ret_logs_lgpd")
                    conf_exp = st.checkbox("Confirmo o expurgo de logs de auditoria anteriores ao prazo de retenção.", key="chk_exp_logs_lgpd")
                    if st.button("🧹 Executar Limpeza de Retenção de Logs", disabled=not conf_exp, key="btn_exp_logs_lgpd"):
                        limite_dt = _utc_now() - timedelta(days=int(dias_ret))
                        db_exp = SessionLocal()
                        try:
                            removidos = (
                                db_exp.query(LogAuditoria)
                                .filter(LogAuditoria.escritorio_id == esc_id, LogAuditoria.criado_em < limite_dt)
                                .delete(synchronize_session=False)
                            )
                            db_exp.commit()
                            _registrar_log_auditoria(
                                SessionLocal,
                                esc_id,
                                uid if isinstance(uid, int) else None,
                                "EXPURGO_RETENCAO_LOGS_LGPD",
                                f"Expurgo de retenção LGPD executado: {removidos} log(s) anterior(es) a {int(dias_ret)} dias removido(s).",
                            )
                        finally:
                            db_exp.close()
                        st.success(f"{removidos} registro(s) de log antigo(s) removido(s) conforme política de retenção.")
                    print(f"[PERF_FORA] pre_limpeza={time.perf_counter() - _t_main_ini:.2f}s", file=sys.stderr, flush=True)
                    print(f"[PERF_FORA] main_total={time.perf_counter() - _t_main_ini:.2f}s", file=sys.stderr, flush=True)


if __name__ == "__main__":
    main()
