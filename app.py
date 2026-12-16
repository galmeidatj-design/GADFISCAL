import hashlib
import hmac
import html as _html
import importlib
import inspect
import io
import json
import os
import re
import sys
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
    from tabela_simples_cnae import TABELA_CNAE_SIMPLES_RAW, buscar_cnae_simples, formatar_cnae
    TABELA_SIMPLES_DISPONIVEL = True
except Exception:
    TABELA_CNAE_SIMPLES_RAW = []
    TABELA_SIMPLES_DISPONIVEL = False

try:
    import openpyxl
    OPENPYXL_AVAILABLE = True
except Exception:
    openpyxl = None
    OPENPYXL_AVAILABLE = False

try:
    from exclusao_lote import excluir_lote_definitivamente as _excluir_lote_definitivamente
    EXCLUSAO_LOTE_MODULO_DISPONIVEL = True
except Exception:
    try:
        import importlib.util as _ilu_el
        _el_path = Path(__file__).resolve().parent / "exclusao_lote.py"
        if _el_path.exists():
            _spec_el = _ilu_el.spec_from_file_location("exclusao_lote_mod", str(_el_path))
            _mod_el = _ilu_el.module_from_spec(_spec_el)
            _spec_el.loader.exec_module(_mod_el)
            _excluir_lote_definitivamente = _mod_el.excluir_lote_definitivamente
            EXCLUSAO_LOTE_MODULO_DISPONIVEL = callable(_excluir_lote_definitivamente)
        else:
            _excluir_lote_definitivamente = None
            EXCLUSAO_LOTE_MODULO_DISPONIVEL = False
    except Exception:
        _excluir_lote_definitivamente = None
        EXCLUSAO_LOTE_MODULO_DISPONIVEL = False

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
        import importlib.util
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
    engine_kwargs["pool_size"] = 5
    engine_kwargs["max_overflow"] = 10

engine = create_engine(DATABASE_URL, **engine_kwargs)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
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


_DB_INICIALIZADO_SESSAO = False
try:
    if not _DB_INICIALIZADO_SESSAO:
        init_db_e_seed()
        _DB_INICIALIZADO_SESSAO = True
except Exception:
    pass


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
            .limit(
