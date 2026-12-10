from datetime import datetime, timedelta, timezone
from decimal import Decimal, ROUND_HALF_UP
import hashlib
import hmac
import io
import json
import os
import re
import unicodedata
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import quote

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
    or_,
    text,
)
from sqlalchemy.orm import declarative_base, defer, sessionmaker
import streamlit as st

_HAS_UC_MOD = False
for _uc_mod_name in ("usuarios_cliente", "usuarios_cliente_3", "usuarios_cliente_2"):
    try:
        _uc_mod = __import__(_uc_mod_name)
        _uc_autenticar_vinculado = getattr(_uc_mod, "autenticar_usuario_vinculado")
        _uc_criar_modelo = getattr(_uc_mod, "criar_modelo_usuario_cliente")
        _uc_renderizar_aba_empresa = getattr(_uc_mod, "renderizar_aba_usuarios_empresa")
        _uc_sincronizar_gestor = getattr(_uc_mod, "sincronizar_gestor_inicial_cnpj")
        _HAS_UC_MOD = True
        break
    except Exception:
        continue

try:
    from passaportes import (
        criar_modelos_passaporte as _pass_criar_modelos,
        hash_credencial_passaporte as _pass_hash_cred,
        renderizar_aba_passaportes_mensalidades as _pass_renderizar_aba,
        renderizar_fluxo_acesso_cliente as _pass_renderizar_fluxo,
        renderizar_secao_troca_senha_cliente as _pass_renderizar_troca_senha,
        verificar_passaporte_cliente as _pass_verificar_cliente,
    )
    _HAS_PASS_MOD = True
except Exception:
    _HAS_PASS_MOD = False

try:
    from ibs_cbs_monitor_48h import (
        renderizar_painel_ibscbs_48h as _mon48_renderizar_painel,
        sincronizacao_automatica_48h_silenciosa as _mon48_sync_silenciosa,
    )
    _HAS_MON48_MOD = True
except Exception:
    _HAS_MON48_MOD = False

try:
    from cadastro_clientes_passaporte_3 import (
        renderizar_cadastro_clientes_e_passaporte as _cli_pass_renderizar,
    )
    _HAS_CLIPASS_MOD = True
except Exception:
    _HAS_CLIPASS_MOD = False

from auditoria_ibs_cbs_48h_2 import (
    TOLERANCIA_DECIMAL,
    URLS_PADRAO_IBSCBS,
    avaliar_classificacao_item_ibs_cbs,
    consultar_classificacao_ibs_cbs,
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
    sincronizar_fonte_tributaria_url,
    somente_digitos,
    to_decimal,
)


def _eh_modo_cliente_url() -> bool:
    try:
        qp = st.query_params
        val = str(qp.get("modo", "") or "").strip().lower()
        return val in {"cliente", "client"}
    except Exception:
        return False


def _ocultar_chrome_streamlit_cliente(ativo: bool) -> None:
    if not ativo:
        return
    st.markdown(
        """
        <style>
        [data-testid="stToolbar"],
        [data-testid="stDecoration"],
        [data-testid="stStatusWidget"],
        [data-testid="stAppDeployButton"],
        [data-testid="manage-app-button"],
        .stDeployButton,
        #MainMenu,
        header,
        footer {
            display: none !important;
            visibility: hidden !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _env_bool(nome: str, padrao: bool = False) -> bool:
    raw = str(os.getenv(nome, "")).strip().lower()
    if not raw:
        return padrao
    return raw in {"1", "true", "sim", "yes", "on"}


def _resolver_database_url() -> str:
    url = ""
    try:
        if hasattr(st, "secrets") and "DATABASE_URL" in st.secrets:
            url = str(st.secrets["DATABASE_URL"] or "").strip()
    except Exception:
        url = ""
    if not url:
        url = str(os.getenv("DATABASE_URL", "") or "").strip()
    if not url:
        raise RuntimeError(
            "DATABASE_URL não configurada. Defina DATABASE_URL apontando para PostgreSQL (ex.: postgresql://usuario:senha@host:5432/gadfiscal)."
        )
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://") :]
    if "sqlite" in url.lower():
        raise RuntimeError("SQLite não é permitido no GADFISCAL. Configure uma conexão PostgreSQL válida em DATABASE_URL.")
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
        "GADFISCAL_AUTH_SALT não configurada. Defina GADFISCAL_AUTH_SALT com um segredo forte no ambiente/secrets."
    )


DATABASE_URL = _resolver_database_url()
AUTH_SALT = _resolver_auth_salt()
EXIGIR_SENHA_GESTOR_LOTE = True if _env_bool("GADFISCAL_FORCE_SENHA_EXCLUSAO", True) else _env_bool(
    "GADFISCAL_EXIGIR_SENHA_GESTOR_LOTE", True
)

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


class LicencaPassaporte(Base):
    __tablename__ = "licencas_passaportes"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    codigo_passaporte = Column(String(60), unique=True, nullable=False, index=True)
    doc_cliente = Column(String(20), nullable=False, index=True)
    nome_cliente = Column(String(220), nullable=False)
    plano_nome = Column(String(120), default="Mensal Essencial", nullable=False)
    valor_mensalidade = Column(Float, default=299.0, nullable=False)
    dia_vencimento = Column(Integer, default=10, nullable=False)
    status = Column(String(30), default="ATIVA", nullable=False, index=True)
    data_inicio = Column(DateTime, default=_utc_now, nullable=False)
    data_validade = Column(DateTime, nullable=False)
    observacao = Column(Text, nullable=True)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


class FaturaMensalidade(Base):
    __tablename__ = "faturas_mensalidades"
    id = Column(Integer, primary_key=True)
    escritorio_id = Column(Integer, ForeignKey("escritorios.id"), nullable=False, index=True)
    passaporte_id = Column(Integer, ForeignKey("licencas_passaportes.id"), nullable=False, index=True)
    doc_cliente = Column(String(20), nullable=False, index=True)
    competencia_cobranca = Column(String(7), nullable=False, index=True)
    valor = Column(Float, default=299.0, nullable=False)
    data_vencimento = Column(DateTime, nullable=False)
    data_pagamento = Column(DateTime, nullable=True)
    status = Column(String(30), default="ABERTO", nullable=False, index=True)
    forma_pagamento = Column(String(40), nullable=True)
    criado_em = Column(DateTime, default=_utc_now, nullable=False)


PERMISSOES_DISPONIVEIS: Dict[str, str] = {
    "importar_xml": "Importar arquivos XML/ZIP de NF-e",
    "auditar_lote": "Executar auditoria IBS/CBS/PIS/COFINS em lotes/documentos",
    "excluir_lote": "Excluir lotes de importação (exige senha do gestor/admin)",
    "gerenciar_regras": "Criar, editar ou excluir regras tributárias",
    "gerenciar_clientes": "Cadastrar, editar ou excluir clientes/empresas",
    "gerenciar_1100_1500": "Importar e lançar créditos de registros 1100/1500",
    "gerenciar_pendencias": "Criar, resolver ou excluir pendências de fechamento",
    "sincronizar_ibscbs": "Sincronizar fontes e tabelas de referência IBS/CBS",
    "exportar_relatorios": "Exportar CSV/relatórios de auditoria e pendências",
    "gerenciar_passaportes": "Gerenciar passaportes e faturas de mensalidade",
}


def _registrar_log(db: Any, escritorio_id: int, usuario_id: Optional[int], acao: str, detalhe: str) -> None:
    try:
        db.add(
            LogAuditoria(
                escritorio_id=escritorio_id,
                usuario_id=usuario_id,
                acao=acao[:80],
                detalhe=detalhe,
            )
        )
        db.commit()
    except Exception:
        db.rollback()


def _garantir_schema_atualizado() -> None:
    Base.metadata.create_all(bind=engine)
    with engine.begin() as conn:
        for ddl in (
            "ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS login VARCHAR(120)",
            "ALTER TABLE documentos_fiscais ADD COLUMN IF NOT EXISTS cnpj_destinatario VARCHAR(20)",
            "CREATE INDEX IF NOT EXISTS ix_doc_esc_dest ON documentos_fiscais (escritorio_id, cnpj_destinatario)",
        ):
            conn.execute(text(ddl))


@st.cache_resource
def _seed_dados_iniciais() -> bool:
    _garantir_schema_atualizado()
    db = SessionLocal()
    try:
        esc = db.query(Escritorio).filter(Escritorio.cnpj == "12345678000199").first()
        if not esc:
            esc = Escritorio(
                nome="Escritório Contábil Modelo IBS/CBS",
                cnpj="12345678000199",
                ativo=True,
            )
            db.add(esc)
            db.flush()

        admin_email = "admin@gadfiscal.com.br"
        senha_admin_seed = os.getenv("GADFISCAL_SEED_ADMIN_PASSWORD", "Admin@123456")
        if not db.query(Usuario).filter(Usuario.email == admin_email).first():
            db.add(
                Usuario(
                    escritorio_id=esc.id,
                    nome="Administrador Fiscal",
                    email=admin_email,
                    senha_hash=_hash_senha(senha_admin_seed),
                    papel="ADMIN",
                    doc_cliente_restrito=None,
                    ativo=True,
                )
            )

        regras_seed = [
            {
                "nome_regra": "Padrão Transição IBS/CBS (0,90% CBS + 0,10% IBS UF)",
                "regime_tributario": "LUCRO_REAL",
                "crt_emitente": "3",
                "cfop": "",
                "ncm_prefixo": "",
                "cst_ibscbs": "",
                "c_class_trib": "",
                "aliq_ibs_uf_esperada": 0.10,
                "aliq_ibs_mun_esperada": 0.00,
                "aliq_cbs_esperada": 0.90,
                "aliq_pis_esperada": 1.65,
                "aliq_cofins_esperada": 7.60,
                "prioridade": 100,
            }
        ]
        if db.query(RegraTributaria).filter(RegraTributaria.escritorio_id == esc.id).count() == 0:
            for r in regras_seed:
                db.add(RegraTributaria(escritorio_id=esc.id, ativa=True, **r))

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


def _autenticar_usuario(email: str, senha: str) -> Optional[Dict[str, Any]]:
    _garantir_schema_atualizado()
    email_limpo = (email or "").strip().lower()
    if not email_limpo or not senha:
        return None
    db = SessionLocal()
    try:
        usr = db.query(Usuario).filter(Usuario.email == email_limpo, Usuario.ativo.is_(True)).first()
        if not usr:
            return None
        if not _verificar_hash_senha(senha, usr.senha_hash):
            _registrar_log(db, usr.escritorio_id, usr.id, "LOGIN_FALHA", f"Tentativa de login inválida para {email_limpo}.")
            return None
        esc = db.query(Escritorio).filter(Escritorio.id == usr.escritorio_id, Escritorio.ativo.is_(True)).first()
        if not esc:
            return None
        _registrar_log(db, usr.escritorio_id, usr.id, "LOGIN_SUCESSO", f"Login realizado por {usr.email} ({usr.papel}).")
        return {
            "id": usr.id,
            "escritorio_id": usr.escritorio_id,
            "nome": usr.nome,
            "email": usr.email,
            "papel": (usr.papel or "ANALISTA").upper(),
            "doc_cliente_restrito": somente_digitos(usr.doc_cliente_restrito or ""),
            "escritorio_nome": esc.nome,
            "escritorio_cnpj": esc.cnpj,
        }
    finally:
        db.close()


def _usuario_tem_permissao_acao(usuario: Dict[str, Any], chave_permissao: str) -> bool:
    papel = str(usuario.get("papel") or "").upper()
    if papel == "ADMIN":
        return True
    escritorio_id = int(usuario.get("escritorio_id") or 0)
    usuario_id = int(usuario.get("id") or 0)
    if not escritorio_id or not usuario_id:
        return False

    db = SessionLocal()
    try:
        perm = (
            db.query(PermissaoGestor)
            .filter(
                PermissaoGestor.escritorio_id == escritorio_id,
                PermissaoGestor.usuario_id == usuario_id,
                PermissaoGestor.chave_permissao == chave_permissao,
            )
            .first()
        )
        if perm is not None:
            return bool(perm.permitido)

        # Fallback seguro por papel quando não há override explícito em PermissaoGestor:
        # CLIENTE é negado por padrão (só libera o que estiver explicitamente permitido acima).
        if papel == "CLIENTE":
            return False
        if papel == "GESTOR":
            return chave_permissao != "gerenciar_passaportes"
        if papel == "ANALISTA":
            return chave_permissao in {
                "importar_xml",
                "auditar_lote",
                "gerenciar_1100_1500",
                "gerenciar_pendencias",
                "exportar_relatorios",
            }
        return False
    finally:
        db.close()


def _checar_permissao_segura(usuario: Dict[str, Any], chave_permissao: str) -> bool:
    try:
        return bool(_usuario_tem_permissao_acao(usuario, chave_permissao))
    except Exception:
        return False


def _validar_senha_gestor_escritorio(
    escritorio_id: int,
    senha_informada: str,
    usuario_atual: Optional[Dict[str, Any]] = None,
    acao_contexto: str = "EXCLUSAO",
) -> Tuple[bool, str]:
    senha_limpa = (senha_informada or "").strip()
    if not senha_limpa:
        return False, "Informe a senha de confirmação (do seu usuário GESTOR/ADMIN ou de um GESTOR/ADMIN ativo do escritório)."

    db = SessionLocal()
    try:
        uid_atual = int(usuario_atual.get("id") or 0) if usuario_atual else None
        gestores_ativos = (
            db.query(Usuario)
            .filter(
                Usuario.escritorio_id == int(escritorio_id),
                Usuario.ativo.is_(True),
                Usuario.papel.in_(["ADMIN", "GESTOR"]),
            )
            .all()
        )
        for g in gestores_ativos:
            if _verificar_hash_senha(senha_limpa, g.senha_hash):
                _registrar_log(
                    db,
                    int(escritorio_id),
                    uid_atual,
                    f"{acao_contexto}_AUTORIZADA",
                    f"Autorizado por {g.email} ({g.papel}) para usuário id={uid_atual}.",
                )
                return True, f"Autorizado por {g.nome} ({g.papel})."

        _registrar_log(
            db,
            int(escritorio_id),
            uid_atual,
            f"{acao_contexto}_NEGADA",
            f"Senha de gestor/admin inválida informada por usuário id={uid_atual}.",
        )
        return False, "Senha inválida. Apenas a senha de um usuário GESTOR ou ADMIN ativo do escritório autoriza esta operação."
    finally:
        db.close()


def _escopo_doc_usuario(usuario: Dict[str, Any], doc_filtro_ui: str = "") -> str:
    doc_restrito = somente_digitos(usuario.get("doc_cliente_restrito") or "")
    if str(usuario.get("papel") or "").upper() == "CLIENTE":
        return doc_restrito
    if doc_filtro_ui and doc_filtro_ui != "TODOS":
        return somente_digitos(doc_filtro_ui)
    return ""


def _filtro_sql_doc_cliente(model: Any, doc_limpo: str):
    if hasattr(model, "cnpj_destinatario"):
        return or_(model.cnpj_emitente == doc_limpo, model.cnpj_destinatario == doc_limpo)
    return model.cnpj_emitente == doc_limpo


def _listar_documentos_escopo(
    escritorio_id: int,
    doc_escopo: str = "",
    lote_id: Optional[int] = None,
    competencia: str = "",
    status: str = "",
    limite: int = 1000,
) -> List[DocumentoFiscal]:
    db = SessionLocal()
    try:
        q = (
            db.query(DocumentoFiscal)
            .options(defer(DocumentoFiscal.xml_raw))
            .filter(DocumentoFiscal.escritorio_id == int(escritorio_id))
        )
        if doc_escopo:
            q = q.filter(_filtro_sql_doc_cliente(DocumentoFiscal, doc_escopo))
        if lote_id is not None:
            q = q.filter(DocumentoFiscal.lote_id == int(lote_id))
        if competencia and competencia != "TODAS":
            q = q.filter(DocumentoFiscal.competencia == competencia)
        if status and status != "TODOS":
            q = q.filter(DocumentoFiscal.status_auditoria == status)
        return q.order_by(DocumentoFiscal.id.desc()).limit(int(limite)).all()
    finally:
        db.close()


def _obter_documento_escopo(escritorio_id: int, doc_id: int, doc_escopo: str = "") -> Optional[DocumentoFiscal]:
    db = SessionLocal()
    try:
        q = db.query(DocumentoFiscal).filter(
            DocumentoFiscal.escritorio_id == int(escritorio_id),
            DocumentoFiscal.id == int(doc_id),
        )
        if doc_escopo:
            q = q.filter(_filtro_sql_doc_cliente(DocumentoFiscal, doc_escopo))
        return q.first()
    finally:
        db.close()


def _obter_itens_documento(escritorio_id: int, doc_id: int) -> List[ItemFiscal]:
    db = SessionLocal()
    try:
        return (
            db.query(ItemFiscal)
            .filter(
                ItemFiscal.escritorio_id == int(escritorio_id),
                ItemFiscal.documento_id == int(doc_id),
            )
            .order_by(ItemFiscal.id.asc())
            .all()
        )
    finally:
        db.close()


def _df_itens_escopo(escritorio_id: int, doc_escopo: str = "", limite: int = 5000) -> pd.DataFrame:
    db = SessionLocal()
    try:
        q = (
            db.query(ItemFiscal, DocumentoFiscal)
            .join(DocumentoFiscal, ItemFiscal.documento_id == DocumentoFiscal.id)
            .filter(ItemFiscal.escritorio_id == int(escritorio_id))
        )
        if doc_escopo:
            q = q.filter(_filtro_sql_doc_cliente(DocumentoFiscal, doc_escopo))
        rows = q.order_by(ItemFiscal.id.desc()).limit(int(limite)).all()
        if not rows:
            return pd.DataFrame()
        data = []
        for it, doc in rows:
            data.append(
                {
                    "documento_id": doc.id,
                    "numero_nf": doc.numero_nf,
                    "competencia": doc.competencia,
                    "cnpj_emitente": doc.cnpj_emitente,
                    "cnpj_destinatario": doc.cnpj_destinatario,
                    "fornecedor": doc.nome_emitente or doc.cnpj_emitente,
                    "n_item": it.n_item,
                    "codigo_produto": it.codigo_produto,
                    "descricao": it.descricao,
                    "ncm": it.ncm,
                    "cfop": it.cfop,
                    "cst_pis": it.cst_pis,
                    "cst_cofins": it.cst_cofins,
                    "cst_ibscbs": it.cst_ibscbs,
                    "c_class_trib": it.c_class_trib,
                    "valor_pis_xml": it.valor_pis_xml,
                    "valor_pis_esperado": it.valor_pis_esperado,
                    "valor_cofins_xml": it.valor_cofins_xml,
                    "valor_cofins_esperado": it.valor_cofins_esperado,
                    "valor_ibs_uf_xml": it.valor_ibs_uf_xml,
                    "valor_ibs_uf_esperado": it.valor_ibs_uf_esperado,
                    "valor_ibs_mun_xml": it.valor_ibs_mun_xml,
                    "valor_ibs_mun_esperado": it.valor_ibs_mun_esperado,
                    "valor_cbs_xml": it.valor_cbs_xml,
                    "valor_cbs_esperado": it.valor_cbs_esperado,
                    "status_item": it.status_item,
                    "detalhe_divergencia": it.detalhe_divergencia,
                }
            )
        return pd.DataFrame(data)
    finally:
        db.close()


def _norm_sem_acento(txt: Any) -> str:
    s = " ".join(str(txt or "").strip().lower().split())
    return "".join(ch for ch in unicodedata.normalize("NFD", s) if unicodedata.category(ch) != "Mn")


def _alterar_senha_login_publico(
    tipo_conta: str,
    identificador: str,
    nova_senha: str,
    usuario_cliente_model: Any = None,
    licenca_pass_model: Any = None,
) -> Tuple[bool, str]:
    ident = (identificador or "").strip()
    if not ident or not nova_senha:
        return False, "Preencha usuário/e-mail e a nova senha."
    if len(nova_senha.strip()) < 6:
        return False, "A nova senha deve ter pelo menos 6 caracteres."

    _garantir_schema_atualizado()
    ident_norm = _norm_sem_acento(ident)
    senha_limpa = nova_senha.strip()
    salt_cli = os.getenv("GADFISCAL_CLIENTE_SALT", os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_salt_v5_5")).strip()
    novo_h_cli = hashlib.sha256(f"{salt_cli}:cliente:{senha_limpa}".encode("utf-8")).hexdigest()

    if usuario_cliente_model is not None:
        db_uc = SessionLocal()
        try:
            ativos_uc = (
                db_uc.query(usuario_cliente_model)
                .filter(usuario_cliente_model.ativo.is_(True))
                .order_by(usuario_cliente_model.id.asc())
                .all()
            )
            for cand in ativos_uc:
                c_login = _norm_sem_acento(getattr(cand, "login", ""))
                c_email = _norm_sem_acento(getattr(cand, "email", ""))
                c_nome = _norm_sem_acento(getattr(cand, "nome", ""))
                if ident_norm and (c_login == ident_norm or c_email == ident_norm or c_nome == ident_norm):
                    cand.senha_hash = novo_h_cli
                    db_uc.commit()
                    _registrar_log(
                        db_uc,
                        int(getattr(cand, "escritorio_id", 1) or 1),
                        None,
                        "SENHA_CLIENTE_ALTERADA_LOGIN",
                        f"Senha alterada na tela de login para cliente {getattr(cand, 'login', ident) or getattr(cand, 'nome', ident)}.",
                    )
                    return True, "Senha do cliente alterada com sucesso. Já pode entrar com a nova senha."
        except Exception:
            db_uc.rollback()
        finally:
            db_uc.close()

    db_sql_uc = SessionLocal()
    try:
        rows_uc = db_sql_uc.execute(
            text("SELECT id, escritorio_id, nome, login, email, ativo FROM usuarios_cliente WHERE ativo IS TRUE ORDER BY id ASC")
        ).fetchall()
        for r in rows_uc:
            r_nome = _norm_sem_acento(r[2])
            r_login = _norm_sem_acento(r[3])
            r_email = _norm_sem_acento(r[4])
            if ident_norm and (r_login == ident_norm or r_email == ident_norm or r_nome == ident_norm):
                db_sql_uc.execute(
                    text("UPDATE usuarios_cliente SET senha_hash = :h WHERE id = :id"),
                    {"h": novo_h_cli, "id": int(r[0])},
                )
                db_sql_uc.commit()
                return True, f"Senha do cliente '{r[3] or r[2]}' alterada com sucesso. Já pode entrar com a nova senha."
    except Exception:
        db_sql_uc.rollback()
    finally:
        db_sql_uc.close()

    db_eq = SessionLocal()
    try:
        ativos_eq = db_eq.query(Usuario).filter(Usuario.ativo.is_(True)).order_by(Usuario.id.asc()).all()
        for cand in ativos_eq:
            u_email = _norm_sem_acento(getattr(cand, "email", ""))
            u_nome = _norm_sem_acento(getattr(cand, "nome", ""))
            if ident_norm and (u_email == ident_norm or u_nome == ident_norm):
                cand.senha_hash = _hash_senha(senha_limpa)
                db_eq.commit()
                _registrar_log(db_eq, cand.escritorio_id, cand.id, "SENHA_ALTERADA_LOGIN", f"Senha alterada na tela de login por {cand.email}.")
                return True, "Senha de equipe alterada com sucesso. Já pode entrar com a nova senha."
    except Exception:
        db_eq.rollback()
    finally:
        db_eq.close()

    if licenca_pass_model is not None and _HAS_PASS_MOD:
        db_pa = SessionLocal()
        try:
            doc_limpo = somente_digitos(ident)
            passaporte = (
                db_pa.query(licenca_pass_model)
                .filter(
                    or_(
                        licenca_pass_model.codigo_passaporte.ilike(ident.upper()),
                        licenca_pass_model.doc_cliente == doc_limpo if doc_limpo else False,
                    )
                )
                .order_by(licenca_pass_model.id.desc())
                .first()
            )
            if passaporte is not None:
                novo_h = _pass_hash_cred(senha_limpa)
                passaporte.senha_passaporte_hash = novo_h
                passaporte.senha_usuario_hash = novo_h
                if hasattr(passaporte, "precisa_trocar_senha"):
                    passaporte.precisa_trocar_senha = False
                db_pa.commit()
                return True, "Senha do passaporte alterada com sucesso. Já pode entrar com a nova senha."
        except Exception:
            db_pa.rollback()
        finally:
            db_pa.close()

    return False, "Usuário/passaporte não encontrado ou inativo."

def _render_login() -> None:
    modo_cli_url = _eh_modo_cliente_url()
    _ocultar_chrome_streamlit_cliente(modo_cli_url)
    st.title("GADFISCAL — Auditoria Fiscal IBS/CBS e Fechamento")
    st.caption(
        "Acesso exclusivo do cliente via login vinculado ou passaporte."
        if modo_cli_url
        else "Acesso restrito por escritório, perfil e escopo de cliente (CNPJ/CPF)."
    )

    _garantir_schema_atualizado()
    if _HAS_UC_MOD:
        UsuarioClienteModel = _uc_criar_modelo(Base)
    else:
        class _UsuarioClienteFallback(Base):
            __tablename__ = "usuarios_cliente"
            __table_args__ = {"extend_existing": True}
            id = Column(Integer, primary_key=True, index=True)
            escritorio_id = Column(Integer, default=1, nullable=False, index=True)
            doc_cliente = Column(String(20), nullable=False, index=True)
            nome = Column(String(140), nullable=False)
            login = Column(String(120), nullable=False, index=True)
            email = Column(String(180), default="", nullable=False)
            senha_hash = Column(String(256), nullable=False)
            papel_empresa = Column(String(30), default="GESTOR", nullable=False)
            limite_usuarios = Column(Integer, default=5, nullable=False)
            ativo = Column(Boolean, default=True, nullable=False)
            criado_em = Column(DateTime, default=_utc_now)
        UsuarioClienteModel = _UsuarioClienteFallback
    LicencaPassModel, FaturaPassModel = _pass_criar_modelos(Base) if _HAS_PASS_MOD else (None, None)

    aba_entrar, aba_alterar_senha = st.tabs(["🔐 Entrar", "🔑 Alterar Senha"])

    with aba_entrar:
        if modo_cli_url:
            tipo_acesso = "Cliente (Login Vinculado / Passaporte)"
        else:
            tipo_acesso = st.radio(
                "Tipo de acesso",
                ["Equipe / Escritório", "Cliente (Login Vinculado / Passaporte)"],
                horizontal=True,
                key="radio_tipo_acesso_login",
            )

        if tipo_acesso == "Equipe / Escritório":
            with st.form("form_login_gadfiscal", clear_on_submit=False):
                email = st.text_input("E-mail", placeholder="usuario@escritorio.com.br")
                senha = st.text_input("Senha", type="password")
                entrar = st.form_submit_button("Entrar", type="primary")
            if entrar:
                usr = _autenticar_usuario(email, senha)
                if usr:
                    st.session_state["usuario_logado"] = usr
                    st.rerun()
                else:
                    st.error("Credenciais inválidas ou usuário inativo.")
        else:
            if UsuarioClienteModel is not None:
                with st.form("form_login_cliente_vinculado", clear_on_submit=False):
                    ident_cli = st.text_input("Usuário, E-mail ou Nome", placeholder="ex.: gestor.000199 ou usuario@empresa.com.br")
                    senha_cli = st.text_input("Senha", type="password")
                    entrar_cli = st.form_submit_button("Entrar como Cliente", type="primary")
                if entrar_cli:
                    usr_v = _uc_autenticar_vinculado(SessionLocal, UsuarioClienteModel, ident_cli, senha_cli) if _HAS_UC_MOD else None
                    if usr_v is None and UsuarioClienteModel is not None:
                        _ident_n = _norm_sem_acento(ident_cli)
                        _salt_c = os.getenv("GADFISCAL_CLIENTE_SALT", os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_salt_v5_5")).strip()
                        _h_c = hashlib.sha256(f"{_salt_c}:cliente:{(senha_cli or '').strip()}".encode("utf-8")).hexdigest()
                        _db_c = SessionLocal()
                        try:
                            for _cand in _db_c.query(UsuarioClienteModel).filter(UsuarioClienteModel.ativo.is_(True)).all():
                                if _ident_n in {
                                    _norm_sem_acento(getattr(_cand, "login", "")),
                                    _norm_sem_acento(getattr(_cand, "email", "")),
                                    _norm_sem_acento(getattr(_cand, "nome", "")),
                                } and (
                                    hmac.compare_digest(_h_c, str(getattr(_cand, "senha_hash", "") or ""))
                                    or _verificar_hash_senha(senha_cli, getattr(_cand, "senha_hash", ""))
                                ):
                                    usr_v = _cand
                                    break
                        finally:
                            _db_c.close()
                    if usr_v is not None:
                        esc_id = int(getattr(usr_v, "escritorio_id", 1) or 1)
                        doc_cli = somente_digitos(getattr(usr_v, "doc_cliente", "") or "")
                        db = SessionLocal()
                        try:
                            esc = db.query(Escritorio).filter(Escritorio.id == esc_id).first()
                            emp = (
                                db.query(EmpresaCadastro)
                                .filter(EmpresaCadastro.escritorio_id == esc_id, EmpresaCadastro.doc_cliente == doc_cli)
                                .first()
                            )
                        finally:
                            db.close()

                        st.session_state["usuario_logado"] = {
                            "id": getattr(usr_v, "id", None),
                            "escritorio_id": esc_id,
                            "nome": getattr(usr_v, "nome", "") or getattr(usr_v, "login", "Cliente"),
                            "email": getattr(usr_v, "email", "") or getattr(usr_v, "login", ""),
                            "papel": "CLIENTE",
                            "papel_empresa": str(getattr(usr_v, "papel_empresa", "GESTOR") or "GESTOR").upper(),
                            "doc_cliente_restrito": doc_cli,
                            "escritorio_nome": (esc.nome if esc else (emp.razao_social if emp else "Escritório")),
                            "escritorio_cnpj": (esc.cnpj if esc else doc_cli),
                        }
                        st.session_state["cliente_doc_autenticado"] = doc_cli
                        st.session_state["cliente_papel_empresa"] = str(getattr(usr_v, "papel_empresa", "GESTOR") or "GESTOR").upper()
                        st.rerun()
                    else:
                        st.error("Credenciais de cliente inválidas ou usuário inativo.")

            if _HAS_PASS_MOD and LicencaPassModel is not None and FaturaPassModel is not None:
                def _on_sucesso_passaporte(dados: Dict[str, Any]) -> None:
                    esc_id = int(dados.get("escritorio_id") or 1)
                    doc_cli = somente_digitos(dados.get("doc_cliente") or "")
                    nome_cli = str(dados.get("nome_cliente") or "Cliente")
                    cod_pass = str(dados.get("codigo_passaporte") or "")
                    if _HAS_UC_MOD and UsuarioClienteModel is not None and doc_cli:
                        try:
                            _uc_sincronizar_gestor(SessionLocal, UsuarioClienteModel, esc_id, doc_cli, nome_cli, somente_digitos)
                        except Exception:
                            pass
                    db = SessionLocal()
                    try:
                        esc = db.query(Escritorio).filter(Escritorio.id == esc_id).first()
                    finally:
                        db.close()
                    st.session_state["usuario_logado"] = {
                        "id": f"pass:{cod_pass or doc_cli}",
                        "escritorio_id": esc_id,
                        "nome": nome_cli,
                        "email": cod_pass,
                        "papel": "CLIENTE",
                        "papel_empresa": "GESTOR",
                        "doc_cliente_restrito": doc_cli,
                        "codigo_passaporte": cod_pass,
                        "escritorio_nome": esc.nome if esc else "Escritório",
                        "escritorio_cnpj": esc.cnpj if esc else doc_cli,
                    }
                    st.session_state["cliente_doc_autenticado"] = doc_cli
                    st.session_state["cliente_papel_empresa"] = "GESTOR"
                    st.rerun()

                _pass_renderizar_fluxo(
                    session_factory=SessionLocal,
                    licenca_model=LicencaPassModel,
                    fatura_model=FaturaPassModel,
                    on_sucesso_cliente=_on_sucesso_passaporte,
                    somente_digitos_fn=somente_digitos,
                    formatar_doc_fn=formatar_cnpj_cpf,
                )

    with aba_alterar_senha:
        st.caption("Informe suas credenciais atuais para cadastrar uma nova senha.")
        if modo_cli_url:
            tipo_conta_alt = "Cliente (Login Vinculado / Passaporte)"
        else:
            tipo_conta_alt = st.radio(
                "Tipo de conta",
                ["Equipe / Escritório", "Cliente (Login Vinculado / Passaporte)"],
                horizontal=True,
                key="radio_tipo_conta_alterar_senha",
            )

        with st.form("form_alterar_senha_login", clear_on_submit=True):
            ident_alt = st.text_input(
                "Usuário, E-mail ou Código de Passaporte",
                placeholder="ex.: glaucio, usuario@empresa.com.br ou GADF-...",
            )
            nova_senha_alt = st.text_input("Nova Senha (mín. 6 caracteres)", type="password")
            conf_nova_senha_alt = st.text_input("Confirmar Nova Senha", type="password")
            salvar_nova_senha = st.form_submit_button("Alterar Senha", type="primary")

        if salvar_nova_senha:
            if nova_senha_alt != conf_nova_senha_alt:
                st.error("A nova senha e a confirmação não coincidem.")
            else:
                ok_alt, msg_alt = _alterar_senha_login_publico(
                    tipo_conta=tipo_conta_alt,
                    identificador=ident_alt,
                    nova_senha=nova_senha_alt,
                    usuario_cliente_model=UsuarioClienteModel,
                    licenca_pass_model=LicencaPassModel,
                )
                if ok_alt:
                    st.success(msg_alt)
                else:
                    st.error(msg_alt)


def _render_cadastro_clientes(usuario: Dict[str, Any]) -> None:
    escritorio_id = int(usuario["escritorio_id"])
    papel = str(usuario.get("papel") or "").upper()
    doc_restrito = somente_digitos(usuario.get("doc_cliente_restrito") or "")
    pode_gerenciar = _checar_permissao_segura(usuario, "gerenciar_clientes")

    st.subheader("Cadastro de Clientes / Empresas")
    if not pode_gerenciar:
        st.warning("Seu perfil não possui permissão para alterar o cadastro de clientes.")

    db = SessionLocal()
    try:
        q = db.query(EmpresaCadastro).filter(EmpresaCadastro.escritorio_id == escritorio_id)
        if papel == "CLIENTE":
            q = q.filter(EmpresaCadastro.doc_cliente == (doc_restrito or "__BLOQUEADO__"))
        empresas = q.order_by(EmpresaCadastro.razao_social.asc()).all()
    finally:
        db.close()

    if empresas:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "ID": e.id,
                        "CNPJ/CPF": formatar_cnpj_cpf(e.doc_cliente),
                        "Razão Social": e.razao_social,
                        "Nome Fantasia": e.nome_fantasia or "",
                        "CRT": e.crt,
                        "UF": e.uf,
                        "Ativo": "Sim" if e.ativo else "Não",
                    }
                    for e in empresas
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("Nenhuma empresa cadastrada no escopo atual.")

    if pode_gerenciar and papel != "CLIENTE":
        with st.form("form_nova_empresa"):
            c1, c2 = st.columns(2)
            doc_in = c1.text_input("CNPJ ou CPF do Cliente")
            razao_in = c2.text_input("Razão Social")
            c3, c4, c5 = st.columns([2, 1, 1])
            fantasia_in = c3.text_input("Nome Fantasia (opcional)")
            crt_in = c4.selectbox("CRT", ["1", "2", "3"], index=2)
            uf_in = c5.text_input("UF", value="RJ", max_length=2)
            salvar_emp = st.form_submit_button("Salvar Cliente", type="primary")
        if salvar_emp:
            doc_limpo = somente_digitos(doc_in)
            if len(doc_limpo) not in (11, 14) or not razao_in.strip():
                st.error("Informe um CNPJ (14 dígitos) ou CPF (11 dígitos) válido e a Razão Social.")
            else:
                db = SessionLocal()
                try:
                    existente = (
                        db.query(EmpresaCadastro)
                        .filter(EmpresaCadastro.escritorio_id == escritorio_id, EmpresaCadastro.doc_cliente == doc_limpo)
                        .first()
                    )
                    if existente:
                        existente.razao_social = razao_in.strip()
                        existente.nome_fantasia = fantasia_in.strip() or None
                        existente.crt = crt_in
                        existente.uf = (uf_in or "RJ").strip().upper()[:2]
                        existente.ativo = True
                    else:
                        db.add(
                            EmpresaCadastro(
                                escritorio_id=escritorio_id,
                                doc_cliente=doc_limpo,
                                razao_social=razao_in.strip(),
                                nome_fantasia=fantasia_in.strip() or None,
                                crt=crt_in,
                                uf=(uf_in or "RJ").strip().upper()[:2],
                                ativo=True,
                            )
                        )
                    db.commit()
                    _registrar_log(db, escritorio_id, usuario["id"], "CLIENTE_SALVO", f"Cliente {doc_limpo} salvo.")
                    st.success("Cliente salvo com sucesso.")
                    st.rerun()
                finally:
                    db.close()

        if empresas:
            st.markdown("#### Exclusão Segura de Cliente")
            mapa_emp = {f"{formatar_cnpj_cpf(e.doc_cliente)} — {e.razao_social} (ID {e.id})": e for e in empresas}
            sel_emp_lbl = st.selectbox("Selecione o cliente para excluir", list(mapa_emp.keys()), key="sel_emp_excluir")
            emp_alvo = mapa_emp[sel_emp_lbl]
            conf_chk = st.checkbox("Confirmo que desejo excluir este cliente e todos os documentos/itens vinculados a ele.", key="chk_excluir_emp")
            senha_gestor = st.text_input("Senha de confirmação do Gestor/Admin", type="password", key="pwd_excluir_emp")
            if st.button("🗑️ Excluir Cliente", key="btn_excluir_emp"):
                if not conf_chk:
                    st.error("Marque a caixa de confirmação antes de excluir.")
                else:
                    ok_s, msg_s = _validar_senha_gestor_escritorio(
                        escritorio_id, senha_gestor, usuario, acao_contexto="EXCLUIR_CLIENTE"
                    )
                    if not ok_s:
                        st.error(msg_s)
                    else:
                        qtd_del = limpar_dados_escritorio(
                            SessionLocal,
                            LoteImportacao,
                            DocumentoFiscal,
                            ItemFiscal,
                            escritorio_id,
                            doc_cliente_alvo=emp_alvo.doc_cliente,
                        )
                        db = SessionLocal()
                        try:
                            db.query(EmpresaCadastro).filter(
                                EmpresaCadastro.escritorio_id == escritorio_id,
                                EmpresaCadastro.id == emp_alvo.id,
                            ).delete(synchronize_session=False)
                            db.commit()
                            _registrar_log(
                                db,
                                escritorio_id,
                                usuario["id"],
                                "CLIENTE_EXCLUIDO",
                                f"Cliente {emp_alvo.doc_cliente} excluído ({qtd_del} doc(s) removidos). {msg_s}",
                            )
                        finally:
                            db.close()
                        st.success("Cliente e documentos vinculados removidos.")
                        st.rerun()


def _render_regras_tributarias(usuario: Dict[str, Any]) -> None:
    escritorio_id = int(usuario["escritorio_id"])
    papel = str(usuario.get("papel") or "").upper()
    doc_restrito = somente_digitos(usuario.get("doc_cliente_restrito") or "")
    pode_regras = _checar_permissao_segura(usuario, "gerenciar_regras")

    st.subheader("Regras Tributárias (IBS / CBS / PIS / COFINS)")
    db = SessionLocal()
    try:
        q = db.query(RegraTributaria).filter(RegraTributaria.escritorio_id == escritorio_id)
        if papel == "CLIENTE" and doc_restrito:
            q = q.filter(or_(RegraTributaria.cnpj_emitente == doc_restrito, RegraTributaria.cnpj_emitente.is_(None), RegraTributaria.cnpj_emitente == ""))
        regras = q.order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc()).all()
    finally:
        db.close()

    if regras:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "ID": r.id,
                        "Nome da Regra": r.nome_regra,
                        "CNPJ Emitente": formatar_cnpj_cpf(r.cnpj_emitente) if r.cnpj_emitente else "Todos",
                        "CRT": r.crt_emitente or "Todos",
                        "CFOP": r.cfop or "Todos",
                        "NCM Prefix": r.ncm_prefixo or "Todos",
                        "IBS UF %": r.aliq_ibs_uf_esperada,
                        "IBS Mun %": r.aliq_ibs_mun_esperada,
                        "CBS %": r.aliq_cbs_esperada,
                        "PIS %": r.aliq_pis_esperada,
                        "COFINS %": r.aliq_cofins_esperada,
                        "Prio": r.prioridade,
                        "Ativa": "Sim" if r.ativa else "Não",
                    }
                    for r in regras
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )

    if not pode_regras:
        st.info("Você não tem permissão para criar ou alterar regras tributárias.")
        return

    with st.form("form_nova_regra"):
        nome_r = st.text_input("Nome da Regra")
        c1, c2, c3, c4 = st.columns(4)
        if papel == "CLIENTE":
            cnpj_r = c1.text_input("CNPJ Emitente (travado no seu escopo)", value=doc_restrito, disabled=True)
        else:
            cnpj_r = c1.text_input("CNPJ Emitente (opcional)")
        crt_r = c2.text_input("CRT Emitente (opcional)")
        cfop_r = c3.text_input("CFOP (opcional)")
        ncm_r = c4.text_input("Prefixo NCM (opcional)")

        c5, c6, c7, c8, c9, c10 = st.columns(6)
        ibs_uf_r = c5.number_input("IBS UF %", min_value=0.0, max_value=100.0, value=0.10, step=0.05)
        ibs_mun_r = c6.number_input("IBS Mun %", min_value=0.0, max_value=100.0, value=0.00, step=0.05)
        cbs_r = c7.number_input("CBS %", min_value=0.0, max_value=100.0, value=0.90, step=0.05)
        pis_r = c8.number_input("PIS %", min_value=0.0, max_value=100.0, value=1.65, step=0.05)
        cof_r = c9.number_input("COFINS %", min_value=0.0, max_value=100.0, value=7.60, step=0.05)
        prio_r = c10.number_input("Prioridade", min_value=1, max_value=9999, value=50, step=1)

        salvar_r = st.form_submit_button("Salvar Regra", type="primary")

    if salvar_r:
        if not nome_r.strip():
            st.error("Informe o nome da regra.")
        else:
            cnpj_final = doc_restrito if papel == "CLIENTE" else somente_digitos(cnpj_r)
            if papel == "CLIENTE" and not cnpj_final:
                st.error("Usuário cliente sem CNPJ restrito válido não pode criar regras.")
                return
            db = SessionLocal()
            try:
                db.add(
                    RegraTributaria(
                        escritorio_id=escritorio_id,
                        nome_regra=nome_r.strip(),
                        cnpj_emitente=cnpj_final or None,
                        crt_emitente=somente_digitos(crt_r) or None,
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
                db.commit()
                _registrar_log(db, escritorio_id, usuario["id"], "REGRA_CRIADA", f"Regra '{nome_r.strip()}' criada.")
                st.success("Regra tributária cadastrada.")
                st.rerun()
            finally:
                db.close()


def _render_auditoria_xml(usuario: Dict[str, Any], doc_escopo: str) -> None:
    escritorio_id = int(usuario["escritorio_id"])
    usuario_id = int(usuario["id"])
    papel = str(usuario.get("papel") or "").upper()

    st.subheader("Importação e Auditoria de XMLs (NF-e)")
    if papel == "CLIENTE" and not doc_escopo:
        st.error("Seu usuário CLIENTE não possui CNPJ/CPF restrito configurado. Contate o gestor/admin.")
        return

    pode_importar = _checar_permissao_segura(usuario, "importar_xml")
    pode_auditar = _checar_permissao_segura(usuario, "auditar_lote")
    pode_excluir_lote = _checar_permissao_segura(usuario, "excluir_lote")

    if pode_importar:
        uploads = st.file_uploader(
            "Envie arquivos .XML ou .ZIP contendo NF-e",
            type=["xml", "zip"],
            accept_multiple_files=True,
            key="uploader_xml_nfe",
        )
        if uploads and st.button("📥 Processar e Auditar XMLs Enviados", type="primary", key="btn_proc_xml"):
            extraidos, erros_ext = extrair_xmls_upload_com_erros(uploads)
            for err in erros_ext:
                st.warning(err)

            db = SessionLocal()
            try:
                regras = db.query(RegraTributaria).filter(RegraTributaria.escritorio_id == escritorio_id).all()
                if not regras and escritorio_id != 1:
                    regras = db.query(RegraTributaria).filter(RegraTributaria.escritorio_id == 1).all()
                tabela_cls = [
                    {
                        "codigo": c.codigo,
                        "cst": c.cst,
                        "descricao": c.descricao,
                        "vigencia_inicio": c.vigencia_inicio,
                        "vigencia_fim": c.vigencia_fim,
                    }
                    for c in db.query(ClassificacaoIBSCBSItem)
                    .filter(ClassificacaoIBSCBSItem.escritorio_id == escritorio_id)
                    .all()
                ]
            finally:
                db.close()

            docs_parseados = []
            falhas_xml = 0
            for nome_arq, raw_bytes in extraidos:
                p = parsear_xml_nfe(raw_bytes, regras, tabela_class_trib=tabela_cls or None)
                if p:
                    docs_parseados.append(p)
                else:
                    falhas_xml += 1

            if falhas_xml:
                st.warning(f"{falhas_xml} arquivo(s) XML não puderam ser interpretados como NF-e válida (44 dígitos).")

            if docs_parseados:
                res = persistir_lote_e_documentos(
                    SessionLocal,
                    LoteImportacao,
                    DocumentoFiscal,
                    ItemFiscal,
                    escritorio_id=escritorio_id,
                    usuario_id=usuario_id,
                    nome_lote=", ".join(u.name for u in uploads[:3]) + ("..." if len(uploads) > 3 else ""),
                    docs_parseados=docs_parseados,
                    doc_cliente_contexto=doc_escopo,
                )
                st.success(
                    f"Lote #{res['lote_id']} concluído — {res['inseridos']} inserido(s), "
                    f"{res['atualizados']} atualizado(s), {res['ignorados']} fora do escopo."
                )
                st.rerun()

    if pode_auditar:
        if st.button("🔄 Reauditar Documentos no Escopo Atual", key="btn_reauditar_escopo"):
            if "auditar_lote_ou_escritorio" not in globals():
                st.error("Função 'auditar_lote_ou_escritorio' não encontrada no módulo 'auditoria_ibs_cbs_48h_2_3'.")
                st.stop()
            alt, bloq = auditar_lote_ou_escritorio(
                SessionLocal,
                DocumentoFiscal,
                ItemFiscal,
                RegraTributaria,
                escritorio_id=escritorio_id,
                usuario_id=usuario_id,
                doc_cliente_restrito=doc_escopo,
            )
            st.success(f"{alt} documento(s) reauditado(s).")
            for b in bloq:
                st.warning(b)
            st.rerun()

    docs = _listar_documentos_escopo(escritorio_id, doc_escopo=doc_escopo, limite=500)
    if docs:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "ID": d.id,
                        "NF": d.numero_nf or "",
                        "Série": d.serie_nf or "",
                        "Competência": d.competencia or "",
                        "Emitente": d.nome_emitente or formatar_cnpj_cpf(d.cnpj_emitente),
                        "CNPJ Emit.": formatar_cnpj_cpf(d.cnpj_emitente),
                        "CNPJ Dest.": formatar_cnpj_cpf(d.cnpj_destinatario),
                        "IBS UF": d.valor_ibs_uf,
                        "IBS Mun": d.valor_ibs_mun,
                        "CBS": d.valor_cbs,
                        "Esperado": d.valor_ibs_cbs_esperado,
                        "Dif.": d.diferenca_ibs_cbs,
                        "Status": d.status_auditoria,
                        "Resumo": d.resumo_auditoria or "",
                    }
                    for d in docs
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )

        st.markdown("#### Inspeção Detalhada de Documento")
        opcoes_doc = {f"ID {d.id} — NF {d.numero_nf or '--'} ({d.status_auditoria})": d.id for d in docs}
        sel_doc_lbl = st.selectbox("Selecione um documento", list(opcoes_doc.keys()), key="sel_doc_inspecao")
        doc_full = _obter_documento_escopo(escritorio_id, opcoes_doc[sel_doc_lbl], doc_escopo=doc_escopo)
        if doc_full:
            itens_doc = _obter_itens_documento(escritorio_id, doc_full.id)
            db = SessionLocal()
            try:
                regras_doc = db.query(RegraTributaria).filter(RegraTributaria.escritorio_id == escritorio_id).all()
            finally:
                db.close()
            explicacoes = explicar_diferencas_documento(doc_full, itens_doc, regras=regras_doc)
            if explicacoes:
                st.dataframe(pd.DataFrame(explicacoes), use_container_width=True, hide_index=True)
            else:
                st.info("Nenhuma divergência material encontrada neste documento.")

            if doc_full.xml_raw:
                with st.expander("Visualizar XML bruto (trecho)"):
                    truncado = len(doc_full.xml_raw) > 4000
                    st.code(doc_full.xml_raw[:4000], language="xml")
                    if truncado:
                        st.caption("Exibindo os primeiros 4.000 caracteres do XML.")
                    st.download_button(
                        "Baixar XML Completo",
                        data=doc_full.xml_raw.encode("utf-8"),
                        file_name=f"nfe_{doc_full.chave_acesso or doc_full.id}.xml",
                        mime="application/xml",
                        key=f"dl_xml_{doc_full.id}",
                    )

    if pode_excluir_lote:
        st.markdown("#### Exclusão Segura de Lotes / Limpeza de Dados")
        db = SessionLocal()
        try:
            lotes = (
                db.query(LoteImportacao)
                .filter(LoteImportacao.escritorio_id == escritorio_id)
                .order_by(LoteImportacao.id.desc())
                .limit(50)
                .all()
            )
        finally:
            db.close()

        if lotes:
            mapa_lotes = {f"Lote #{l.id} — {l.nome_arquivo} ({l.total_documentos} doc(s))": l.id for l in lotes}
            sel_lote_lbl = st.selectbox("Lote para excluir", list(mapa_lotes.keys()), key="sel_lote_del")
            senha_lote = st.text_input("Senha do Gestor/Admin para excluir lote", type="password", key="pwd_lote_del")
            if st.button("🗑️ Excluir Lote Selecionado", key="btn_lote_del"):
                ok_s, msg_s = _validar_senha_gestor_escritorio(
                    escritorio_id, senha_lote, usuario, acao_contexto="EXCLUIR_LOTE"
                )
                if not ok_s:
                    st.error(msg_s)
                else:
                    excluir_lote_escritorio(
                        SessionLocal,
                        LoteImportacao,
                        DocumentoFiscal,
                        ItemFiscal,
                        escritorio_id=escritorio_id,
                        lote_id=mapa_lotes[sel_lote_lbl],
                        doc_cliente_restrito=doc_escopo,
                    )
                    st.success("Lote excluído com sucesso.")
                    st.rerun()

        if papel != "CLIENTE":
            st.markdown("##### Limpeza Completa de Documentos e Lotes do Escopo")
            senha_limp = st.text_input("Senha do Gestor/Admin para limpeza geral", type="password", key="pwd_limp_geral")
            if st.button("🧹 Limpar Docs e Lotes", key="btn_limp_geral"):
                ok_s, msg_s = _validar_senha_gestor_escritorio(
                    escritorio_id, senha_limp, usuario, acao_contexto="LIMPAR_DOCS_LOTES"
                )
                if not ok_s:
                    st.error(msg_s)
                else:
                    qtd = limpar_dados_escritorio(
                        SessionLocal,
                        LoteImportacao,
                        DocumentoFiscal,
                        ItemFiscal,
                        escritorio_id=escritorio_id,
                        doc_cliente_alvo=doc_escopo or None,
                    )
                    st.success(f"{qtd} documento(s) removido(s).")
                    st.rerun()


def _render_sped_e_1100_1500(usuario: Dict[str, Any], doc_escopo: str) -> None:
    escritorio_id = int(usuario["escritorio_id"])
    usuario_id = int(usuario["id"])
    papel = str(usuario.get("papel") or "").upper()

    st.subheader("SPED EFD Contribuições e Registros 1100 / 1500")
    if papel == "CLIENTE" and not doc_escopo:
        st.error("Seu usuário CLIENTE não possui CNPJ/CPF restrito configurado.")
        return

    up_sped = st.file_uploader("Importar arquivo SPED EFD Contribuições (.txt)", type=["txt"], key="up_sped_txt")
    if up_sped is not None:
        res_sped = parsear_sped_efd_contribuicoes(up_sped.getvalue())
        for av in res_sped.get("avisos", []):
            st.warning(av)
        cnpj_sped = somente_digitos(res_sped.get("cnpj") or "")
        if doc_escopo and cnpj_sped and cnpj_sped != doc_escopo:
            st.error(f"O arquivo SPED pertence ao CNPJ {formatar_cnpj_cpf(cnpj_sped)}, fora do seu escopo ({formatar_cnpj_cpf(doc_escopo)}).")
        else:
            st.json(
                {
                    "cnpj": formatar_cnpj_cpf(cnpj_sped),
                    "nome_empresa": res_sped.get("nome_empresa"),
                    "competencia": res_sped.get("competencia"),
                    "credito_pis_sped": res_sped.get("credito_pis_sped"),
                    "credito_cofins_sped": res_sped.get("credito_cofins_sped"),
                    "total_reg_1100": res_sped.get("total_reg_1100"),
                    "total_reg_1500": res_sped.get("total_reg_1500"),
                    "qtd_c100": res_sped.get("qtd_c100"),
                    "valor_c100": res_sped.get("valor_c100"),
                }
            )

    if _checar_permissao_segura(usuario, "gerenciar_1100_1500"):
        with st.form("form_reg_1100_1500"):
            c1, c2, c3, c4 = st.columns(4)
            doc_in = c1.text_input("CNPJ/CPF Cliente", value=doc_escopo, disabled=bool(doc_escopo))
            comp_in = c2.text_input("Competência (AAAA-MM)", value=_utc_now().strftime("%Y-%m"))
            tipo_in = c3.selectbox("Registro", ["1100", "1500"])
            trib_in = c4.selectbox("Tributo", ["PIS", "COFINS"])

            c5, c6, c7 = st.columns(3)
            val_cred = c5.number_input("Valor Crédito (R$)", min_value=0.0, value=0.0, step=10.0)
            val_util = c6.number_input("Valor Utilizado (R$)", min_value=0.0, value=0.0, step=10.0)
            obs_in = c7.text_input("Observação")
            salvar_1100 = st.form_submit_button("Registrar Crédito 1100/1500", type="primary")

        if salvar_1100:
            doc_final = doc_escopo if doc_escopo else somente_digitos(doc_in)
            if len(doc_final) not in (11, 14):
                st.error("Informe um CNPJ/CPF válido.")
            else:
                saldo = float(q2(to_decimal(val_cred, Decimal("0")) - to_decimal(val_util, Decimal("0"))))
                db = SessionLocal()
                try:
                    db.add(
                        RegistroCredito11001500(
                            escritorio_id=escritorio_id,
                            usuario_id=usuario_id,
                            doc_cliente=doc_final,
                            competencia=comp_in.strip()[:7],
                            tipo_registro=tipo_in,
                            tributo=trib_in,
                            origem_credito="MANUAL",
                            valor_credito=float(q2(val_cred)),
                            valor_utilizado=float(q2(val_util)),
                            saldo_disponivel=saldo,
                            observacao=obs_in.strip() or None,
                        )
                    )
                    db.commit()
                    st.success("Registro salvo.")
                    st.rerun()
                finally:
                    db.close()

    db = SessionLocal()
    try:
        q_regs = db.query(RegistroCredito11001500).filter(RegistroCredito11001500.escritorio_id == escritorio_id)
        if doc_escopo:
            q_regs = q_regs.filter(RegistroCredito11001500.doc_cliente == doc_escopo)
        regs = q_regs.order_by(RegistroCredito11001500.id.desc()).limit(200).all()
    finally:
        db.close()

    if regs:
        st.dataframe(
            pd.DataFrame(
                [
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
                    for r in regs
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )


def _render_pendencias_e_cobranca(usuario: Dict[str, Any], doc_escopo: str) -> None:
    escritorio_id = int(usuario["escritorio_id"])
    usuario_id = int(usuario["id"])
    st.subheader("Pendências de Fechamento e Cobrança ao Cliente")

    if _checar_permissao_segura(usuario, "gerenciar_pendencias"):
        with st.form("form_nova_pendencia"):
            c1, c2, c3, c4 = st.columns(4)
            doc_p = c1.text_input("CNPJ/CPF Cliente", value=doc_escopo, disabled=bool(doc_escopo))
            comp_p = c2.text_input("Competência (AAAA-MM)", value=_utc_now().strftime("%Y-%m"))
            cat_p = c3.selectbox("Categoria", ["Divergência XML", "Falta XML", "Crédito 1100/1500", "Cadastro/CFOP"])
            num_p = c4.text_input("Nº Documento / Chave")

            c5, c6 = st.columns([3, 1])
            res_p = c5.text_input("Descrição da Pendência")
            imp_p = c6.number_input("Impacto (R$)", min_value=0.0, value=0.0, step=10.0)
            criar_p = st.form_submit_button("Registrar Pendência", type="primary")

        if criar_p:
            doc_final = doc_escopo if doc_escopo else somente_digitos(doc_p)
            if len(doc_final) not in (11, 14) or not res_p.strip():
                st.error("Informe CNPJ/CPF válido e descrição da pendência.")
            else:
                db = SessionLocal()
                try:
                    db.add(
                        PendenciaFechamento(
                            escritorio_id=escritorio_id,
                            usuario_id=usuario_id,
                            doc_cliente=doc_final,
                            competencia=comp_p.strip()[:7],
                            categoria=cat_p,
                            numero_doc=num_p.strip() or None,
                            resumo_pendencia=res_p.strip(),
                            impacto_rs=float(q2(imp_p)),
                            status="ABERTA",
                        )
                    )
                    db.commit()
                    st.success("Pendência registrada.")
                    st.rerun()
                finally:
                    db.close()

    db = SessionLocal()
    try:
        qp = db.query(PendenciaFechamento).filter(PendenciaFechamento.escritorio_id == escritorio_id)
        if doc_escopo:
            qp = qp.filter(PendenciaFechamento.doc_cliente == doc_escopo)
        pendencias = qp.order_by(PendenciaFechamento.id.desc()).limit(200).all()
    finally:
        db.close()

    if pendencias:
        df_p = pd.DataFrame(
            [
                {
                    "id": p.id,
                    "doc_cliente": p.doc_cliente,
                    "competencia": p.competencia,
                    "categoria": p.categoria,
                    "numero_doc": p.numero_doc or "",
                    "cliente_fornecedor": formatar_cnpj_cpf(p.doc_cliente),
                    "resumo_pendencia": p.resumo_pendencia,
                    "impacto_rs": p.impacto_rs,
                    "status": p.status,
                }
                for p in pendencias
            ]
        )
        st.dataframe(df_p, use_container_width=True, hide_index=True)

        cobr = gerar_cobranca_cliente(
            df_p[df_p["status"] == "ABERTA"],
            nome_cliente=usuario.get("escritorio_nome") or "Cliente",
            cnpj=doc_escopo or "TODOS",
            competencia=_utc_now().strftime("%Y-%m"),
        )
        with st.expander("Mensagem de Cobrança (WhatsApp / E-mail)"):
            st.text_area("WhatsApp", value=cobr["msg_whatsapp"], height=120)
            st.text_area("E-mail", value=cobr["msg_email"], height=180)
    else:
        st.info("Nenhuma pendência cadastrada no escopo atual.")


def _render_ibscbs_fontes_48h(usuario: Dict[str, Any]) -> None:
    escritorio_id = int(usuario["escritorio_id"])
    st.subheader("Monitoramento de Fontes IBS/CBS (Janela 48h)")
    pode_sync = _checar_permissao_segura(usuario, "sincronizar_ibscbs")

    db = SessionLocal()
    try:
        fontes_orm = (
            db.query(FonteTributariaIBSCBS)
            .filter(FonteTributariaIBSCBS.escritorio_id == escritorio_id)
            .order_by(FonteTributariaIBSCBS.id.asc())
            .all()
        )
        lista_fontes = [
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
    finally:
        db.close()

    if pode_sync and st.button("🔄 Executar Verificação de Fontes (48h)", type="primary", key="btn_verif_48h"):
        res_48h = executar_verificacao_automatica_48h(fontes=lista_fontes, forcar=True)
        db = SessionLocal()
        try:
            mapa_orm = {f.id: f for f in db.query(FonteTributariaIBSCBS).filter(FonteTributariaIBSCBS.escritorio_id == escritorio_id).all()}
            for det in res_48h.get("detalhes", []):
                f_obj = mapa_orm.get(det.get("id"))
                if f_obj and det.get("executou_rede"):
                    f_obj.ultima_sync_em = det.get("verificado_em") or _utc_now()
                    f_obj.ultimo_status = det.get("status")
                    f_obj.ultimo_resumo = det.get("mensagem")
            db.commit()
        finally:
            db.close()
        st.success(f"Verificação concluída — {res_48h.get('executadas', 0)} consulta(s) executada(s).")
        st.rerun()

    if fontes_orm:
        st.dataframe(
            pd.DataFrame(
                [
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
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )

    if _HAS_MON48_MOD:
        _mon48_renderizar_painel(
            session_factory=SessionLocal,
            fonte_model=FonteTributariaIBSCBS,
            escritorio_id=escritorio_id,
            usuario_id=int(usuario.get("id") or 0),
            usuario_nome=str(usuario.get("nome") or "Usuário"),
            registrar_log_fn=lambda eid, uid_l, unome, acao, det: _registrar_log(
                SessionLocal(), int(eid), uid_l if isinstance(uid_l, int) else None, acao, f"[{unome}] {det}"
            ),
            utcnow_fn=_utc_now,
        )


def main() -> None:
    modo_cli_url = _eh_modo_cliente_url()
    st.set_page_config(
        page_title="GADFISCAL — Portal do Cliente" if modo_cli_url else "GADFISCAL — Auditoria IBS/CBS",
        layout="wide",
        menu_items={"Get help": None, "Report a bug": None, "About": None},
    )
    _ocultar_chrome_streamlit_cliente(modo_cli_url)
    _seed_dados_iniciais()

    usuario = st.session_state.get("usuario_logado")
    if not usuario:
        _render_login()
        return

    if modo_cli_url and str(usuario.get("papel") or "").upper() != "CLIENTE":
        st.session_state.pop("usuario_logado", None)
        _render_login()
        return

    papel = str(usuario.get("papel") or "").upper()
    doc_restrito = somente_digitos(usuario.get("doc_cliente_restrito") or "")

    with st.sidebar:
        _ocultar_chrome_streamlit_cliente(modo_cli_url)
        st.markdown(f"**{usuario.get('nome')}**")
        st.caption(f"{usuario.get('escritorio_nome')} | Perfil: `{papel}`")
        if papel == "CLIENTE":
            st.info(f"Escopo travado: `{formatar_cnpj_cpf(doc_restrito) or 'Não configurado'}`")
            doc_filtro_ui = doc_restrito
        else:
            db = SessionLocal()
            try:
                emps = (
                    db.query(EmpresaCadastro)
                    .filter(EmpresaCadastro.escritorio_id == int(usuario["escritorio_id"]), EmpresaCadastro.ativo.is_(True))
                    .order_by(EmpresaCadastro.razao_social.asc())
                    .all()
                )
            finally:
                db.close()
            opcoes_cli = {"TODOS": "Todos os Clientes do Escritório"}
            for e in emps:
                opcoes_cli[somente_digitos(e.doc_cliente)] = f"{formatar_cnpj_cpf(e.doc_cliente)} — {e.razao_social}"
            doc_filtro_ui = st.selectbox(
                "Escopo de Cliente",
                options=list(opcoes_cli.keys()),
                format_func=lambda k: opcoes_cli[k],
                key="sb_escopo_cliente",
            )

        menu = st.radio(
            "Navegação",
            [
                "Auditoria XML",
                "SPED & 1100/1500",
                "Pendências & Cobrança",
                "Regras Tributárias",
                "Clientes / Empresas",
                "Fontes IBS/CBS (48h)",
            ],
            key="sb_menu_nav",
        )
        if st.button("Sair", key="btn_logout"):
            st.session_state.pop("usuario_logado", None)
            st.rerun()

    doc_escopo = _escopo_doc_usuario(usuario, doc_filtro_ui)

    if menu == "Auditoria XML":
        _render_auditoria_xml(usuario, doc_escopo)
    elif menu == "SPED & 1100/1500":
        _render_sped_e_1100_1500(usuario, doc_escopo)
    elif menu == "Pendências & Cobrança":
        _render_pendencias_e_cobranca(usuario, doc_escopo)
    elif menu == "Regras Tributárias":
        _render_regras_tributarias(usuario)
    elif menu == "Clientes / Empresas":
        _render_cadastro_clientes(usuario)
    elif menu == "Fontes IBS/CBS (48h)":
        _render_ibscbs_fontes_48h(usuario)


if __name__ == "__main__":
    main()
