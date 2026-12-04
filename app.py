import base64
import html as _html
import importlib.util
import io
import json
import os
import re
import zipfile
import hashlib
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
)
from sqlalchemy.orm import declarative_base, sessionmaker

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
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
</style>
"""
st.markdown(CSS_GADFISCAL, unsafe_allow_html=True)


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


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


def _normalizar_db_url(url: str) -> Tuple[str, Optional[str]]:
    raw = (url or "").strip()
    if not raw:
        return "sqlite:///gadfiscal_v5_5.db", None

    if raw.startswith("postgres://") or raw.startswith("postgresql://"):
        base_pg = raw.replace("postgres://", "postgresql://", 1)
        if "+psycopg2" in base_pg:
            base_pg = base_pg.replace("postgresql+psycopg2://", "postgresql://", 1)
        elif "+psycopg" in base_pg:
            base_pg = base_pg.replace("postgresql+psycopg://", "postgresql://", 1)

        if importlib.util.find_spec("psycopg") is not None:
            return base_pg.replace("postgresql://", "postgresql+psycopg://", 1), None
        if importlib.util.find_spec("psycopg2") is not None:
            return base_pg.replace("postgresql://", "postgresql+psycopg2://", 1), None

        aviso = (
            "Driver do PostgreSQL (psycopg / psycopg2) não encontrado no ambiente; "
            "utilizando SQLite local temporariamente para evitar falha de inicialização."
        )
        return "sqlite:///gadfiscal_v5_5.db", aviso

    return raw, None


DATABASE_URL_RAW = _resolver_database_url()
DATABASE_URL, DB_FALLBACK_AVISO = _normalizar_db_url(DATABASE_URL_RAW)
engine = create_engine(
    DATABASE_URL,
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
    criado_em = Column(DateTime, default=_utcnow)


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
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False, index=True)
    cnpj = Column(String(20), nullable=False, index=True)
    razao_social = Column(String(255), nullable=False)
    regime = Column(String(60), default="")
    observacao = Column(Text, default="")
    criado_em = Column(DateTime, default=_utcnow)


class RegistroCredito1100_1500(Base):
    __tablename__ = "registros_credito_1100_1500"

    id = Column(Integer, primary_key=True, index=True)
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


def _hash_senha(senha: str) -> str:
    salt = os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_salt_v5_5")
    return hashlib.sha256(f"{salt}:{senha}".encode("utf-8")).hexdigest()


def _seed_dados_iniciais() -> None:
    Base.metadata.create_all(bind=engine)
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

        if db.query(RegraTributaria).filter(RegraTributaria.usuario_id == admin.id).count() == 0:
            db.add_all(
                [
                    RegraTributaria(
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
                        usuario_id=admin.id,
                        nome_regra="Padrão Operações Tributadas (IBS/CBS Teste 0,10% / 0,90%)",
                        ativa=True,
                        prioridade=100,
                        aliq_ibs_uf_esperada=0.10,
                        aliq_ibs_mun_esperada=0.00,
                        aliq_cbs_esperada=0.90,
                        aliq_pis_esperada=1.65,
                        aliq_cofins_esperada=7.60,
                        observacao="Regra base configurável por usuário.",
                    ),
                ]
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
    cred_pis_m600 = ZERO
    cred_cofins_m600 = ZERO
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
            cred_cofins_m600 = q2(cred_cofins_m600 + to_decimal(partes[12] if len(partes) > 12 else (partes[2] if len(partes) > 2 else 0), ZERO))

    return {
        "cnpj": cnpj_0000,
        "nome_empresa": nome_0000,
        "competencia": comp_0000,
        "credito_pis_sped": float(cred_pis_m200),
        "credito_cofins_sped": float(cred_cofins_m600),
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


def _persistir_xmls(usuario_id: int, nome_lote: str, docs_parseados: List[Dict[str, Any]]) -> Tuple[int, int]:
    db = SessionLocal()
    try:
        comps_doc = sorted({d["competencia"] for d in docs_parseados if d.get("competencia")})
        lote = LoteImportacao(
            usuario_id=usuario_id,
            nome_arquivo=nome_lote[:255],
            hash_lote=hashlib.sha256(f"{usuario_id}:{nome_lote}:{len(docs_parseados)}:{_utcnow().isoformat()}".encode("utf-8")).hexdigest(),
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
                    DocumentoFiscal.usuario_id == usuario_id,
                    DocumentoFiscal.chave_acesso == d["chave_acesso"],
                )
                .first()
            )
            if existente:
                doc_orm = existente
                db.query(ItemFiscal).filter(ItemFiscal.documento_id == doc_orm.id).delete(synchronize_session=False)
                atualizados += 1
            else:
                doc_orm = DocumentoFiscal(usuario_id=usuario_id, chave_acesso=d["chave_acesso"])
                db.add(doc_orm)
                db.flush()
                inseridos += 1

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
                db.add(ItemFiscal(documento_id=doc_orm.id, usuario_id=usuario_id, **it))

        db.commit()
        return inseridos, atualizados
    finally:
        db.close()


def _recalcular_auditoria_usuario(usuario_id: int) -> int:
    db = SessionLocal()
    try:
        regras = db.query(RegraTributaria).filter(RegraTributaria.usuario_id == usuario_id).all()
        docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id).all()
        alterados = 0
        for d in docs:
            if not d.xml_raw:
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
                db.add(ItemFiscal(documento_id=d.id, usuario_id=usuario_id, **it))
            alterados += 1
        db.commit()
        return alterados
    finally:
        db.close()


def _excluir_lote_usuario(usuario_id: int, lote_id: int) -> None:
    db = SessionLocal()
    try:
        doc_ids = [r[0] for r in db.query(DocumentoFiscal.id).filter(DocumentoFiscal.usuario_id == usuario_id, DocumentoFiscal.lote_id == lote_id).all()]
        if doc_ids:
            db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(doc_ids)).delete(synchronize_session=False)
        db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id, DocumentoFiscal.lote_id == lote_id).delete(synchronize_session=False)
        db.query(LoteImportacao).filter(LoteImportacao.usuario_id == usuario_id, LoteImportacao.id == lote_id).delete(synchronize_session=False)
        db.commit()
    finally:
        db.close()


def _limpar_dados_usuario(usuario_id: int) -> None:
    db = SessionLocal()
    try:
        db.query(ItemFiscal).filter(ItemFiscal.usuario_id == usuario_id).delete(synchronize_session=False)
        db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id).delete(synchronize_session=False)
        db.query(LoteImportacao).filter(LoteImportacao.usuario_id == usuario_id).delete(synchronize_session=False)
        db.commit()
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
            if
