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
        max-width: 1480px;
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
    .kpi-value-blue { font-size: 1.42rem; font-weight: 800; color: #0284c7; line-height: 1.2; }
    .kpi-value-purple { font-size: 1.42rem; font-weight: 800; color: #6d28d9; line-height: 1.2; }
    .kpi-value-green { font-size: 1.42rem; font-weight: 800; color: #15803d; line-height: 1.2; }
    .kpi-value-amber { font-size: 1.42rem; font-weight: 800; color: #b45309; line-height: 1.2; }
    .kpi-value-red { font-size: 1.42rem; font-weight: 800; color: #dc2626; line-height: 1.2; }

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


def _selecionar_regra(regras: List[RegraTributaria], crt_emit: str, cfop: str, ncm: str) -> Optional[RegraTributaria]:
    ativas = [r for r in regras if r.ativa]
    ativas.sort(key=lambda r: (r.prioridade or 100, r.id or 0))
    for r in ativas:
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

        regra = _selecionar_regra(regras, crt_emit, cfop, ncm)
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
            motivos_it.append(f"PIS XML {fmt_brl(v_pis_x)} vs Esp. {fmt_brl(v_pis_e)}")
        if abs(q2(v_cofins_x - v_cof_e)) > TOLERANCIA_DECIMAL or (v_cof_e == ZERO and v_cof_x > ZERO):
            motivos_it.append(f"COFINS XML {fmt_brl(v_cofins_x)} vs Esp. {fmt_brl(v_cof_e)}")
        if abs(q2((v_ibs_uf_x + v_ibs_mun_x + v_cbs_x) - (v_ibs_uf_e + v_ibs_mun_e + v_cbs_e))) > TOLERANCIA_DECIMAL:
            motivos_it.append("IBS/CBS divergente da regra")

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
        lote = LoteImportacao(
            usuario_id=usuario_id,
            nome_arquivo=nome_lote[:255],
            hash_lote=hashlib.sha256(f"{usuario_id}:{nome_lote}:{len(docs_parseados)}".encode("utf-8")).hexdigest(),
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
        f"Olá {nome_cliente},\n\nIdentificamos pendências para o fechamento da competência {comp_fmt} ({cnpj_fmt}):\n"
        f"- Resumo: {resumo_curto}\n- Impacto mapeado: {fmt_brl(impacto_total)}\n\n"
        f"Itens:\n{bloco}\n\nRetorno {prazo_envio}."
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


def _tela_login() -> None:
    st.markdown(
        """
        <div class="gadfiscal-banner" style="margin-bottom: 1.2rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">GADFISCAL v4.6</span>
                <span class="gadfiscal-pill-amber">IBS / CBS / PIS / COFINS</span>
            </div>
            <h1 class="gadfiscal-title">Painel de Auditoria Fiscal</h1>
            <p class="gadfiscal-meta">Acesso ao sistema de auditoria de XML NF-e/NFC-e e conciliação SPED.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    _, col_c, _ = st.columns([1, 1.3, 1])
    with col_c:
        with st.container(border=True):
            st.subheader("Entrar")
            with st.form("form_login_v46"):
                usr = st.text_input("Usuário", value="admin")
                pwd = st.text_input("Senha", type="password", value="admin123")
                if st.form_submit_button("Acessar Painel", type="primary", use_container_width=True):
                    u = _autenticar(usr, pwd)
                    if u:
                        st.session_state["usuario_id"] = u.id
                        st.session_state["usuario_nome"] = u.nome
                        st.rerun()
                    else:
                        st.error("Usuário ou senha inválidos.")


def main() -> None:
    if "usuario_id" not in st.session_state:
        _tela_login()
        return

    usuario_id = int(st.session_state["usuario_id"])
    usuario_nome = st.session_state.get("usuario_nome", "Auditor")

    db = SessionLocal()
    try:
        docs = db.query(DocumentoFiscal).filter(DocumentoFiscal.usuario_id == usuario_id).order_by(DocumentoFiscal.id.desc()).all()
        doc_ids = [d.id for d in docs]
        itens = db.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(doc_ids)).all() if doc_ids else []
        controles = db.query(ControleCreditoMensal).filter(ControleCreditoMensal.usuario_id == usuario_id).all()
        regras = db.query(RegraTributaria).filter(RegraTributaria.usuario_id == usuario_id).order_by(RegraTributaria.prioridade.asc()).all()
        lotes = db.query(LoteImportacao).filter(LoteImportacao.usuario_id == usuario_id).order_by(LoteImportacao.id.desc()).all()
    finally:
        db.close()

    with st.sidebar:
        st.markdown("### ⚙️ Filtros e Sessão")
        comps = ["TODAS"] + sorted({d.competencia for d in docs if d.competencia}, reverse=True)
        comp_sel = st.selectbox("Competência", comps)
        cnpjs = ["TODOS"] + sorted({d.cnpj_emitente for d in docs if d.cnpj_emitente})
        cnpj_sel = st.selectbox("CNPJ Emitente", cnpjs)
        status_sel = st.selectbox("Status Auditoria", ["TODOS", "CONFORME", "DIVERGENTE"])
        st.divider()
        if st.button("🔄 Recalcular Auditoria", use_container_width=True):
            qtd_rec = _recalcular_auditoria_usuario(usuario_id)
            st.success(f"Auditoria recalculada em {qtd_rec} documento(s).")
            st.rerun()
        if st.button("Sair", use_container_width=True):
            st.session_state.pop("usuario_id", None)
            st.rerun()

    docs_f = docs
    if comp_sel != "TODAS":
        docs_f = [d for d in docs_f if d.competencia == comp_sel]
    if cnpj_sel != "TODOS":
        docs_f = [d for d in docs_f if d.cnpj_emitente == cnpj_sel]
    if status_sel != "TODOS":
        docs_f = [d for d in docs_f if d.status_auditoria == status_sel]

    ids_f = {d.id for d in docs_f}
    itens_f = [it for it in itens if it.documento_id in ids_f]

    total_docs = len(docs_f)
    total_nf = sum(to_decimal(d.valor_total_nf, ZERO) for d in docs_f)
    total_ibs_cbs_xml = sum(
        to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)
        for d in docs_f
    )
    total_ibs_cbs_esp = sum(to_decimal(d.valor_ibs_cbs_esperado, ZERO) for d in docs_f)
    qtd_div = sum(1 for d in docs_f if d.status_auditoria == "DIVERGENTE")

    st.markdown(
        f"""
        <div class="gadfiscal-banner" style="margin-bottom: 0.9rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">GADFISCAL v4.6</span>
                <span class="gadfiscal-pill-amber">IBS / CBS / PIS / COFINS</span>
                <span class="gadfiscal-pill-dark">COMPETÊNCIA: {_html.escape(comp_sel)}</span>
            </div>
            <h1 class="gadfiscal-title">Painel de Auditoria Fiscal</h1>
            <p class="gadfiscal-meta">Operador: <strong>{_html.escape(usuario_nome)}</strong></p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if DB_FALLBACK_AVISO:
        st.warning(DB_FALLBACK_AVISO)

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

    abas = st.tabs(
        [
            "📊 Visão Geral",
            "🧾 Auditoria de Itens",
            "⚠️ Divergências e Cobrança",
            "💳 Cruzamento XML × SPED",
            "📂 Importar XMLs e ZIPs",
            "📌 Regras Tributárias",
            "📦 Lotes e Exportação",
        ]
    )

    with abas[0]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Documentos Auditados</div>', unsafe_allow_html=True)
        if docs_f:
            df_d = pd.DataFrame(
                [
                    {
                        "NF": d.numero_nf,
                        "Série": d.serie_nf,
                        "Competência": d.competencia,
                        "CNPJ": formatar_cnpj_cpf(d.cnpj_emitente),
                        "Emitente": d.nome_emitente,
                        "UF": d.uf_emitente,
                        "Valor NF": d.valor_total_nf,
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
        else:
            st.info("Nenhum documento encontrado para o filtro atual.")
        st.markdown("</div>", unsafe_allow_html=True)

    with abas[1]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Auditoria por Item</div>', unsafe_allow_html=True)
        if itens_f:
            mapa_d = {d.id: d for d in docs_f}
            df_i = pd.DataFrame(
                [
                    {
                        "NF": mapa_d.get(it.documento_id).numero_nf if mapa_d.get(it.documento_id) else "",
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
        st.markdown('<div class="section-title">Divergências e Cobrança ao Cliente</div>', unsafe_allow_html=True)
        divs = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]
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
            for d in divs
        ]
        pacote = gerar_cobranca_cliente(
            pd.DataFrame(pend_rows),
            nome_cliente=usuario_nome,
            cnpj=cnpj_sel,
            competencia=comp_sel,
        )
        if not pacote["tem_pendencia"]:
            st.success("Nenhuma divergência pendente neste recorte.")
        else:
            st.dataframe(pacote["df_exportacao"], use_container_width=True, hide_index=True)
            c_wa, c_em = st.columns(2)
            with c_wa:
                st.markdown("**Mensagem WhatsApp**")
                st.code(pacote["msg_whatsapp"], language=None)
            with c_em:
                st.markdown("**Mensagem E-mail**")
                st.code(pacote["msg_email"], language=None)
        st.markdown("</div>", unsafe_allow_html=True)

    with abas[3]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Cruzamento e Agrupamento XML × SPED</div>', unsafe_allow_html=True)
        mapa_d = {d.id: d for d in docs_f}
        df_it_raw = pd.DataFrame(
            [
                {
                    "fornecedor": (mapa_d.get(it.documento_id).nome_emitente if mapa_d.get(it.documento_id) else "") or "Não informado",
                    "cnpj_emitente": (mapa_d.get(it.documento_id).cnpj_emitente if mapa_d.get(it.documento_id) else ""),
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
        df_ctrl_raw = pd.DataFrame(
            [
                {
                    "Competência": c.competencia,
                    "CNPJ": formatar_cnpj_cpf(c.cnpj),
                    "Empresa": c.nome_empresa,
                    "Crédito PIS SPED": c.credito_pis_sped,
                    "Crédito COFINS SPED": c.credito_cofins_sped,
                    "Dif. (SPED - XML)": round(float(to_decimal(c.credito_pis_sped, ZERO) + to_decimal(c.credito_cofins_sped, ZERO)), 2),
                }
                for c in controles
            ]
        )
        res_c = cruzar_e_agrupar_xml_sped(df_it_raw, df_ctrl_raw)
        if not res_c["agrupamento_itens"].empty:
            st.markdown("#### Agrupamento por Causa Raiz (Itens)")
            st.dataframe(res_c["agrupamento_itens"], use_container_width=True, hide_index=True)
        if not res_c["cruzamento_xml_sped"].empty:
            st.markdown("#### Controle de Créditos SPED")
            st.dataframe(res_c["cruzamento_xml_sped"], use_container_width=True, hide_index=True)

        st.divider()
        st.markdown("#### Lançar Controle Mensal SPED")
        with st.form("form_ctrl_sped"):
            fc1, fc2, fc3 = st.columns(3)
            c_comp = fc1.text_input("Competência (AAAA-MM)", value=comp_sel if comp_sel != "TODAS" else "2026-01")
            c_cnpj = fc2.text_input("CNPJ", value="")
            c_emp = fc3.text_input("Empresa", value="")
            fc4, fc5 = st.columns(2)
            c_pis = fc4.number_input("Crédito PIS SPED (R$)", min_value=0.0, step=10.0, format="%.2f")
            c_cof = fc5.number_input("Crédito COFINS SPED (R$)", min_value=0.0, step=10.0, format="%.2f")
            if st.form_submit_button("Salvar Controle SPED", type="primary"):
                db_s = SessionLocal()
                try:
                    db_s.add(
                        ControleCreditoMensal(
                            usuario_id=usuario_id,
                            competencia=c_comp.strip(),
                            cnpj=somente_digitos(c_cnpj),
                            nome_empresa=c_emp.strip(),
                            credito_pis_sped=float(c_pis),
                            credito_cofins_sped=float(c_cof),
                        )
                    )
                    db_s.commit()
                finally:
                    db_s.close()
                st.success("Controle SPED salvo.")
                st.rerun()
        st.markdown("</div>", unsafe_allow_html=True)

    with abas[4]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Importar XMLs ou ZIPs</div>', unsafe_allow_html=True)
        ups = st.file_uploader("Selecione arquivos .xml ou .zip", type=["xml", "zip"], accept_multiple_files=True)
        if st.button("Importar e Auditar", type="primary", disabled=not ups):
            extraidos = _extrair_xmls_upload(ups)
            parsed_ok = []
            for _, b in extraidos:
                p = _parsear_xml_nfe(b, regras)
                if p:
                    parsed_ok.append(p)
            if parsed_ok:
                ins, upd = _persistir_xmls(usuario_id, ups[0].name if len(ups) == 1 else f"Lote ({len(ups)} arq.)", parsed_ok)
                st.success(f"Importado com sucesso! Novas: {ins} | Atualizadas: {upd}")
                st.rerun()
            else:
                st.warning("Nenhum XML de NF-e/NFC-e válido encontrado.")
        st.markdown("</div>", unsafe_allow_html=True)

    with abas[5]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Regras Tributárias</div>', unsafe_allow_html=True)
        if regras:
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "ID": r.id,
                            "Nome": r.nome_regra,
                            "Ativa": r.ativa,
                            "Prioridade": r.prioridade,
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
            ibs_r = r6.number_input("IBS UF (%)", min_value=0.0, max_value=100.0, step=0.05, format="%.2f")
            r7, r8, r9 = st.columns(3)
            cbs_r = r7.number_input("CBS (%)", min_value=0.0, max_value=100.0, step=0.05, format="%.2f")
            pis_r = r8.number_input("PIS (%)", min_value=0.0, max_value=100.0, step=0.05, format="%.2f")
            cof_r = r9.number_input("COFINS (%)", min_value=0.0, max_value=100.0, step=0.05, format="%.2f")
            if st.form_submit_button("Adicionar Regra", type="primary"):
                if nome_r.strip():
                    db_r = SessionLocal()
                    try:
                        db_r.add(
                            RegraTributaria(
                                usuario_id=usuario_id,
                                nome_regra=nome_r.strip(),
                                ativa=True,
                                prioridade=int(prio_r),
                                crt_emitente=crt_r.strip(),
                                cfop=cfop_r.strip(),
                                ncm_prefixo=ncm_r.strip(),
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

    with abas[6]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">Lotes Importados e Exportação</div>', unsafe_allow_html=True)
        if lotes:
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "ID": l.id,
                            "Arquivo": l.nome_arquivo,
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
        df_exp_docs = pd.DataFrame(
            [
                {
                    "NF": d.numero_nf,
                    "Competência": d.competencia,
                    "CNPJ": formatar_cnpj_cpf(d.cnpj_emitente),
                    "Emitente": d.nome_emitente,
                    "Valor NF": d.valor_total_nf,
                    "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                    "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                    "Status": d.status_auditoria,
                }
                for d in docs_f
            ]
        )
        xlsx_bytes = _exportar_xlsx({"Documentos": df_exp_docs})
        st.download_button(
            "⬇️ Exportar Relatório",
            data=xlsx_bytes,
            file_name="gadfiscal_auditoria.xlsx" if OPENPYXL_AVAILABLE else "gadfiscal_auditoria.csv",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if OPENPYXL_AVAILABLE else "text/csv",
        )
        st.markdown("</div>", unsafe_allow_html=True)


if __name__ == "__main__":
    main()
