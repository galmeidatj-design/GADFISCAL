import base64
import html as _html
import importlib.util
import io
import json
import os
import re
import zipfile
import hashlib
from dataclasses import dataclass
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
    text,
)
from sqlalchemy.orm import declarative_base, sessionmaker, relationship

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


def cruzar_e_agrupar_xml_sped(
    df_itens: pd.DataFrame,
    df_conciliacao_sped: pd.DataFrame,
    tolerancia_rs: float = 0.05,
) -> Dict[str, pd.DataFrame]:
    """
    Cruza e agrupa diferenças entre itens fiscais (XML) e conciliação SPED EFD-Contribuições
    por causa raiz para resolução em lote.
    """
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
    """
    Gera checklist e mensagens prontas para WhatsApp e e-mail a partir das pendências do cliente.
    """
    cnpj_fmt = formatar_cnpj_cpf(cnpj) if cnpj and cnpj != "TODOS" else "Todos os CNPJs"
    comp_fmt = competencia if competencia and competencia != "TODAS" else "Período atual"

    if df_pendencias is None or df_pendencias.empty:
        return {
            "tem_pendencia": False,
            "msg_whatsapp": (
                f"Olá {nome_cliente}, conferimos a competência {comp_fmt} ({cnpj_fmt}) "
                f"e não há pendências abertas no momento."
            ),
            "msg_email": (
                f"Assunto: Fechamento Fiscal {comp_fmt} - {nome_cliente}\n\n"
                f"Olá {nome_cliente},\n\nA conferência da competência {comp_fmt} ({cnpj_fmt}) "
                f"não identificou pendências pendentes neste momento.\n\nAtenciosamente,\nEquipe Fiscal"
            ),
            "df_exportacao": pd.DataFrame(),
        }

    contagem = df_pendencias["categoria"].value_counts().to_dict() if "categoria" in df_pendencias.columns else {}
    impacto_total = q2(
        sum(to_decimal(v, ZERO) for v in df_pendencias.get("impacto_rs", pd.Series(dtype=float)))
    )
    resumo_curto = ", ".join(f"{qtd}x {cat}" for cat, qtd in contagem.items()) or f"{len(df_pendencias)} pendência(s)"

    linhas_det = []
    for _, row in df_pendencias.iterrows():
        doc = str(row.get("numero_doc") or "").strip() or "--"
        forn = str(row.get("cliente_fornecedor") or "").strip() or "N/I"
        cat = str(row.get("categoria") or "").strip() or "Pendência"
        obs = str(row.get("resumo_pendencia") or "").strip()
        linhas_det.append(f"- [{cat}] Doc {doc} | {forn}: {obs}")

    bloco_lista = "\n".join(linhas_det[:40])
    msg_whatsapp = (
        f"Olá {nome_cliente}, estamos no fechamento fiscal da competência {comp_fmt} ({cnpj_fmt}).\n"
        f"Para avançar sem atrasos, precisamos do retorno {prazo_envio}:\n"
        f"• Pendências: {resumo_curto}\n"
        f"• Impacto mapeado: {fmt_brl(impacto_total)}\n"
        f"Assim que enviar ou confirmar, seguimos com a apuração. Obrigado!"
    )
    msg_email = (
        f"Assunto: Pendências de Fechamento Fiscal - {nome_cliente} ({comp_fmt})\n\n"
        f"Olá {nome_cliente},\n\n"
        f"Na conferência da competência {comp_fmt} ({cnpj_fmt}), identificamos itens que dependem de "
        f"envio, confirmação ou ajuste para concluir o fechamento:\n"
        f"- Resumo: {resumo_curto}\n"
        f"- Impacto total mapeado: {fmt_brl(impacto_total)}\n\n"
        f"Itens pendentes:\n{bloco_lista}\n\n"
        f"Pedimos o retorno {prazo_envio}.\n\nAtenciosamente,\nEquipe Fiscal"
    )

    return {
        "tem_pendencia": True,
        "msg_whatsapp": msg_whatsapp,
        "msg_email": msg_email,
        "df_exportacao": df_pendencias.copy(),
    }


def main() -> None:
    st.markdown(
        """
        <div class="gadfiscal-banner" style="margin-bottom: 1.0rem;">
            <div class="gadfiscal-pills-row">
                <span class="gadfiscal-pill-dark">GADFISCAL v4.4</span>
                <span class="gadfiscal-pill-amber">IBS / CBS / PIS / COFINS</span>
                <span class="gadfiscal-pill-dark">XML × SPED EFD-CONTRIBUIÇÕES</span>
            </div>
            <h1 class="gadfiscal-title">Painel de Auditoria Fiscal</h1>
            <p class="gadfiscal-meta">Conexão resiliente (PostgreSQL / SQLite), cruzamento por causa raiz e cobrança automática ao cliente.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if DB_FALLBACK_AVISO:
        st.warning(DB_FALLBACK_AVISO)

    st.info(
        "Módulos atualizados carregados: normalização segura de banco (`_normalizar_db_url`), "
        "cruzamento/agrupamento (`cruzar_e_agrupar_xml_sped`) e cobrança/checklist ao cliente (`gerar_cobranca_cliente`)."
    )


if __name__ == "__main__":
    main()
