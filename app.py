from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import hashlib
import hmac
import io
import json
import os
import platform
import re
import secrets
import socket
import time
import xml.etree.ElementTree as ET

import pandas as pd
import psycopg2
from psycopg2.extras import RealDictCursor
import streamlit as st

st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal NF-e",
    page_icon="🛡️",
    layout="wide",
)

# ---------------------------------------------------------------------------
# Helpers numéricos de precisão fiscal (Decimal / ROUND_HALF_UP)
# ---------------------------------------------------------------------------
CENT = Decimal("0.01")
PCT_QUANT = Decimal("0.0001")
_SENTINELA_NUM = Decimal("-999999999.9999")

UFS_BRASIL = {
    "AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO",
    "MA", "MG", "MS", "MT", "PA", "PB", "PE", "PI", "PR",
    "RJ", "RN", "RO", "RR", "RS", "SC", "SE", "SP", "TO",
}

CODIGO_UF_IBGE = {
    "11": "RO", "12": "AC", "13": "AM", "14": "RR", "15": "PA", "16": "AP", "17": "TO",
    "21": "MA", "22": "PI", "23": "CE", "24": "RN", "25": "PB", "26": "PE", "27": "AL",
    "28": "SE", "29": "BA", "31": "MG", "32": "ES", "33": "RJ", "35": "SP",
    "41": "PR", "42": "SC", "43": "RS",
    "50": "MS", "51": "MT", "52": "GO", "53": "DF",
}

# Alíquotas internas de referência por UF (inclui FECP/FCP quando aplicável como referência).
# Em produção, pode ser ajustada/consultada via tabela gadfiscal_aliquotas_uf no banco.
ALIQUOTAS_UF_PADRAO = {
    "AC": {"interna": Decimal("19.00"), "fcp": Decimal("0.00")},
    "AL": {"interna": Decimal("19.00"), "fcp": Decimal("2.00")},
    "AM": {"interna": Decimal("20.00"), "fcp": Decimal("0.00")},
    "AP": {"interna": Decimal("18.00"), "fcp": Decimal("0.00")},
    "BA": {"interna": Decimal("20.50"), "fcp": Decimal("0.00")},
    "CE": {"interna": Decimal("20.00"), "fcp": Decimal("2.00")},
    "DF": {"interna": Decimal("20.00"), "fcp": Decimal("0.00")},
    "ES": {"interna": Decimal("17.00"), "fcp": Decimal("0.00")},
    "GO": {"interna": Decimal("19.00"), "fcp": Decimal("2.00")},
    "MA": {"interna": Decimal("22.00"), "fcp": Decimal("2.00")},
    "MG": {"interna": Decimal("18.00"), "fcp": Decimal("2.00")},
    "MS": {"interna": Decimal("17.00"), "fcp": Decimal("0.00")},
    "MT": {"interna": Decimal("17.00"), "fcp": Decimal("0.00")},
    "PA": {"interna": Decimal("19.00"), "fcp": Decimal("0.00")},
    "PB": {"interna": Decimal("20.00"), "fcp": Decimal("2.00")},
    "PE": {"interna": Decimal("20.50"), "fcp": Decimal("2.00")},
    "PI": {"interna": Decimal("22.50"), "fcp": Decimal("2.00")},
    "PR": {"interna": Decimal("19.50"), "fcp": Decimal("0.00")},
    "RJ": {"interna": Decimal("22.00"), "fcp": Decimal("2.00")},
    "RN": {"interna": Decimal("20.00"), "fcp": Decimal("0.00")},
    "RO": {"interna": Decimal("19.50"), "fcp": Decimal("0.00")},
    "RR": {"interna": Decimal("20.00"), "fcp": Decimal("0.00")},
    "RS": {"interna": Decimal("17.00"), "fcp": Decimal("2.00")},
    "SC": {"interna": Decimal("17.00"), "fcp": Decimal("0.00")},
    "SE": {"interna": Decimal("19.00"), "fcp": Decimal("2.00")},
    "SP": {"interna": Decimal("18.00"), "fcp": Decimal("0.00")},
    "TO": {"interna": Decimal("20.00"), "fcp": Decimal("0.00")},
}

UFS_SUL_SUDESTE_EXCETO_ES = {"RS", "SC", "PR", "SP", "RJ", "MG"}
DESTINOS_ALIQ_7_SUL_SUDESTE = {
    "AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA",
    "MS", "MT", "PA", "PB", "PE", "PI", "RN", "RO", "RR", "SE", "TO",
}


def _d(val, padrao: str = "0") -> Decimal:
    padrao_dec = Decimal(str(padrao))
    if val is None:
        return padrao_dec
    if isinstance(val, Decimal):
        return padrao_dec if (val.is_nan() or val.is_infinite()) else val
    if isinstance(val, (int, float)):
        try:
            dec = Decimal(str(val))
            return padrao_dec if (dec.is_nan() or dec.is_infinite()) else dec
        except InvalidOperation:
            return padrao_dec

    txt = str(val).strip().replace(" ", "")
    if not txt:
        return padrao_dec

    txt = re.sub(r"[^0-9,.\-+]", "", txt)
    if not txt or txt in ("+", "-", ".", ","):
        return padrao_dec

    if "," in txt and "." in txt:
        if txt.rfind(",") > txt.rfind("."):
            txt = txt.replace(".", "").replace(",", ".")
        else:
            txt = txt.replace(",", "")
    elif "," in txt:
        txt = txt.replace(",", ".")

    try:
        dec = Decimal(txt)
        return padrao_dec if (dec.is_nan() or dec.is_infinite()) else dec
    except InvalidOperation:
        return padrao_dec


def _r2(val) -> Decimal:
    return _d(val).quantize(CENT, rounding=ROUND_HALF_UP)


def _r4(val) -> Decimal:
    return _d(val).quantize(PCT_QUANT, rounding=ROUND_HALF_UP)


def _float_seguro(val) -> float:
    return float(_d(val))


def normalizar_uf(uf_ou_cod: str) -> str:
    s = str(uf_ou_cod or "").upper().strip()
    if s in CODIGO_UF_IBGE:
        return CODIGO_UF_IBGE[s]
    if s in UFS_BRASIL:
        return s
    return s


def normalizar_ncm(ncm: str) -> str:
    return re.sub(r"\D", "", str(ncm or ""))


def normalizar_cest(cest: str) -> str:
    return re.sub(r"\D", "", str(cest or ""))


def aliquota_interestadual_esperada(
    uf_origem: str,
    uf_destino: str,
    origem_mercadoria: str = "0",
    mapa_aliquotas_uf: dict[str, dict[str, Decimal]] | None = None,
) -> Decimal:
    uo = normalizar_uf(uf_origem)
    ud = normalizar_uf(uf_destino)
    orig = str(origem_mercadoria or "0").strip()
    ref_map = mapa_aliquotas_uf or ALIQUOTAS_UF_PADRAO

    if not uo or not ud or uo == ud:
        return _r4(ref_map.get(ud or uo, {}).get("interna", Decimal("18.00")))

    if orig in {"1", "2", "3", "8"}:
        return Decimal("4.0000")

    if uo in UFS_SUL_SUDESTE_EXCETO_ES and ud in DESTINOS_ALIQ_7_SUL_SUDESTE:
        return Decimal("7.0000")

    return Decimal("12.0000")


def validar_ncm_cest_uf_item(
    ncm: str,
    cest: str,
    cfop: str,
    cst_icms: str,
    origem_mercadoria: str,
    uf_emit: str,
    uf_dest: str,
    aliq_icms_inf: Decimal,
    aliq_fcp_inf: Decimal,
    mapa_ncm_cest: dict[str, set[str]] | None = None,
    mapa_aliquotas_uf: dict[str, dict[str, Decimal]] | None = None,
) -> tuple[bool, list[str], dict]:
    """
    Valida NCM (8 dígitos), CEST (7 dígitos, vínculo NCMxCEST e exigência em ST)
    e Alíquota ICMS / FCP por UF (interna vs. interestadual e origem da mercadoria).
    """
    msgs: list[str] = []
    ref_uf_map = mapa_aliquotas_uf or ALIQUOTAS_UF_PADRAO

    ncm_limpo = normalizar_ncm(ncm)
    cest_limpo = normalizar_cest(cest)
    cfop_limpo = re.sub(r"\D", "", str(cfop or ""))
    cst_limpo = re.sub(r"\W", "", str(cst_icms or "")).upper()
    orig_limpo = re.sub(r"\D", "", str(origem_mercadoria or "0"))[:1] or "0"

    uo = normalizar_uf(uf_emit)
    ud = normalizar_uf(uf_dest)

    # 1. NCM
    if not re.fullmatch(r"\d{8}", ncm_limpo):
        msgs.append(f"NCM '{ncm or 'N/I'}' inválido ou fora do padrão de 8 dígitos")

    # 2. CEST e ICMS-ST
    cst_numerico = re.sub(r"\D", "", cst_limpo)
    indica_st = cst_numerico in {"10", "30", "60", "70", "201", "202", "203", "500"} or cfop_limpo.endswith(
        ("401", "402", "403", "404", "405", "408", "409", "410", "411", "414", "415")
    )

    if cest_limpo:
        if not re.fullmatch(r"\d{7}", cest_limpo):
            msgs.append(f"CEST '{cest}' inválido (esperado 7 dígitos numéricos)")
        elif mapa_ncm_cest and len(ncm_limpo) == 8 and ncm_limpo in mapa_ncm_cest:
            permitidos = mapa_ncm_cest[ncm_limpo]
            if permitidos and cest_limpo not in permitidos:
                msgs.append(
                    f"CEST {cest_limpo} não compatível com NCM {ncm_limpo} na tabela de referência"
                )
    elif indica_st:
        msgs.append(
            f"Operação com indicativo de ICMS-ST (CST/CFOP {cst_limpo or cfop_limpo or 'N/I'}) sem CEST informado"
        )

    # 3. Alíquotas por UF
    uf_ref = ud if ud in ref_uf_map else (uo if uo in ref_uf_map else "")
    aliq_esperada = Decimal("0.0000")
    fcp_esperado = Decimal("0.0000")
    tipo_regra = ""

    if ud and ud not in UFS_BRASIL:
        msgs.append(f"UF de destino '{ud}' inválida")

    if uf_ref in ref_uf_map:
        fcp_esperado = _r4(ref_uf_map[uf_ref].get("fcp", Decimal("0.00")))
        if uo and ud and uo != ud:
            aliq_esperada = _r4(
                aliquota_interestadual_esperada(uo, ud, orig_limpo, mapa_aliquotas_uf=ref_uf_map)
            )
            tipo_regra = f"Interestadual {uo}->{ud} (orig {orig_limpo})"
        else:
            aliq_esperada = _r4(ref_uf_map[uf_ref].get("interna", Decimal("18.00")))
            tipo_regra = f"Interna {uf_ref}"

        cst_sem_aliquota_padrao = cst_numerico in {"40", "41", "50", "60", "102", "103", "300", "400", "500"}
        if not cst_sem_aliquota_padrao and _r4(aliq_icms_inf) > Decimal("0"):
            if abs(_r4(aliq_icms_inf) - aliq_esperada) > Decimal("0.05"):
                msgs.append(
                    f"Alíquota ICMS ({_r2(aliq_icms_inf):.2f}%) diverge da referência {tipo_regra} ({_r2(aliq_esperada):.2f}%)"
                )

        if _r4(aliq_fcp_inf) > Decimal("0") and abs(_r4(aliq_fcp_inf) - fcp_esperado) > Decimal("0.05"):
            msgs.append(
                f"Alíquota FCP/FECP ({_r2(aliq_fcp_inf):.2f}%) diverge da referência da UF {uf_ref} ({_r2(fcp_esperado):.2f}%)"
            )

    meta = {
        "ncm_limpo": ncm_limpo,
        "cest_limpo": cest_limpo,
        "uf_origem": uo,
        "uf_destino": ud,
        "tipo_regra_uf": tipo_regra,
        "aliq_icms_esperada": _float_seguro(aliq_esperada),
        "aliq_fcp_esperada": _float_seguro(fcp_esperado),
    }
    return (len(msgs) > 0), msgs, meta


# ---------------------------------------------------------------------------
# Estilo visual (Banner de login maior, campos compactos, botão azul e KPIs)
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.0rem;
            padding-bottom: 2rem;
        }
        div[data-testid="stSelectbox"] label {
            display: none;
        }
        div[data-testid="stSelectbox"] [data-baseweb="select"] {
            background-color: #ffffff !important;
            border: 1px solid #cbd5e1 !important;
            border-radius: 10px !important;
            min-height: 40px !important;
        }
        div[data-testid="stSelectbox"] [data-baseweb="select"] > div {
            background-color: transparent !important;
            color: #0f172a !important;
            opacity: 1 !important;
            visibility: visible !important;
        }
        div[data-testid="stSelectbox"] [data-baseweb="select"] span,
        div[data-testid="stSelectbox"] [data-baseweb="select"] div[class*="value"],
        div[data-testid="stSelectbox"] [data-baseweb="select"] div[class*="singleValue"],
        div[data-testid="stSelectbox"] [data-baseweb="select"] div[class*="placeholder"] {
            color: #0f172a !important;
            -webkit-text-fill-color: #0f172a !important;
            opacity: 1 !important;
            visibility: visible !important;
            background: transparent !important;
        }
        div[data-testid="stSelectbox"] svg {
            fill: #334155 !important;
            color: #334155 !important;
        }
        .login-banner {
            background: linear-gradient(115deg, #071e3d 0%, #10376b 55%, #19647e 100%);
            color: #ffffff;
            padding: 1.5rem 1.8rem;
            border-radius: 14px;
            box-shadow: 0 6px 18px rgba(7, 30, 61, 0.16);
            margin-bottom: 1.1rem;
        }
        .login-banner h2 {
            color: #ffffff !important;
            margin: 0.45rem 0 0.4rem 0 !important;
            font-size: 1.9rem !important;
            font-weight: 800 !important;
            line-height: 1.15 !important;
        }
        .login-banner p {
            color: #dbeafe;
            margin: 0;
            font-size: 0.92rem;
        }
        .login-campos-box div[data-testid="stForm"] {
            padding: 0.9rem 1.05rem !important;
            border-radius: 12px !important;
        }
        .login-campos-box div[data-testid="stForm"] input {
            padding-top: 0.35rem !important;
            padding-bottom: 0.35rem !important;
            font-size: 0.9rem !important;
        }
        .btn-logo-gadfiscal > button {
            background: linear-gradient(90deg, #0b5ed7 0%, #1d70b8 100%) !important;
            color: #ffffff !important;
            -webkit-text-fill-color: #ffffff !important;
            border: none !important;
            border-radius: 10px !important;
            font-weight: 800 !important;
            padding: 0.45rem 1.1rem !important;
            min-height: 40px !important;
            box-shadow: 0 3px 10px rgba(11, 94, 215, 0.25) !important;
            width: auto !important;
        }
        .dica-menu-topo {
            color: #374151;
            font-size: 0.85rem;
            padding-top: 0.55rem;
        }
        .hero-banner {
            background: linear-gradient(115deg, #071e3d 0%, #10376b 55%, #19647e 100%);
            color: #ffffff;
            padding: 1.5rem 1.8rem;
            border-radius: 14px;
            box-shadow: 0 6px 18px rgba(7, 30, 61, 0.16);
        }
        .hero-badges {
            display: flex;
            flex-wrap: wrap;
            gap: 0.5rem;
            margin-bottom: 0.75rem;
        }
        .badge-azul {
            background: rgba(255, 255, 255, 0.16);
            border: 1px solid rgba(255, 255, 255, 0.28);
            color: #e0f2fe;
            font-size: 0.72rem;
            font-weight: 700;
            letter-spacing: 0.04em;
            padding: 0.22rem 0.65rem;
            border-radius: 999px;
            text-transform: uppercase;
        }
        .badge-master {
            background: #78350f;
            border: 1px solid #f59e0b;
            color: #fef3c7;
            font-size: 0.72rem;
            font-weight: 800;
            letter-spacing: 0.04em;
            padding: 0.22rem 0.65rem;
            border-radius: 999px;
            text-transform: uppercase;
        }
        .hero-titulo {
            font-size: 2.1rem;
            font-weight: 800;
            line-height: 1.15;
            margin: 0 0 0.6rem 0;
            color: #ffffff;
        }
        .hero-meta {
            font-size: 0.86rem;
            color: #dbeafe;
            margin: 0;
        }
        .kpi-card {
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-top: 3px solid #38bdf8;
            border-radius: 12px;
            padding: 0.85rem 1rem;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
            min-height: 94px;
        }
        .kpi-card-docs {
            border-top-color: #0284c7;
        }
        .kpi-card-itens {
            border-top-color: #4f46e5;
        }
        .kpi-card-valor {
            border-top-color: #059669;
        }
        .kpi-card-ibs {
            border-top-color: #d97706;
        }
        .kpi-card-div-alerta {
            background: #fef2f2;
            border: 1px solid #fecaca;
            border-top: 3px solid #dc2626;
        }
        .kpi-label {
            font-size: 0.8rem;
            font-weight: 600;
            color: #4b5563;
            margin-bottom: 0.3rem;
        }
        .kpi-value {
            font-size: 1.35rem;
            font-weight: 800;
            color: #111827;
            line-height: 1.2;
            white-space: nowrap;
        }
        .kpi-val-docs {
            color: #0369a1;
        }
        .kpi-val-itens {
            color: #4338ca;
        }
        .kpi-val-valor {
            color: #047857;
        }
        .kpi-val-ibs {
            color: #b45309;
        }
        .kpi-val-div-alerta {
            color: #dc2626;
        }
        .motivo-box-ok {
            background: #f0fdf4;
            border: 1px solid #86efac;
            border-left: 4px solid #16a34a;
            border-radius: 10px;
            padding: 0.7rem 0.9rem;
            margin-bottom: 0.5rem;
        }
        .motivo-box-div {
            background: #fef2f2;
            border: 1px solid #fca5a5;
            border-left: 4px solid #dc2626;
            border-radius: 10px;
            padding: 0.7rem 0.9rem;
            margin-bottom: 0.5rem;
        }
        .motivo-titulo-ok {
            font-size: 0.75rem;
            font-weight: 800;
            color: #166534;
            text-transform: uppercase;
            margin-bottom: 0.2rem;
        }
        .motivo-titulo-div {
            font-size: 0.75rem;
            font-weight: 800;
            color: #991b1b;
            text-transform: uppercase;
            margin-bottom: 0.2rem;
        }
        .motivo-texto {
            font-size: 0.86rem;
            color: #1f2937;
        }
        .perm-card {
            background: #f8fafc;
            border: 1px solid #cbd5e1;
            border-radius: 10px;
            padding: 0.8rem 1rem;
            margin: 0.5rem 0 0.8rem 0;
        }
        .perm-libera {
            color: #166534;
            font-size: 0.86rem;
            margin-bottom: 0.3rem;
        }
        .perm-bloqueia {
            color: #991b1b;
            font-size: 0.86rem;
        }
        div[data-testid="stVerticalBlock"] > div:has(> div.stButton) > div.stButton > button {
            width: 100%;
            border-radius: 10px;
            font-weight: 600;
            padding: 0.55rem 0.9rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Conexão automática com o Supabase / PostgreSQL
# ---------------------------------------------------------------------------
def _ler_env_local(chave: str) -> str:
    if os.path.exists(".env"):
        try:
            with open(".env", "r", encoding="utf-8") as f:
                for linha in f:
                    linha = linha.strip()
                    if not linha or linha.startswith("#") or "=" not in linha:
                        continue
                    k, v = linha.split("=", 1)
                    if k.strip() == chave:
                        return v.strip().strip('"').strip("'")
        except Exception:
            pass
    return ""


def get_database_url() -> str:
    for chave in ("SUPABASE_DB_URL", "DATABASE_URL", "POSTGRES_URL", "DB_URL"):
        val = os.getenv(chave, "").strip()
        if val:
            return val
        try:
            if chave in st.secrets:
                s_val = str(st.secrets[chave]).strip()
                if s_val:
                    return s_val
        except Exception:
            pass
        env_val = _ler_env_local(chave)
        if env_val:
            return env_val

    try:
        if "supabase" in st.secrets and "db_url" in st.secrets["supabase"]:
            return str(st.secrets["supabase"]["db_url"]).strip()
    except Exception:
        pass

    return ""


def get_conn():
    db_url = get_database_url()
    if not db_url:
        raise RuntimeError(
            "URI do banco não encontrada. Configure SUPABASE_DB_URL ou DATABASE_URL."
        )
    return psycopg2.connect(db_url, cursor_factory=RealDictCursor)


# ---------------------------------------------------------------------------
# Senhas com Salt + PBKDF2-HMAC-SHA256, Permissões e Controle de Sessão
# ---------------------------------------------------------------------------
PBKDF2_ITERACOES = 200_000
MAX_TENTATIVAS_LOGIN = 5
TEMPO_BLOQUEIO_SEGUNDOS = 120
INATIVIDADE_MAX_SEGUNDOS_PADRAO = 900  # 15 minutos

REGIMES_TRIBUTARIOS = {
    "Lucro Real (Não Cumulativo)": {"pis": Decimal("1.65"), "cofins": Decimal("7.60")},
    "Lucro Presumido (Cumulativo)": {"pis": Decimal("0.65"), "cofins": Decimal("3.00")},
    "Simples Nacional": {"pis": Decimal("0.00"), "cofins": Decimal("0.00")},
}


def _serializar_json_forense(obj) -> str | None:
    if obj is None:
        return None
    return json.dumps(obj, ensure_ascii=False, default=str, sort_keys=True)


def gerar_hash_senha_pbkdf2(senha: str) -> str:
    salt_hex = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac(
        "sha256",
        senha.encode("utf-8"),
        bytes.fromhex(salt_hex),
        PBKDF2_ITERACOES,
    )
    return f"pbkdf2_sha256${PBKDF2_ITERACOES}${salt_hex}${dk.hex()}"


def verificar_senha_e_migrar(senha: str, hash_armazenado: str) -> tuple[bool, str | None]:
    armazenado = (hash_armazenado or "").strip()
    if not armazenado:
        return False, None

    if armazenado.startswith("pbkdf2_sha256$"):
        partes = armazenado.split("$")
        if len(partes) != 4:
            return False, None
        _, iter_str, salt_hex, esperado_hex = partes
        try:
            iteracoes = int(iter_str)
            salt_bytes = bytes.fromhex(salt_hex)
        except ValueError:
            return False, None
        calculado = hashlib.pbkdf2_hmac(
            "sha256",
            senha.encode("utf-8"),
            salt_bytes,
            iteracoes,
        ).hex()
        valido = hmac.compare_digest(calculado, esperado_hex)
        if valido and iteracoes < PBKDF2_ITERACOES:
            return True, gerar_hash_senha_pbkdf2(senha)
        return valido, None

    sha_legado = hashlib.sha256(senha.encode("utf-8")).hexdigest()
    if hmac.compare_digest(sha_legado, armazenado):
        return True, gerar_hash_senha_pbkdf2(senha)
    return False, None


def tem_permissao(perfil: str, acao: str) -> bool:
    p = (perfil or "").upper().strip()
    permissoes_por_perfil = {
        "MASTER": {
            "auditoria_sistema",
            "gerenciar_usuarios",
            "excluir_notas",
            "limpar_base",
            "ajustar_aliquotas",
            "importar_xml",
            "exportar",
        },
        "AUDITOR": {
            "ajustar_aliquotas",
            "importar_xml",
            "exportar",
        },
        "OPERADOR": {
            "importar_xml",
            "exportar",
        },
    }
    return acao in permissoes_por_perfil.get(p, set())


def obter_resumo_perfil(perfil: str) -> dict[str, str]:
    p = (perfil or "").upper().strip()
    if p == "MASTER":
        return {
            "titulo": "MASTER (Administração Total)",
            "libera": (
                "Auditoria completa imutável (usuário, máquina, IP, antes/depois JSON), importar/reimportar XMLs, "
                "alterar alíquotas de referência e tabelas NCM/CEST/UF, excluir notas, limpar base, cadastrar/alterar usuários e exportar .xlsx."
            ),
            "bloqueia": "Nenhum bloqueio de funcionalidade no sistema.",
        }
    if p == "AUDITOR":
        return {
            "titulo": "AUDITOR (Análise Fiscal e Parâmetros)",
            "libera": (
                "Importar/reimportar XMLs, alterar alíquotas de referência na importação, "
                "consultar divergências/itens/UF e exportar planilhas (.xlsx)."
            ),
            "bloqueia": (
                "Auditoria do sistema, excluir notas fiscais, limpar toda a base importada e cadastrar/alterar usuários."
            ),
        }
    return {
        "titulo": "OPERADOR (Operação e Consulta)",
        "libera": (
            "Importar/reimportar XMLs com as alíquotas padrão do sistema, "
            "consultar relatórios/divergências e exportar planilhas (.xlsx)."
        ),
        "bloqueia": (
            "Auditoria do sistema, editar alíquotas de referência na importação, excluir notas fiscais, "
            "limpar toda a base importada e cadastrar/alterar usuários."
        ),
    }


def render_guia_permissoes(perfil_selecionado: str | None = None):
    if perfil_selecionado:
        info = obter_resumo_perfil(perfil_selecionado)
        st.markdown(
            f"""
            <div class="perm-card">
                <div style="font-weight:800;color:#0f172a;margin-bottom:0.35rem;">O que o perfil <strong>{info['titulo']}</strong> faz:</div>
                <div class="perm-libera">✅ <strong>LIBERA:</strong> {info['libera']}</div>
                <div class="perm-bloqueia">⛔ <strong>BLOQUEIA:</strong> {info['bloqueia']}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    df_perm = pd.DataFrame(
        [
            {
                "Perfil": "OPERADOR",
                "O que LIBERA": "Importar XMLs (alíquotas padrão), consultar auditoria fiscal/itens/UF e exportar .xlsx",
                "O que BLOQUEIA": "Auditoria do sistema, alterar alíquotas, excluir notas, limpar base e gerenciar usuários",
            },
            {
                "Perfil": "AUDITOR",
                "O que LIBERA": "Importar XMLs, ajustar alíquotas de referência, consultar auditoria fiscal e exportar .xlsx",
                "O que BLOQUEIA": "Auditoria do sistema, excluir notas, limpar base e gerenciar usuários",
            },
            {
                "Perfil": "MASTER",
                "O que LIBERA": "Acesso completo: auditoria do sistema, importar, ajustar alíquotas, excluir notas, limpar base, gerenciar usuários e exportar .xlsx",
                "O que BLOQUEIA": "Nada (acesso administrativo total)",
            },
        ]
    )
    st.dataframe(df_perm, width="stretch", hide_index=True)


def inicializar_tabelas():
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_usuarios (
                    id SERIAL PRIMARY KEY,
                    usuario TEXT UNIQUE NOT NULL,
                    senha_hash TEXT NOT NULL,
                    perfil TEXT NOT NULL DEFAULT 'OPERADOR',
                    criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_documentos (
                    id SERIAL PRIMARY KEY,
                    chave_nfe TEXT UNIQUE,
                    numero_nf TEXT,
                    uf TEXT,
                    emitente TEXT,
                    data_emissao TEXT,
                    valor_nf NUMERIC(14, 2) DEFAULT 0,
                    ibs_uf_total NUMERIC(14, 2) DEFAULT 0,
                    ibs_mun_total NUMERIC(14, 2) DEFAULT 0,
                    ibs_total NUMERIC(14, 2) DEFAULT 0,
                    cbs_total NUMERIC(14, 2) DEFAULT 0,
                    possui_ibscbs BOOLEAN DEFAULT FALSE,
                    divergencia_real BOOLEAN DEFAULT FALSE,
                    motivo_divergencia TEXT DEFAULT '',
                    xml_sha256 TEXT DEFAULT '',
                    versao_importacao INTEGER DEFAULT 1,
                    importado_por TEXT DEFAULT '',
                    maquina_origem TEXT DEFAULT '',
                    ip_origem TEXT DEFAULT '',
                    importado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_itens (
                    id SERIAL PRIMARY KEY,
                    chave_nfe TEXT,
                    numero_nf TEXT,
                    uf TEXT,
                    n_item TEXT,
                    ncm TEXT,
                    cest TEXT DEFAULT '',
                    cfop TEXT,
                    descricao TEXT,
                    valor_item NUMERIC(14, 2) DEFAULT 0,
                    aliq_icms NUMERIC(10, 4) DEFAULT 0,
                    aliq_fcp NUMERIC(10, 4) DEFAULT 0,
                    cst_pis TEXT DEFAULT '',
                    aliq_pis NUMERIC(10, 4) DEFAULT 0,
                    valor_pis NUMERIC(14, 2) DEFAULT 0,
                    cst_cofins TEXT DEFAULT '',
                    aliq_cofins NUMERIC(10, 4) DEFAULT 0,
                    valor_cofins NUMERIC(14, 2) DEFAULT 0,
                    tem_ibscbs BOOLEAN DEFAULT FALSE,
                    ibs_uf_calculado NUMERIC(14, 2) DEFAULT 0,
                    ibs_mun_calculado NUMERIC(14, 2) DEFAULT 0,
                    ibs_calculado NUMERIC(14, 2) DEFAULT 0,
                    cbs_calculado NUMERIC(14, 2) DEFAULT 0,
                    divergente BOOLEAN DEFAULT FALSE,
                    motivo TEXT DEFAULT ''
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_ncm_cest (
                    id SERIAL PRIMARY KEY,
                    ncm VARCHAR(8) NOT NULL,
                    cest VARCHAR(7) NOT NULL,
                    anexo TEXT DEFAULT '',
                    descricao TEXT DEFAULT '',
                    UNIQUE (ncm, cest)
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_aliquotas_uf (
                    uf VARCHAR(2) PRIMARY KEY,
                    aliquota_interna NUMERIC(6, 2) NOT NULL DEFAULT 18.00,
                    aliquota_fcp NUMERIC(6, 2) NOT NULL DEFAULT 0.00,
                    atualizado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_auditoria_sistema (
                    id SERIAL PRIMARY KEY,
                    registrado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    usuario TEXT DEFAULT '',
                    perfil TEXT DEFAULT '',
                    acao TEXT NOT NULL,
                    chave_nfe TEXT DEFAULT '',
                    numero_nf TEXT DEFAULT '',
                    ip_cliente TEXT DEFAULT '',
                    nome_maquina TEXT DEFAULT '',
                    sistema_operacional TEXT DEFAULT '',
                    navegador TEXT DEFAULT '',
                    detalhes TEXT DEFAULT '',
                    antes_json JSONB,
                    depois_json JSONB
                );
                """
            )

            cur.execute(
                """
                ALTER TABLE gadfiscal_documentos
                    ADD COLUMN IF NOT EXISTS ibs_uf_total NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS ibs_mun_total NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS ibs_total NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS cbs_total NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS xml_sha256 TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS versao_importacao INTEGER DEFAULT 1,
                    ADD COLUMN IF NOT EXISTS importado_por TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS maquina_origem TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS ip_origem TEXT DEFAULT '';
                """
            )
            cur.execute(
                """
                ALTER TABLE gadfiscal_itens
                    ADD COLUMN IF NOT EXISTS cest TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS aliq_icms NUMERIC(10, 4) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS aliq_fcp NUMERIC(10, 4) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS cst_pis TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS aliq_pis NUMERIC(10, 4) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS valor_pis NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS cst_cofins TEXT DEFAULT '',
                    ADD COLUMN IF NOT EXISTS aliq_cofins NUMERIC(10, 4) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS valor_cofins NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS ibs_uf_calculado NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS ibs_mun_calculado NUMERIC(14, 2) DEFAULT 0;
                """
            )
            cur.execute(
                """
                ALTER TABLE gadfiscal_auditoria_sistema
                    ADD COLUMN IF NOT EXISTS antes_json JSONB,
                    ADD COLUMN IF NOT EXISTS depois_json JSONB;
                """
            )

            for uf_sigla, dados_uf in ALIQUOTAS_UF_PADRAO.items():
                cur.execute(
                    """
                    INSERT INTO gadfiscal_aliquotas_uf (uf, aliquota_interna, aliquota_fcp)
                    VALUES (%s, %s, %s)
                    ON CONFLICT (uf) DO NOTHING;
                    """,
                    (uf_sigla, dados_uf["interna"], dados_uf["fcp"]),
                )

            cur.execute(
                """
                CREATE OR REPLACE FUNCTION fn_gadfiscal_auditoria_imutavel()
                RETURNS trigger
                LANGUAGE plpgsql
                AS $$
                BEGIN
                    RAISE EXCEPTION 'Imutabilidade de auditoria: registros em gadfiscal_auditoria_sistema não podem ser alterados ou excluídos (operação: %).', TG_OP;
                END;
                $$;
                """
            )
            cur.execute(
                """
                DROP TRIGGER IF EXISTS trg_gadfiscal_auditoria_imutavel ON gadfiscal_auditoria_sistema;
                CREATE TRIGGER trg_gadfiscal_auditoria_imutavel
                BEFORE UPDATE OR DELETE ON gadfiscal_auditoria_sistema
                FOR EACH ROW
                EXECUTE FUNCTION fn_gadfiscal_auditoria_imutavel();
                """
            )

            senha_master_pbkdf2 = gerar_hash_senha_pbkdf2("master123")
            cur.execute(
                """
                INSERT INTO gadfiscal_usuarios (usuario, senha_hash, perfil)
                VALUES (%s, %s, %s)
                ON CONFLICT (usuario) DO NOTHING;
                """,
                ("master", senha_master_pbkdf2, "MASTER"),
            )
        conn.commit()
    finally:
        conn.close()


def carregar_aliquotas_uf_banco() -> dict[str, dict[str, Decimal]]:
    resultado = {k: dict(v) for k, v in ALIQUOTAS_UF_PADRAO.items()}
    try:
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT uf, aliquota_interna, aliquota_fcp FROM gadfiscal_aliquotas_uf")
                for row in cur.fetchall() or []:
                    uf_cod = normalizar_uf(row.get("uf", ""))
                    if uf_cod in UFS_BRASIL:
                        resultado[uf_cod] = {
                            "interna": _r4(row.get("aliquota_interna", Decimal("18.00"))),
                            "fcp": _r4(row.get("aliquota_fcp", Decimal("0.00"))),
                        }
        finally:
            conn.close()
    except Exception:
        pass
    return resultado


def carregar_mapa_ncm_cest_banco() -> dict[str, set[str]]:
    mapa: dict[str, set[str]] = {}
    try:
        conn = get_conn()
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT ncm, cest FROM gadfiscal_ncm_cest")
                for row in cur.fetchall() or []:
                    ncm_cod = normalizar_ncm(row.get("ncm", ""))
                    cest_cod = normalizar_cest(row.get("cest", ""))
                    if len(ncm_cod) == 8 and len(cest_cod) == 7:
                        mapa.setdefault(ncm_cod, set()).add(cest_cod)
        finally:
            conn.close()
    except Exception:
        pass
    return mapa


def salvar_vinculo_ncm_cest(ncm: str, cest: str, anexo: str = "", descricao: str = ""):
    if not tem_permissao(st.session_state.get("perfil_logado", ""), "gerenciar_usuarios"):
        raise PermissionError("Apenas perfil MASTER pode cadastrar vínculos NCM x CEST.")
    ncm_limpo = normalizar_ncm(ncm)
    cest_limpo = normalizar_cest(cest)
    if not re.fullmatch(r"\d{8}", ncm_limpo):
        raise ValueError("NCM deve conter exatamente 8 dígitos numéricos.")
    if not re.fullmatch(r"\d{7}", cest_limpo):
        raise ValueError("CEST deve conter exatamente 7 dígitos numéricos.")

    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO gadfiscal_ncm_cest (ncm, cest, anexo, descricao)
                VALUES (%s, %s, %s, %s)
                ON CONFLICT (ncm, cest) DO UPDATE SET
                    anexo = EXCLUDED.anexo,
                    descricao = EXCLUDED.descricao;
                """,
                (ncm_limpo, cest_limpo, anexo.strip(), descricao.strip()),
            )
            registrar_auditoria_sistema(
                acao="SALVAR_NCM_CEST",
                detalhes=f"Vínculo NCM {ncm_limpo} <-> CEST {cest_limpo} salvo",
                depois_dado={"ncm": ncm_limpo, "cest": cest_limpo, "anexo": anexo.strip()},
                cur_existente=cur,
            )
        conn.commit()
    finally:
        conn.close()


def salvar_aliquota_uf(uf: str, aliquota_interna: Decimal, aliquota_fcp: Decimal):
    if not tem_permissao(st.session_state.get("perfil_logado", ""), "gerenciar_usuarios"):
        raise PermissionError("Apenas perfil MASTER pode alterar a tabela de alíquotas por UF.")
    uf_limpa = normalizar_uf(uf)
    if uf_limpa not in UFS_BRASIL:
        raise ValueError("UF inválida.")
    interna_r4 = _r4(aliquota_interna)
    fcp_r4 = _r4(aliquota_fcp)

    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO gadfiscal_aliquotas_uf (uf, aliquota_interna, aliquota_fcp, atualizado_em)
                VALUES (%s, %s, %s, CURRENT_TIMESTAMP)
                ON CONFLICT (uf) DO UPDATE SET
                    aliquota_interna = EXCLUDED.aliquota_interna,
                    aliquota_fcp = EXCLUDED.aliquota_fcp,
                    atualizado_em = CURRENT_TIMESTAMP;
                """,
                (uf_limpa, interna_r4, fcp_r4),
            )
            registrar_auditoria_sistema(
                acao="SALVAR_ALIQUOTA_UF",
                detalhes=f"UF {uf_limpa}: interna {interna_r4}%, FCP {fcp_r4}%",
                depois_dado={"uf": uf_limpa, "aliquota_interna": _float_seguro(interna_r4), "aliquota_fcp": _float_seguro(fcp_r4)},
                cur_existente=cur,
            )
        conn.commit()
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Captura de contexto (IP, Máquina, SO, Navegador) e Log de Auditoria
# ---------------------------------------------------------------------------
def obter_contexto_origem() -> dict[str, str]:
    headers = {}
    try:
        if hasattr(st, "context") and hasattr(st.context, "headers") and st.context.headers:
            headers = {str(k).lower(): str(v) for k, v in dict(st.context.headers).items()}
    except Exception:
        headers = {}

    ip_cliente = ""
    for h_ip in ("x-forwarded-for", "x-real-ip", "cf-connecting-ip", "x-client-ip"):
        val = headers.get(h_ip, "").strip()
        if val:
            ip_cliente = val.split(",")[0].strip()
            break

    try:
        host_local = socket.gethostname() or "desconhecido"
    except Exception:
        host_local = "desconhecido"

    nome_maquina = (
        headers.get("x-machine-name")
        or os.getenv("COMPUTERNAME")
        or os.getenv("HOSTNAME")
        or host_local
    ).strip()

    so_info = platform.platform() or os.name
    navegador = headers.get("user-agent", "Streamlit / Sessão").strip()[:220]

    if not ip_cliente:
        try:
            ip_cliente = socket.gethostbyname(host_local)
        except Exception:
            ip_cliente = "N/D"

    return {
        "ip_cliente": ip_cliente,
        "nome_maquina": nome_maquina,
        "sistema_operacional": so_info,
        "navegador": navegador,
    }


def registrar_auditoria_sistema(
    acao: str,
    detalhes: str = "",
    chave_nfe: str = "",
    numero_nf: str = "",
    antes_dado=None,
    depois_dado=None,
    usuario_override: str | None = None,
    perfil_override: str | None = None,
    cur_existente=None,
):
    ctx = obter_contexto_origem()
    usuario = (
        usuario_override
        if usuario_override is not None
        else st.session_state.get("usuario_logado", "")
    )
    perfil = (
        perfil_override
        if perfil_override is not None
        else st.session_state.get("perfil_logado", "")
    )

    antes_str = _serializar_json_forense(antes_dado)
    depois_str = _serializar_json_forense(depois_dado)

    sql = """
        INSERT INTO gadfiscal_auditoria_sistema (
            usuario, perfil, acao, chave_nfe, numero_nf,
            ip_cliente, nome_maquina, sistema_operacional, navegador,
            detalhes, antes_json, depois_json
        ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s::jsonb,%s::jsonb)
    """
    params = (
        str(usuario or ""),
        str(perfil or ""),
        str(acao or ""),
        str(chave_nfe or ""),
        str(numero_nf or ""),
        ctx["ip_cliente"],
        ctx["nome_maquina"],
        ctx["sistema_operacional"],
        ctx["navegador"],
        str(detalhes or ""),
        antes_str,
        depois_str,
    )

    if cur_existente is not None:
        cur_existente.execute(sql, params)
        return

    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(sql, params)
        conn.commit()
    finally:
        conn.close()


def _montar_snapshot_nfe(doc_row: dict | None, itens_rows: list[dict]) -> dict | None:
    if not doc_row:
        return None
    itens_limpos = []
    for it in sorted(
        itens_rows,
        key=lambda r: (str(r.get("n_item", "")).zfill(6), int(r.get("id") or 0)),
    ):
        itens_limpos.append(
            {
                "n_item": str(it.get("n_item") or ""),
                "ncm": str(it.get("ncm") or ""),
                "cest": str(it.get("cest") or ""),
                "cfop": str(it.get("cfop") or ""),
                "descricao": str(it.get("descricao") or ""),
                "valor_item": _float_seguro(_r2(it.get("valor_item"))),
                "aliq_icms": _float_seguro(_r4(it.get("aliq_icms"))),
                "aliq_fcp": _float_seguro(_r4(it.get("aliq_fcp"))),
                "cst_pis": str(it.get("cst_pis") or ""),
                "aliq_pis": _float_seguro(_r4(it.get("aliq_pis"))),
                "valor_pis": _float_seguro(_r2(it.get("valor_pis"))),
                "cst_cofins": str(it.get("cst_cofins") or ""),
                "aliq_cofins": _float_seguro(_r4(it.get("aliq_cofins"))),
                "valor_cofins": _float_seguro(_r2(it.get("valor_cofins"))),
                "ibs_uf_calculado": _float_seguro(_r2(it.get("ibs_uf_calculado"))),
                "ibs_mun_calculado": _float_seguro(_r2(it.get("ibs_mun_calculado"))),
                "ibs_calculado": _float_seguro(_r2(it.get("ibs_calculado"))),
                "cbs_calculado": _float_seguro(_r2(it.get("cbs_calculado"))),
                "divergente": bool(it.get("divergente")),
                "motivo": str(it.get("motivo") or ""),
            }
        )
    return {
        "chave_nfe": str(doc_row.get("chave_nfe") or ""),
        "numero_nf": str(doc_row.get("numero_nf") or ""),
        "uf": str(doc_row.get("uf") or ""),
        "emitente": str(doc_row.get("emitente") or ""),
        "data_emissao": str(doc_row.get("data_emissao") or ""),
        "valor_nf": _float_seguro(_r2(doc_row.get("valor_nf"))),
        "ibs_uf_total": _float_seguro(_r2(doc_row.get("ibs_uf_total"))),
        "ibs_mun_total": _float_seguro(_r2(doc_row.get("ibs_mun_total"))),
        "ibs_total": _float_seguro(_r2(doc_row.get("ibs_total"))),
        "cbs_total": _float_seguro(_r2(doc_row.get("cbs_total"))),
        "possui_ibscbs": bool(doc_row.get("possui_ibscbs")),
        "divergencia_real": bool(doc_row.get("divergencia_real")),
        "motivo_divergencia": str(doc_row.get("motivo_divergencia") or ""),
        "xml_sha256": str(doc_row.get("xml_sha256") or ""),
        "versao_importacao": int(doc_row.get("versao_importacao") or 1),
        "importado_por": str(doc_row.get("importado_por") or ""),
        "maquina_origem": str(doc_row.get("maquina_origem") or ""),
        "ip_origem": str(doc_row.get("ip_origem") or ""),
        "itens": itens_limpos,
    }


def _comparar_snapshots_nfe(snap_antes: dict, snap_depois: dict) -> dict:
    map_ant_nitem = {}
    for x in snap_antes.get("itens") or []:
        k = str(x.get("n_item") or "")
        map_ant_nitem.setdefault(k, []).append(x)

    map_dep_nitem = {}
    for x in snap_depois.get("itens") or []:
        k = str(x.get("n_item") or "")
        map_dep_nitem.setdefault(k, []).append(x)

    campos_item = [
        "ncm", "cest", "cfop", "descricao", "valor_item",
        "aliq_icms", "aliq_fcp",
        "cst_pis", "aliq_pis", "valor_pis",
        "cst_cofins", "aliq_cofins", "valor_cofins",
        "ibs_uf_calculado", "ibs_mun_calculado", "ibs_calculado", "cbs_calculado",
        "divergente", "motivo",
    ]

    itens_alterados = []
    itens_adicionados = []
    itens_removidos = []

    todos_n_item = sorted(
        set(map_ant_nitem.keys()) | set(map_dep_nitem.keys()),
        key=lambda s: s.zfill(6),
    )
    for n_it in todos_n_item:
        lista_a = map_ant_nitem.get(n_it, [])
        lista_d = map_dep_nitem.get(n_it, [])
        qtd_comum = min(len(lista_a), len(lista_d))
        for i in range(qtd_comum):
            ia, id_ = lista_a[i], lista_d[i]
            diffs = {}
            for c in campos_item:
                if ia.get(c) != id_.get(c):
                    diffs[c] = {"antes": ia.get(c), "depois": id_.get(c)}
            if diffs:
                itens_alterados.append(
                    {
                        "n_item": n_it,
                        "descricao": id_.get("descricao") or ia.get("descricao"),
                        "campos": diffs,
                    }
                )
        for ia in lista_a[qtd_comum:]:
            itens_removidos.append(ia)
        for id_ in lista_d[qtd_comum:]:
            itens_adicionados.append(id_)

    campos_doc = [
        "valor_nf", "ibs_uf_total", "ibs_mun_total", "ibs_total", "cbs_total",
        "possui_ibscbs", "divergencia_real", "motivo_divergencia", "xml_sha256",
    ]
    doc_alteracoes = {}
    for c in campos_doc:
        if snap_antes.get(c) != snap_depois.get(c):
            doc_alteracoes[c] = {"antes": snap_antes.get(c), "depois": snap_depois.get(c)}

    return {
        "versao_anterior": snap_antes.get("versao_importacao"),
        "versao_nova": snap_depois.get("versao_importacao"),
        "documento_alteracoes": doc_alteracoes,
        "qtd_itens_alterados": len(itens_alterados),
        "qtd_itens_adicionados": len(itens_adicionados),
        "qtd_itens_removidos": len(itens_removidos),
        "itens_alterados": itens_alterados,
        "itens_adicionados": itens_adicionados,
        "itens_removidos": itens_removidos,
    }


def _registrar_atividade_sessao():
    if st.session_state.get("autenticado"):
        st.session_state.ultima_atividade_ts = time.monotonic()


def _encerrar_sessao_por_inatividade(segundos_inativos: int, limite_segundos: int):
    usuario = st.session_state.get("usuario_logado", "")
    perfil = st.session_state.get("perfil_logado", "")
    try:
        registrar_auditoria_sistema(
            acao="EXPIRACAO_INATIVIDADE",
            detalhes=(
                f"Sessão encerrada automaticamente após {segundos_inativos}s de inatividade "
                f"(limite configurado: {limite_segundos}s)"
            ),
            usuario_override=usuario,
            perfil_override=perfil,
        )
    except Exception:
        pass
    st.session_state.autenticado = False
    st.session_state.usuario_logado = ""
    st.session_state.perfil_logado = ""
    st.session_state.menu_aberto = False
    st.session_state["select_menu_gadfiscal"] = "Auditoria Fiscal"
    st.session_state.motivo_saida_login = (
        f"Sua sessão foi encerrada por inatividade ({segundos_inativos}s sem interação; "
        f"limite: {limite_segundos}s) para proteger máquinas compartilhadas."
    )


def _saida_limpa_manual():
    usuario = st.session_state.get("usuario_logado", "")
    perfil = st.session_state.get("perfil_logado", "")
    try:
        registrar_auditoria_sistema(
            acao="SAIR_SISTEMA",
            detalhes="Saída limpa executada pelo usuário",
            usuario_override=usuario,
            perfil_override=perfil,
        )
    except Exception:
        pass
    st.session_state.autenticado = False
    st.session_state.usuario_logado = ""
    st.session_state.perfil_logado = ""
    st.session_state.menu_aberto = False
    st.session_state["select_menu_gadfiscal"] = "Auditoria Fiscal"
    st.session_state.motivo_saida_login = "Sessão encerrada com segurança."


# ---------------------------------------------------------------------------
# Autenticação, usuários, exclusão, recálculo por NF-e e carregamento
# ---------------------------------------------------------------------------
def salvar_usuario_supabase(usuario: str, senha: str, perfil: str):
    if not tem_permissao(st.session_state.get("perfil_logado", ""), "gerenciar_usuarios"):
        raise PermissionError("Apenas perfil MASTER pode cadastrar ou alterar usuários.")
    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            hash_pbkdf2 = gerar_hash_senha_pbkdf2(senha)
            cur.execute(
                """
                INSERT INTO gadfiscal_usuarios (usuario, senha_hash, perfil)
                VALUES (%s, %s, %s)
                ON CONFLICT (usuario) DO UPDATE SET
                    senha_hash = EXCLUDED.senha_hash,
                    perfil = EXCLUDED.perfil
                """,
                (usuario.strip(), hash_pbkdf2, perfil),
            )
            registrar_auditoria_sistema(
                acao="CADASTRAR_USUARIO",
                detalhes=f"Usuário '{usuario.strip()}' salvo com perfil '{perfil}' (PBKDF2-SHA256)",
                depois_dado={"usuario": usuario.strip(), "perfil": perfil},
                cur_existente=cur,
            )
        conn.commit()
    finally:
        conn.close()


def recalcular_totais_por_nfe(cur, chaves_nfe: list[str] | None = None):
    if chaves_nfe:
        cur.execute(
            """
            UPDATE gadfiscal_documentos d
            SET
                ibs_uf_total = COALESCE(sub.soma_ibs_uf, 0),
                ibs_mun_total = COALESCE(sub.soma_ibs_mun, 0),
                ibs_total = COALESCE(sub.soma_ibs, 0),
                cbs_total = COALESCE(sub.soma_cbs, 0),
                possui_ibscbs = (
                    COALESCE(sub.tem_ibs, FALSE)
                    OR COALESCE(sub.soma_ibs, 0) > 0
                    OR COALESCE(sub.soma_cbs, 0) > 0
                )
            FROM (
                SELECT
                    chave_nfe,
                    ROUND(COALESCE(SUM(ibs_uf_calculado), 0)::numeric, 2) AS soma_ibs_uf,
                    ROUND(COALESCE(SUM(ibs_mun_calculado), 0)::numeric, 2) AS soma_ibs_mun,
                    ROUND(COALESCE(SUM(ibs_calculado), 0)::numeric, 2) AS soma_ibs,
                    ROUND(COALESCE(SUM(cbs_calculado), 0)::numeric, 2) AS soma_cbs,
                    BOOL_OR(COALESCE(tem_ibscbs, FALSE)) AS tem_ibs
                FROM gadfiscal_itens
                WHERE chave_nfe = ANY(%s)
                GROUP BY chave_nfe
            ) sub
            WHERE d.chave_nfe = sub.chave_nfe;
            """,
            (chaves_nfe,),
        )
    else:
        cur.execute(
            """
            UPDATE gadfiscal_documentos d
            SET
                ibs_uf_total = COALESCE(sub.soma_ibs_uf, 0),
                ibs_mun_total = COALESCE(sub.soma_ibs_mun, 0),
                ibs_total = COALESCE(sub.soma_ibs, 0),
                cbs_total = COALESCE(sub.soma_cbs, 0),
                possui_ibscbs = (
                    COALESCE(sub.tem_ibs, FALSE)
                    OR COALESCE(sub.soma_ibs, 0) > 0
                    OR COALESCE(sub.soma_cbs, 0) > 0
                )
            FROM (
                SELECT
                    chave_nfe,
                    ROUND(COALESCE(SUM(ibs_uf_calculado), 0)::numeric, 2) AS soma_ibs_uf,
                    ROUND(COALESCE(SUM(ibs_mun_calculado), 0)::numeric, 2) AS soma_ibs_mun,
                    ROUND(COALESCE(SUM(ibs_calculado), 0)::numeric, 2) AS soma_ibs,
                    ROUND(COALESCE(SUM(cbs_calculado), 0)::numeric, 2) AS soma_cbs,
                    BOOL_OR(COALESCE(tem_ibscbs, FALSE)) AS tem_ibs
                FROM gadfiscal_itens
                GROUP BY chave_nfe
            ) sub
            WHERE d.chave_nfe = sub.chave_nfe;
            """
        )


def excluir_documentos_e_itens(chaves_nfe: list[str]) -> tuple[int, int]:
    if not tem_permissao(st.session_state.get("perfil_logado", ""), "excluir_notas"):
        raise PermissionError("Apenas perfil MASTER pode excluir notas fiscais importadas.")
    if not chaves_nfe:
        return 0, 0
    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                "SELECT * FROM gadfiscal_documentos WHERE chave_nfe = ANY(%s)",
                (chaves_nfe,),
            )
            docs_alvo = cur.fetchall()

            cur.execute(
                "SELECT * FROM gadfiscal_itens WHERE chave_nfe = ANY(%s)",
                (chaves_nfe,),
            )
            itens_alvo = cur.fetchall()

            itens_por_chave: dict[str, list[dict]] = {}
            for it in itens_alvo:
                itens_por_chave.setdefault(str(it.get("chave_nfe") or ""), []).append(dict(it))

            cur.execute(
                "DELETE FROM gadfiscal_itens WHERE chave_nfe = ANY(%s)",
                (chaves_nfe,),
            )
            itens_removidos = cur.rowcount

            cur.execute(
                "DELETE FROM gadfiscal_documentos WHERE chave_nfe = ANY(%s)",
                (chaves_nfe,),
            )
            docs_removidos = cur.rowcount

            for d in docs_alvo:
                d_dict = dict(d)
                ch = str(d_dict.get("chave_nfe", "") or "")
                snap_antes = _montar_snapshot_nfe(d_dict, itens_por_chave.get(ch, []))
                registrar_auditoria_sistema(
                    acao="EXCLUIR_NOTA",
                    chave_nfe=ch,
                    numero_nf=str(d_dict.get("numero_nf", "") or ""),
                    detalhes=(
                        f"Nota removida (v{d_dict.get('versao_importacao', 1)} • Emitente: {d_dict.get('emitente', '')} • "
                        f"Valor: {d_dict.get('valor_nf', 0)} • {len(itens_por_chave.get(ch, []))} item(ns) • "
                        f"SHA256: {str(d_dict.get('xml_sha256', ''))[:12]}...)"
                    ),
                    antes_dado=snap_antes,
                    depois_dado=None,
                    cur_existente=cur,
                )
        conn.commit()
    finally:
        conn.close()
    return docs_removidos, itens_removidos


def limpar_toda_base_importada() -> tuple[int, int]:
    if not tem_permissao(st.session_state.get("perfil_logado", ""), "limpar_base"):
        raise PermissionError("Apenas perfil MASTER pode limpar toda a base importada.")
    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM gadfiscal_documentos ORDER BY id ASC")
            docs_todos = [dict(r) for r in cur.fetchall()]
            cur.execute("SELECT * FROM gadfiscal_itens ORDER BY id ASC")
            itens_todos = [dict(r) for r in cur.fetchall()]

            itens_por_chave: dict[str, list[dict]] = {}
            for it in itens_todos:
                itens_por_chave.setdefault(str(it.get("chave_nfe") or ""), []).append(it)

            snapshots_antes = [
                _montar_snapshot_nfe(d, itens_por_chave.get(str(d.get("chave_nfe") or ""), []))
                for d in docs_todos
            ]

            cur.execute("DELETE FROM gadfiscal_itens")
            itens_removidos = cur.rowcount
            cur.execute("DELETE FROM gadfiscal_documentos")
            docs_removidos = cur.rowcount

            registrar_auditoria_sistema(
                acao="LIMPAR_BASE",
                detalhes=(
                    f"Limpeza total executada: {docs_removidos} documento(s) e {itens_removidos} item(ns) excluídos"
                ),
                antes_dado={
                    "total_documentos": docs_removidos,
                    "total_itens": itens_removidos,
                    "documentos": snapshots_antes,
                },
                depois_dado=None,
                cur_existente=cur,
            )
        conn.commit()
    finally:
        conn.close()
    return docs_removidos, itens_removidos


def exigir_login():
    if "autenticado" not in st.session_state:
        st.session_state.autenticado = False
        st.session_state.usuario_logado = ""
        st.session_state.perfil_logado = ""
    if "tentativas_login_falhas" not in st.session_state:
        st.session_state.tentativas_login_falhas = 0
    if "bloqueado_ate" not in st.session_state:
        st.session_state.bloqueado_ate = 0.0
    if "limite_inatividade_seg" not in st.session_state:
        st.session_state.limite_inatividade_seg = INATIVIDADE_MAX_SEGUNDOS_PADRAO
    if "ultima_atividade_ts" not in st.session_state:
        st.session_state.ultima_atividade_ts = time.monotonic()
    if "motivo_saida_login" not in st.session_state:
        st.session_state.motivo_saida_login = ""

    if st.session_state.autenticado:
        limite_seg = int(st.session_state.get("limite_inatividade_seg") or INATIVIDADE_MAX_SEGUNDOS_PADRAO)
        ultimo_ts = float(st.session_state.get("ultima_atividade_ts") or time.monotonic())
        decorrido = int(time.monotonic() - ultimo_ts)
        if limite_seg > 0 and decorrido >= limite_seg:
            _encerrar_sessao_por_inatividade(decorrido, limite_seg)
        else:
            st.session_state.ultima_atividade_ts = time.monotonic()
            return

    agora = time.monotonic()
    bloqueio_ativo = agora < float(st.session_state.bloqueado_ate or 0.0)
    segundos_restantes = max(1, int(round(float(st.session_state.bloqueado_ate or 0.0) - agora)))

    _, col_banner_login, _ = st.columns([1, 2, 1])
    with col_banner_login:
        st.markdown(
            """
            <div class="login-banner">
                <span class="badge-azul">REFORMA TRIBUTÁRIA • IBS / CBS / IS</span>
                <h2>🛡️ GADFISCAL — Acesso ao Sistema</h2>
                <p>Auditoria Fiscal NF-e • Validação, recálculo e exportação consolidada</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    _, col_form_login, _ = st.columns([2, 1.1, 2])
    with col_form_login:
        motivo_saida = str(st.session_state.get("motivo_saida_login") or "").strip()
        if motivo_saida:
            st.warning(motivo_saida)

        if bloqueio_ativo:
            st.error(
                f"Acesso temporariamente bloqueado após {MAX_TENTATIVAS_LOGIN} tentativas inválidas. "
                f"Aguarde {segundos_restantes}s para tentar novamente."
            )

        st.markdown('<div class="login-campos-box">', unsafe_allow_html=True)
        with st.form("form_login_gadfiscal"):
            usuario = st.text_input("Usuário", value="master", disabled=bloqueio_ativo)
            senha = st.text_input("Senha", type="password", value="master123", disabled=bloqueio_ativo)
            entrar = st.form_submit_button(
                "Entrar no GADFISCAL",
                type="primary",
                width="stretch",
                disabled=bloqueio_ativo,
            )
        st.markdown("</div>", unsafe_allow_html=True)

        if entrar and not bloqueio_ativo:
            u_clean = usuario.strip()
            try:
                inicializar_tabelas()
                conn = get_conn()
                with conn.cursor() as cur:
                    cur.execute(
                        "SELECT id, usuario, senha_hash, perfil FROM gadfiscal_usuarios WHERE usuario = %s",
                        (u_clean,),
                    )
                    row = cur.fetchone()
                    senha_ok = False
                    novo_hash = None
                    if row:
                        senha_ok, novo_hash = verificar_senha_e_migrar(senha, row["senha_hash"])
                        if senha_ok and novo_hash:
                            cur.execute(
                                "UPDATE gadfiscal_usuarios SET senha_hash = %s WHERE id = %s",
                                (novo_hash, row["id"]),
                            )

                    if row and senha_ok:
                        registrar_auditoria_sistema(
                            acao="LOGIN_SUCESSO",
                            detalhes="Acesso autenticado no sistema GADFISCAL (PBKDF2)",
                            usuario_override=row["usuario"],
                            perfil_override=row["perfil"],
                            cur_existente=cur,
                        )
                    else:
                        st.session_state.tentativas_login_falhas += 1
                        falhas_atuais = st.session_state.tentativas_login_falhas
                        det_falha = f"Tentativa {falhas_atuais}/{MAX_TENTATIVAS_LOGIN} inválida para usuário '{u_clean}'"
                        if falhas_atuais >= MAX_TENTATIVAS_LOGIN:
                            st.session_state.bloqueado_ate = time.monotonic() + TEMPO_BLOQUEIO_SEGUNDOS
                            st.session_state.tentativas_login_falhas = 0
                            det_falha += f" • Bloqueio temporário de {TEMPO_BLOQUEIO_SEGUNDOS}s ativado"
                        registrar_auditoria_sistema(
                            acao="LOGIN_FALHA",
                            detalhes=det_falha,
                            usuario_override=u_clean,
                            perfil_override=row["perfil"] if row else "DESCONHECIDO",
                            cur_existente=cur,
                        )
                conn.commit()
                conn.close()

                if row and senha_ok:
                    st.session_state.tentativas_login_falhas = 0
                    st.session_state.bloqueado_ate = 0.0
                    st.session_state.autenticado = True
                    st.session_state.usuario_logado = row["usuario"]
                    st.session_state.perfil_logado = row["perfil"]
                    st.session_state.ultima_atividade_ts = time.monotonic()
                    st.session_state.motivo_saida_login = ""
                    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
                    st.rerun()
                else:
                    if time.monotonic() < float(st.session_state.bloqueado_ate or 0.0):
                        st.error(
                            f"Limite de {MAX_TENTATIVAS_LOGIN} tentativas atingido. "
                            f"Bloqueado por {TEMPO_BLOQUEIO_SEGUNDOS}s."
                        )
                    else:
                        restantes = MAX_TENTATIVAS_LOGIN - st.session_state.tentativas_login_falhas
                        st.error(f"Usuário ou senha inválidos. Tentativa(s) restante(s): {restantes}.")
            except Exception as exc:
                st.error(f"Falha ao conectar/autenticar no banco: {exc}")

    st.stop()


@st.cache_data(ttl=60, show_spinner=False)
def carregar_dados(db_url: str, tick: int = 0, incluir_auditoria_sys: bool = False):
    conn = psycopg2.connect(db_url, cursor_factory=RealDictCursor)
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM gadfiscal_documentos ORDER BY id DESC")
            docs = pd.DataFrame(cur.fetchall())
            cur.execute("SELECT * FROM gadfiscal_itens ORDER BY id DESC")
            itens = pd.DataFrame(cur.fetchall())
            cur.execute("SELECT id, usuario, perfil, criado_em FROM gadfiscal_usuarios ORDER BY id ASC")
            usuarios = pd.DataFrame(cur.fetchall())
            if incluir_auditoria_sys:
                cur.execute("SELECT * FROM gadfiscal_auditoria_sistema ORDER BY id DESC")
                auditoria_sys = pd.DataFrame(cur.fetchall())
            else:
                auditoria_sys = pd.DataFrame()
    finally:
        conn.close()
    return docs, itens, usuarios, auditoria_sys


def formatar_moeda(valor) -> str:
    v = _r2(valor)
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


def gerar_excel_gadfiscal(
    docs: pd.DataFrame,
    itens: pd.DataFrame,
    auditoria_sys: pd.DataFrame | None = None,
) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        docs.to_excel(writer, sheet_name="Documentos", index=False)
        itens.to_excel(writer, sheet_name="Itens", index=False)
        if auditoria_sys is not None and not auditoria_sys.empty:
            auditoria_sys.to_excel(writer, sheet_name="Auditoria_Sistema", index=False)
    buffer.seek(0)
    return buffer.getvalue()


def separar_motivos_em_campos(texto_motivo: str) -> dict[str, str]:
    partes = [p.strip() for p in str(texto_motivo or "").split("|") if p.strip()]
    cst_list, ncm_list, pis_list, cof_list, ibs_list = [], [], [], [], []

    for parte in partes:
        p_low = parte.lower()

        eh_ibs_cbs = any(
            k in p_low
            for k in (
                "ibs",
                "ibc",
                "cbs",
                "cclasstrib",
                "total da nf-e",
                "icmstot",
                "ibscbs",
            )
        )
        eh_pis = "pis" in p_low
        eh_cofins = "cofins" in p_low
        eh_ncm = ("ncm" in p_low) or ("cest" in p_low) or ("alíquota icms" in p_low) or ("aliquota icms" in p_low) or ("fcp" in p_low) or ("uf de destino" in p_low)
        eh_cst_cfop_rel = (
            "cfop" in p_low
            or "cst x cfop" in p_low
            or "cst x regime" in p_low
        )

        if eh_cst_cfop_rel:
            cst_list.append(parte)
        if eh_ncm:
            ncm_list.append(parte)
        if eh_pis:
            pis_list.append(parte)
        if eh_cofins:
            cof_list.append(parte)
        if eh_ibs_cbs:
            ibs_list.append(parte)
        elif not (eh_cst_cfop_rel or eh_ncm or eh_pis or eh_cofins):
            ibs_list.append(parte)

    return {
        "motivo_cst": " ; ".join(dict.fromkeys(cst_list)),
        "motivo_ncm": " ; ".join(dict.fromkeys(ncm_list)),
        "motivo_pis": " ; ".join(dict.fromkeys(pis_list)),
        "motivo_cofins": " ; ".join(dict.fromkeys(cof_list)),
        "motivo_ibscbs": " ; ".join(dict.fromkeys(ibs_list)),
    }


def _render_card_motivo_campo(titulo: str, texto_divergencia: str, texto_sem_div: str):
    tem_div = bool((texto_divergencia or "").strip())
    box_cls = "motivo-box-div" if tem_div else "motivo-box-ok"
    tit_cls = "motivo-titulo-div" if tem_div else "motivo-titulo-ok"
    conteudo = texto_divergencia.strip() if tem_div else texto_sem_div
    st.markdown(
        f'<div class="{box_cls}"><div class="{tit_cls}">{titulo}</div><div class="motivo-texto">{conteudo}</div></div>',
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# Parser de XML NF-e, validação CFOP x CST, NCM/CEST/UF, regimes e IBS/CBS
# ---------------------------------------------------------------------------
CSTS_VALIDOS_PIS_COFINS = {
    "01", "02", "03", "04", "05", "06", "07", "08", "09",
    "49", "50", "51", "52", "53", "54", "55", "56",
    "60", "61", "62", "63", "64", "65", "66", "67",
    "70", "71", "72", "73", "74", "75", "98", "99",
}
CSTS_MONOFASICOS = {"04"}
CSTS_SEM_INCIDENCIA = {"04", "05", "06", "07", "08", "09", "49", "70", "71", "72", "73", "74", "75", "98", "99"}
CSTS_TRIBUTADOS = {"01", "02", "50", "51", "52", "53", "54", "55", "56", "60", "61", "62", "63", "64", "65", "66", "67"}

CFOPS_VALIDOS_NF = {
    "1101", "1102", "1111", "1113", "1116", "1117", "1118", "1120", "1121", "1122", "1124", "1125", "1126", "1128",
    "1151", "1152", "1153", "1154", "1201", "1202", "1203", "1204", "1205", "1206", "1207", "1208", "1209",
    "1251", "1252", "1253", "1254", "1255", "1256", "1257", "1301", "1302", "1303", "1304", "1305", "1306",
    "1351", "1352", "1353", "1354", "1355", "1356", "1401", "1403", "1406", "1407", "1408", "1409", "1410", "1411",
    "1414", "1415", "1451", "1452", "1501", "1503", "1504", "1505", "1506", "1551", "1552", "1553", "1554", "1555",
    "1601", "1602", "1603", "1604", "1605", "1651", "1652", "1653", "1658", "1659", "1660", "1661", "1662", "1663", "1664",
    "1901", "1902", "1903", "1904", "1905", "1906", "1907", "1908", "1909", "1910", "1911", "1912", "1913", "1914",
    "1915", "1916", "1917", "1918", "1919", "1920", "1921", "1922", "1923", "1924", "1925", "1926", "1931", "1932", "1933", "1934", "1949",
    "2101", "2102", "2111", "2113", "2116", "2117", "2118", "2120", "2121", "2122", "2124", "2125", "2126", "2128",
    "2151", "2152", "2153", "2154", "2201", "2202", "2203", "2204", "2205", "2206", "2207", "2208", "2209",
    "2251", "2252", "2253", "2254", "2255", "2256", "2257", "2301", "2302", "2303", "2304", "2305", "2306",
    "2351", "2352", "2353", "2354", "2355", "2356", "2401", "2403", "2406", "2407", "2408", "2409", "2410", "2411",
    "2414", "2415", "2501", "2503", "2504", "2505", "2506", "2551", "2552", "2553", "2554", "2555",
    "2603", "2651", "2652", "2653", "2658", "2659", "2660", "2661", "2662", "2663", "2664",
    "2901", "2902", "2903", "2904", "2905", "2906", "2907", "2908", "2909", "2910", "2911", "2912", "2913", "2914",
    "2915", "2916", "2917", "2918", "2919", "2920", "2921", "2922", "2923", "2924", "2925", "2931", "2932", "2933", "2934", "2949",
    "3101", "3102", "3126", "3127", "3129", "3201", "3202", "3205", "3206", "3207", "3211",
    "3251", "3301", "3351", "3352", "3353", "3354", "3355", "3356", "3357", "3503", "3551", "3553", "3930", "3949",
    "5101", "5102", "5103", "5104", "5105", "5106", "5109", "5110", "5111", "5112", "5113", "5114", "5115", "5116", "5117", "5118", "5119", "5120", "5122", "5123", "5124", "5125",
    "5151", "5152", "5153", "5155", "5156", "5201", "5202", "5205", "5206", "5207", "5208", "5209", "5210",
    "5251", "5252", "5253", "5254", "5255", "5256", "5257", "5258", "5301", "5302", "5303", "5304", "5305", "5306", "5307",
    "5351", "5352", "5353", "5354", "5355", "5356", "5357", "5359", "5360", "5401", "5402", "5403", "5405", "5408", "5409", "5410", "5411",
    "5412", "5413", "5414", "5415", "5451", "5501", "5502", "5503", "5504", "5505", "5551", "5552", "5553", "5554", "5555", "5556",
    "5601", "5602", "5603", "5605", "5606", "5651", "5652", "5653", "5654", "5655", "5656", "5657", "5658", "5659", "5660", "5661", "5662", "5663", "5664", "5665", "5666", "5667",
    "5901", "5902", "5903", "5904", "5905", "5906", "5907", "5908", "5909", "5910", "5911", "5912", "5913", "5914", "5915", "5916", "5917", "5918", "5919", "5920", "5921", "5922", "5923", "5924", "5925", "5926", "5927", "5928", "5929", "5931", "5932", "5933", "5934", "5949",
    "6101", "6102", "6103", "6104", "6105", "6106", "6107", "6108", "6109", "6110", "6111", "6112", "6113", "6114", "6115", "6116", "6117", "6118", "6119", "6120", "6122", "6123", "6124", "6125",
    "6151", "6152", "6153", "6155", "6156", "6201", "6202", "6205", "6206", "6207", "6208", "6209", "6210",
    "6251", "6252", "6253", "6254", "6255", "6256", "6257", "6258", "6301", "6302", "6303", "6304", "6305", "6306", "6307",
    "6351", "6352", "6353", "6354", "6355", "6356", "6357", "6359", "6360", "6401", "6402", "6403", "6404", "6408", "6409", "6410", "6411",
    "6412", "6413", "6414", "6415", "6451", "6501", "6502", "6503", "6504", "6505", "6551", "6552", "6553", "6554", "6555", "6556",
    "6603", "6651", "6652", "6653", "6654", "6655", "6656", "6657", "6658", "6659", "6660", "6661", "6662", "6663", "6664", "6665", "6666", "6667",
    "6901", "6902", "6903", "6904", "6905", "6906", "6907", "6908", "6909", "6910", "6911", "6912", "6913", "6914", "6915", "6916", "6917", "6918", "6919", "6920", "6921", "6922", "6923", "6924", "6925", "6929", "6931", "6932", "6933", "6934", "6949",
    "7101", "7102", "7105", "7106", "7127", "7201", "7202", "7205", "7207", "7210", "7211", "7251", "7301", "7358", "7501", "7551", "7553", "7556", "7651", "7654", "7667", "7930", "7949",
}

CFOPS_DEVOLUCAO_RETORNO = {
    "1201", "1202", "1203", "1204", "1208", "1209", "1410", "1411", "1553", "1660", "1661", "1662",
    "2201", "2202", "2203", "2204", "2208", "2209", "2410", "2411", "2553", "2660", "2661", "2662",
    "5201", "5202", "5208", "5209", "5210", "5410", "5411", "5553", "5556", "5660", "5661", "5662",
    "6201", "6202", "6208", "6209", "6210", "6410", "6411", "6553", "6556", "6660", "6661", "6662",
}
CFOPS_TRANSFERENCIA = {
    "1151", "1152", "1153", "1154", "1408", "1409", "1552", "1658", "1659",
    "2151", "2152", "2153", "2154", "2408", "2409", "2552", "2658", "2659",
    "5151", "5152", "5155", "5156", "5408", "5409", "5552", "5658", "5659",
    "6151", "6152", "6155", "6156", "6408", "6409", "6552", "6658", "6659",
}
CFOPS_BONIFICACAO_BRINDE_DOACAO = {"5910", "6910", "5911", "6911", "1910", "2910"}
CFOPS_VENDA_COMERCIAL_PADRAO = {
    "5101", "5102", "5103", "5104", "5105", "5106", "5109", "5110", "5111", "5112", "5113", "5114", "5115", "5116", "5117", "5118", "5119", "5120", "5122", "5123", "5124", "5125",
    "6101", "6102", "6103", "6104", "6105", "6106", "6107", "6108", "6109", "6110", "6111", "6112", "6113", "6114", "6115", "6116", "6117", "6118", "6119", "6120", "6122", "6123", "6124", "6125",
}


def _texto_tag(elem, tag_local: str) -> str:
    if elem is None:
        return ""
    for node in elem.iter():
        nome = node.tag.split("}")[-1] if "}" in node.tag else node.tag
        if nome == tag_local:
            return (node.text or "").strip()
    return ""


def _texto_tag_em_secao(raiz, secao_local: str, tag_local: str) -> str:
    sec = _bloco_imposto(raiz, secao_local)
    if sec is None:
        return ""
    return _texto_tag(sec, tag_local)


def _num_tag(elem, tag_local: str, padrao: Decimal = Decimal("0")) -> Decimal:
    txt = _texto_tag(elem, tag_local)
    if not txt:
        return padrao
    return _d(txt, str(padrao))


def _primeiro_num_tag(elem, tags_locais: list[str], padrao: Decimal = Decimal("-1")) -> Decimal:
    for tag in tags_locais:
        txt = _texto_tag(elem, tag)
        if txt != "":
            val = _d(txt, str(_SENTINELA_NUM))
            if val != _SENTINELA_NUM:
                return val
    return padrao


def _bloco_imposto(det, tag_pai: str):
    if det is None:
        return None
    for node in det.iter():
        nome = node.tag.split("}")[-1] if "}" in node.tag else node.tag
        if nome == tag_pai:
            return node
    return None


def _validar_cfop_e_cst(
    nome_trib: str,
    cst: str,
    cfop: str,
    aliq_inf: Decimal,
    val_inf: Decimal,
    regime_tributario: str,
    tp_nf: str = "1",
    id_dest: str = "",
) -> list[str]:
    msgs: list[str] = []
    cst_limpo = (cst or "").strip()
    cfop_limpo = re.sub(r"\D", "", str(cfop or ""))
    regime_low = (regime_tributario or "").lower()
    tp_nf_limpo = str(tp_nf or "1").strip()
    id_dest_limpo = str(id_dest or "").strip()

    if len(cfop_limpo) != 4 or not cfop_limpo.isdigit():
        msgs.append(f"CFOP '{cfop or 'N/I'}' inválido ou incompleto (esperado 4 dígitos)")
        return msgs

    if cfop_limpo not in CFOPS_VALIDOS_NF:
        msgs.append(f"CFOP '{cfop_limpo}' inexistente ou fora da tabela oficial de NF-e")

    primeiro_dig = cfop_limpo[0]
    if tp_nf_limpo == "0" and primeiro_dig in ("5", "6", "7"):
        msgs.append(
            f"CFOP '{cfop_limpo}' de saída (inicia com {primeiro_dig}) em NF-e de ENTRADA (tpNF=0)"
        )
    elif tp_nf_limpo == "1" and primeiro_dig in ("1", "2", "3"):
        msgs.append(
            f"CFOP '{cfop_limpo}' de entrada (inicia com {primeiro_dig}) em NF-e de SAÍDA (tpNF=1)"
        )

    if id_dest_limpo == "1" and primeiro_dig in ("2", "6", "3", "7"):
        msgs.append(
            f"CFOP '{cfop_limpo}' não é interno (inicia com {primeiro_dig}) para operação INTERNA (idDest=1)"
        )
    elif id_dest_limpo == "2" and primeiro_dig in ("1", "5", "3", "7"):
        msgs.append(
            f"CFOP '{cfop_limpo}' não é interestadual (inicia com {primeiro_dig}) para operação INTERESTADUAL (idDest=2)"
        )
    elif id_dest_limpo == "3":
        if tp_nf_limpo == "1" and primeiro_dig != "7":
            msgs.append(
                f"CFOP '{cfop_limpo}' não é de exportação (esperado início 7) para operação com EXTERIOR (idDest=3, tpNF=1)"
            )
        elif tp_nf_limpo == "0" and primeiro_dig != "3":
            msgs.append(
                f"CFOP '{cfop_limpo}' não é de importação do exterior (esperado início 3) para entrada do EXTERIOR (idDest=3, tpNF=0)"
            )

    if primeiro_dig == "3" and id_dest_limpo and id_dest_limpo != "3":
        msgs.append(
            f"CFOP '{cfop_limpo}' de importação/exterior (inicia com 3) com idDest='{id_dest_limpo}' incompatível com exterior (idDest=3)"
        )
    elif primeiro_dig == "7" and id_dest_limpo and id_dest_limpo != "3":
        msgs.append(
            f"CFOP '{cfop_limpo}' de exportação/exterior (inicia com 7) com idDest='{id_dest_limpo}' incompatível com exterior (idDest=3)"
        )

    ambito_uf = (
        "Interna (UF)"
        if primeiro_dig in ("1", "5")
        else ("Interestadual" if primeiro_dig in ("2", "6") else ("Exterior" if primeiro_dig in ("3", "7") else "Outro"))
    )

    if cfop_limpo in CFOPS_DEVOLUCAO_RETORNO or cfop_limpo[1:3] == "20":
        if cst_limpo in ("01", "02") and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"operação de devolução/retorno com débito/crédito de venda tributada (CST 01/02)"
            )

    if cfop_limpo in CFOPS_TRANSFERENCIA or cfop_limpo[1:3] == "15":
        if cst_limpo in ("01", "02") and "simples" not in regime_low:
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"transferência com CST de operação comercial tributada ({cst_limpo})"
            )

    if cfop_limpo in CFOPS_BONIFICACAO_BRINDE_DOACAO:
        if cst_limpo in ("01", "02") and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
            msgs.append(
                f"CFOP x CST ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo} [{ambito_uf}]): "
                f"bonificação/brinde não deve ser tratado como venda tributada padrão"
            )

    if "simples" in regime_low and cst_limpo in ("01", "02") and cfop_limpo in CFOPS_VENDA_COMERCIAL_PADRAO:
        msgs.append(
            f"CFOP x Regime ({nome_trib} CST {cst_limpo} com CFOP {cfop_limpo}): "
            f"regime Simples Nacional selecionado, mas item informa CST tributado '{cst_limpo}'"
        )

    return msgs


def _auditar_tributo_federal(
    nome_trib: str,
    cst: str,
    cfop: str,
    aliq_inf: Decimal,
    val_inf: Decimal,
    vbc_item: Decimal,
    aliq_ref_padrao: Decimal,
    regime_tributario: str,
    tp_nf: str = "1",
    id_dest: str = "",
) -> tuple[bool, list[str]]:
    mensagens: list[str] = []
    cst_limpo = (cst or "").strip()
    regime_low = (regime_tributario or "").lower()
    tol_valor = Decimal("0.02")
    tol_aliq = Decimal("0.05")

    if not cst_limpo:
        mensagens.append(f"CST {nome_trib} não informado no item")
    elif cst_limpo not in CSTS_VALIDOS_PIS_COFINS:
        mensagens.append(f"CST {nome_trib} '{cst_limpo}' inválido/inexistente na tabela oficial")

    mensagens.extend(
        _validar_cfop_e_cst(
            nome_trib, cst_limpo, cfop, aliq_inf, val_inf, regime_tributario, tp_nf=tp_nf, id_dest=id_dest
        )
    )

    if cst_limpo in CSTS_MONOFASICOS and (_r4(aliq_inf) > 0 or _r2(val_inf) > 0):
        mensagens.append(
            f"CST {nome_trib} {cst_limpo} (monofásico) não deve ter alíquota ({_r2(aliq_inf):.2f}%) nem valor (R$ {_r2(val_inf):.2f})"
        )
    elif cst_limpo in CSTS_SEM_INCIDENCIA:
        if _r4(aliq_inf) > 0 or _r2(val_inf) > 0:
            mensagens.append(
                f"CST {nome_trib} {cst_limpo} (sem incidência/alíquota zero) não deve ter alíquota ({_r2(aliq_inf):.2f}%) nem valor (R$ {_r2(val_inf):.2f})"
            )
    else:
        base = vbc_item if vbc_item > 0 else Decimal("0.00")
        if "simples" in regime_low:
            if _r4(aliq_inf) > 0 or _r2(val_inf) > 0:
                mensagens.append(
                    f"{nome_trib} no Simples Nacional com alíquota/valor destacado ({_r2(aliq_inf):.2f}% / R$ {_r2(val_inf):.2f})"
                )
        else:
            if cst_limpo in CSTS_TRIBUTADOS and aliq_inf <= 0:
                mensagens.append(
                    f"CST {nome_trib} {cst_limpo} (tributado) com alíquota zerada (esperado ~{aliq_ref_padrao:.2f}% no {regime_tributario})"
                )
            elif cst_limpo in CSTS_TRIBUTADOS and abs(aliq_inf - aliq_ref_padrao) > tol_aliq:
                mensagens.append(
                    f"CST {nome_trib} {cst_limpo} com alíquota {_r2(aliq_inf):.2f}% divergente da referência ({aliq_ref_padrao:.2f}% • {regime_tributario})"
                )

            aliq_esperada = aliq_inf if aliq_inf > 0 else aliq_ref_padrao
            valor_esperado = _r2(base * (aliq_esperada / Decimal("100")))
            diff_val = _r2(_r2(val_inf) - valor_esperado)
            if abs(diff_val) > tol_valor:
                mensagens.append(
                    f"{nome_trib} divergente (CST {cst_limpo or 'N/I'}, alíq {_r2(aliq_inf):.2f}%): "
                    f"informado R$ {_r2(val_inf):.2f}, esperado R$ {valor_esperado:.2f} (dif: R$ {diff_val:+.2f})"
                )

    return (len(mensagens) > 0), mensagens


def _eh_cenario_sem_cobranca_ibscbs(cst_ibscbs: str, cclass_trib: str) -> bool:
    cods = f"{(cst_ibscbs or '').strip()} {(cclass_trib or '').strip()}".lower()
    if not cods.strip():
        return False
    for termo in ("isento", "imune", "imunidade", "diferid", "suspens", "monofas", "aliquota zero", "alíquota zero", "nao tribut", "não tribut"):
        if termo in cods:
            return True
    return False


def _auditar_componente_ibscbs(
    nome_trib: str,
    val_xml: Decimal,
    aliq_xml: Decimal,
    base_item: Decimal,
    aliq_ref_padrao: Decimal,
    cst_ibscbs: str = "",
    cclass_trib: str = "",
) -> tuple[bool, list[str], Decimal]:
    mensagens: list[str] = []
    cst_limpo = (cst_ibscbs or "").strip()
    cclass_limpo = (cclass_trib or "").strip()
    tol_valor = Decimal("0.02")
    tol_aliq = Decimal("0.05")

    if cst_limpo and not re.fullmatch(r"[A-Za-z0-9]{2,4}", cst_limpo):
        mensagens.append(f"CST {nome_trib} '{cst_limpo}' fora do padrão esperado")

    sem_cobranca = _eh_cenario_sem_cobranca_ibscbs(cst_limpo, cclass_limpo)

    if sem_cobranca:
        if val_xml > tol_valor or aliq_xml > tol_aliq:
            mensagens.append(
                f"{nome_trib} com código isento/diferido/sem cobrança ({cst_limpo or cclass_limpo}) "
                f"possui valor/alíquota informada (R$ {_r2(val_xml):.2f} / {_r2(aliq_xml):.2f}%)"
            )
        val_final = _r2(val_xml) if val_xml >= 0 else Decimal("0.00")
        return (len(mensagens) > 0), mensagens, val_final

    aliq_efetiva = aliq_xml if aliq_xml >= 0 else aliq_ref_padrao
    if aliq_xml >= 0 and aliq_ref_padrao >= 0 and abs(aliq_xml - aliq_ref_padrao) > tol_aliq:
        mensagens.append(
            f"{nome_trib} com alíquota {_r2(aliq_xml):.2f}% divergente da referência ({_r2(aliq_ref_padrao):.2f}%)"
        )

    valor_esperado = _r2(base_item * (aliq_efetiva / Decimal("100")))

    if val_xml >= 0:
        val_inf_r2 = _r2(val_xml)
        diff_val = _r2(val_inf_r2 - valor_esperado)
        if abs(diff_val) > tol_valor:
            mensagens.append(
                f"{nome_trib} divergente (CST {cst_limpo or 'N/I'}, cClassTrib {cclass_limpo or 'N/I'}, "
                f"base R$ {_r2(base_item):.2f}, alíq {_r2(aliq_efetiva):.2f}%): "
                f"informado R$ {val_inf_r2:.2f}, esperado R$ {valor_esperado:.2f} (dif: R$ {diff_val:+.2f})"
            )
        return (len(mensagens) > 0), mensagens, val_inf_r2

    return (len(mensagens) > 0), mensagens, valor_esperado


def importar_xmls_para_supabase(
    arquivos_xml,
    aliq_ibs_pct: float = 0.10,
    aliq_cbs_pct: float = 0.90,
    aliq_pis_ref_pct: float = 1.65,
    aliq_cofins_ref_pct: float = 7.60,
    regime_tributario: str = "Lucro Real (Não Cumulativo)",
) -> tuple[int, int]:
    inicializar_tabelas()
    ctx = obter_contexto_origem()
    usuario_atual = st.session_state.get("usuario_logado", "")

    mapa_ncm_cest = carregar_mapa_ncm_cest_banco()
    mapa_aliquotas_uf = carregar_aliquotas_uf_banco()

    aliq_ibs_ref = _d(aliq_ibs_pct, "0.10")
    aliq_cbs_ref = _d(aliq_cbs_pct, "0.90")
    aliq_pis_ref = _d(aliq_pis_ref_pct, "1.65")
    aliq_cofins_ref = _d(aliq_cofins_ref_pct, "7.60")
    metade_ibs_ref = _r4(aliq_ibs_ref / Decimal("2"))

    tol_totais = Decimal("0.02")

    conn = get_conn()
    docs_salvos = 0
    itens_salvos = 0
    chaves_importadas: list[str] = []
    try:
        with conn.cursor() as cur:
            for arq in arquivos_xml:
                conteudo = arq.read()
                if not conteudo:
                    continue
                xml_sha256 = hashlib.sha256(conteudo).hexdigest()
                raiz = ET.fromstring(conteudo)
                chave = _texto_tag(raiz, "chNFe") or arq.name
                chaves_importadas.append(chave)
                n_nf = _texto_tag(raiz, "nNF")
                uf_cod = _texto_tag(raiz, "cUF")
                uf_emit = normalizar_uf(_texto_tag_em_secao(raiz, "emit", "UF") or uf_cod)
                uf_dest = normalizar_uf(_texto_tag_em_secao(raiz, "dest", "UF") or uf_emit)
                uf = uf_dest or uf_emit or uf_cod
                tp_nf = _texto_tag(raiz, "tpNF") or "1"
                id_dest = _texto_tag(raiz, "idDest")
                emitente = _texto_tag_em_secao(raiz, "emit", "xNome") or _texto_tag(raiz, "xNome")
                dh_emi = _texto_tag(raiz, "dhEmi") or _texto_tag(raiz, "dEmi")
                v_nf = _num_tag(raiz, "vNF", Decimal("0"))

                bloco_total = _bloco_imposto(raiz, "total") or raiz
                vprod_tot_xml = _primeiro_num_tag(bloco_total, ["vProd"], Decimal("-1"))
                vdesc_tot_xml = _primeiro_num_tag(bloco_total, ["vDesc"], Decimal("-1"))
                vfrete_tot_xml = _primeiro_num_tag(bloco_total, ["vFrete"], Decimal("-1"))
                vseg_tot_xml = _primeiro_num_tag(bloco_total, ["vSeg"], Decimal("-1"))
                voutro_tot_xml = _primeiro_num_tag(bloco_total, ["vOutro"], Decimal("-1"))
                vpis_tot_xml = _primeiro_num_tag(bloco_total, ["vPIS"], Decimal("-1"))
                vcofins_tot_xml = _primeiro_num_tag(bloco_total, ["vCOFINS"], Decimal("-1"))
                vibs_uf_tot_xml = _primeiro_num_tag(bloco_total, ["vIBSUF"], Decimal("-1"))
                vibs_mun_tot_xml = _primeiro_num_tag(bloco_total, ["vIBSMun"], Decimal("-1"))
                vibs_tot_xml = _primeiro_num_tag(bloco_total, ["vIBS", "vIBC"], Decimal("-1"))
                vcbs_tot_xml = _primeiro_num_tag(bloco_total, ["vCBS"], Decimal("-1"))

                cur.execute(
                    "SELECT * FROM gadfiscal_documentos WHERE chave_nfe = %s",
                    (chave,),
                )
                doc_anterior = cur.fetchone()
                ja_existia = doc_anterior is not None
                acao_nfe = "REIMPORTAR_XML" if ja_existia else "IMPORTAR_XML"
                nova_versao = (int(doc_anterior.get("versao_importacao") or 1) + 1) if ja_existia else 1

                snap_antes = None
                if ja_existia and doc_anterior:
                    cur.execute(
                        "SELECT * FROM gadfiscal_itens WHERE chave_nfe = %s ORDER BY id ASC",
                        (chave,),
                    )
                    itens_anteriores = [dict(r) for r in cur.fetchall()]
                    snap_antes = _montar_snapshot_nfe(dict(doc_anterior), itens_anteriores)

                dets = [
                    el for el in raiz.iter()
                    if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "det"
                ]

                tem_ibscbs_doc = False
                divergencia_doc = False
                motivos_doc: list[str] = []

                ibs_uf_total_doc = Decimal("0.00")
                ibs_mun_total_doc = Decimal("0.00")
                ibs_total_doc = Decimal("0.00")
                cbs_total_doc = Decimal("0.00")

                soma_vprod_itens = Decimal("0.00")
                soma_vdesc_itens = Decimal("0.00")
                soma_vfrete_itens = Decimal("0.00")
                soma_vseg_itens = Decimal("0.00")
                soma_voutro_itens = Decimal("0.00")
                soma_vpis_itens = Decimal("0.00")
                soma_vcofins_itens = Decimal("0.00")

                itens_novos_snap: list[dict] = []

                cur.execute("DELETE FROM gadfiscal_itens WHERE chave_nfe = %s", (chave,))

                for det in dets:
                    n_item = det.attrib.get("nItem", "")
                    ncm = normalizar_ncm(_texto_tag(det, "NCM"))
                    cest = normalizar_cest(_texto_tag(det, "CEST"))
                    cfop = _texto_tag(det, "CFOP")
                    xprod = _texto_tag(det, "xProd")
                    orig_merc = _texto_tag(det, "orig") or "0"
                    cst_icms = _texto_tag(det, "CST") or _texto_tag(det, "CSOSN")
                    aliq_icms_inf = _primeiro_num_tag(_bloco_imposto(det, "ICMS") or det, ["pICMS"], Decimal("0"))
                    aliq_fcp_inf = _primeiro_num_tag(_bloco_imposto(det, "ICMS") or det, ["pFCP", "pFECP"], Decimal("0"))

                    vprod = _num_tag(det, "vProd", Decimal("0"))
                    vdesc = _num_tag(det, "vDesc", Decimal("0"))
                    vfrete = _num_tag(det, "vFrete", Decimal("0"))
                    vseg = _num_tag(det, "vSeg", Decimal("0"))
                    voutro = _num_tag(det, "vOutro", Decimal("0"))
                    base_padrao_item = max(Decimal("0.00"), vprod - vdesc)

                    soma_vprod_itens = _r2(soma_vprod_itens + vprod)
                    soma_vdesc_itens = _r2(soma_vdesc_itens + vdesc)
                    soma_vfrete_itens = _r2(soma_vfrete_itens + vfrete)
                    soma_vseg_itens = _r2(soma_vseg_itens + vseg)
                    soma_voutro_itens = _r2(soma_voutro_itens + voutro)

                    bloco_pis = _bloco_imposto(det, "PIS")
                    cst_pis = _texto_tag(bloco_pis, "CST")
                    aliq_pis = _num_tag(bloco_pis, "pPIS", Decimal("0"))
                    valor_pis = _num_tag(bloco_pis, "vPIS", Decimal("0"))
                    vbc_pis = _num_tag(bloco_pis, "vBC", base_padrao_item)

                    bloco_cofins = _bloco_imposto(det, "COFINS")
                    cst_cofins = _texto_tag(bloco_cofins, "CST")
                    aliq_cofins = _num_tag(bloco_cofins, "pCOFINS", Decimal("0"))
                    valor_cofins = _num_tag(bloco_cofins, "vCOFINS", Decimal("0"))
                    vbc_cofins = _num_tag(bloco_cofins, "vBC", base_padrao_item)

                    soma_vpis_itens = _r2(soma_vpis_itens + valor_pis)
                    soma_vcofins_itens = _r2(soma_vcofins_itens + valor_cofins)

                    xml_str = ET.tostring(det, encoding="unicode")
                    tem_tag_ibs = bool(
                        re.search(
                            r"\b(IBS|IBC|CBS|gIBSCBS|vIBS|vIBSUF|vIBSMun|vIBC|vCBS)\b",
                            xml_str,
                            flags=re.IGNORECASE,
                        )
                    )
                    if tem_tag_ibs:
                        tem_ibscbs_doc = True

                    bloco_ibscbs = (
                        _bloco_imposto(det, "gIBSCBS")
                        or _bloco_imposto(det, "IBSCBS")
                        or det
                    )
                    cst_ibscbs = _texto_tag(bloco_ibscbs, "CST")
                    cclass_trib = _texto_tag(bloco_ibscbs, "cClassTrib")

                    vbc_ibscbs_xml = _primeiro_num_tag(bloco_ibscbs, ["vBC"], Decimal("-1"))
                    base_ibscbs_item = vbc_ibscbs_xml if vbc_ibscbs_xml >= 0 else base_padrao_item

                    ibs_uf_xml = _primeiro_num_tag(bloco_ibscbs, ["vIBSUF"], Decimal("-1"))
                    ibs_mun_xml = _primeiro_num_tag(bloco_ibscbs, ["vIBSMun"], Decimal("-1"))
                    ibs_tot_item_xml = _primeiro_num_tag(bloco_ibscbs, ["vIBS", "vIBC"], Decimal("-1"))

                    aliq_ibs_uf_xml = _primeiro_num_tag(bloco_ibscbs, ["pIBSUF"], Decimal("-1"))
                    aliq_ibs_mun_xml = _primeiro_num_tag(bloco_ibscbs, ["pIBSMun"], Decimal("-1"))
                    aliq_ibs_xml = _primeiro_num_tag(bloco_ibscbs, ["pIBS", "pIBC"], Decimal("-1"))

                    cbs_xml = _primeiro_num_tag(bloco_ibscbs, ["vCBS"], Decimal("-1"))
                    aliq_cbs_xml = _primeiro_num_tag(bloco_ibscbs, ["pCBS"], Decimal("-1"))

                    divergente = False
                    motivos_item: list[str] = []

                    div_fiscal_uf, msgs_fiscal_uf, _ = validar_ncm_cest_uf_item(
                        ncm=ncm,
                        cest=cest,
                        cfop=cfop,
                        cst_icms=cst_icms,
                        origem_mercadoria=orig_merc,
                        uf_emit=uf_emit,
                        uf_dest=uf_dest,
                        aliq_icms_inf=aliq_icms_inf,
                        aliq_fcp_inf=aliq_fcp_inf,
                        mapa_ncm_cest=mapa_ncm_cest,
                        mapa_aliquotas_uf=mapa_aliquotas_uf,
                    )
                    if div_fiscal_uf:
                        divergente = True
                        motivos_item.extend(msgs_fiscal_uf)

                    div_pis, msgs_pis = _auditar_tributo_federal(
                        "PIS",
                        cst_pis,
                        cfop,
                        aliq_pis,
                        valor_pis,
                        vbc_pis,
                        aliq_pis_ref,
                        regime_tributario,
                        tp_nf=tp_nf,
                        id_dest=id_dest,
                    )
                    if div_pis:
                        divergente = True
                        motivos_item.extend(msgs_pis)

                    div_cofins, msgs_cofins = _auditar_tributo_federal(
                        "COFINS",
                        cst_cofins,
                        cfop,
                        aliq_cofins,
                        valor_cofins,
                        vbc_cofins,
                        aliq_cofins_ref,
                        regime_tributario,
                        tp_nf=tp_nf,
                        id_dest=id_dest,
                    )
                    if div_cofins:
                        divergente = True
                        motivos_item.extend(msgs_cofins)

                    tem_detalhe_uf_mun = (ibs_uf_xml >= 0 or ibs_mun_xml >= 0 or aliq_ibs_uf_xml >= 0 or aliq_ibs_mun_xml >= 0)

                    if tem_detalhe_uf_mun:
                        ref_uf = aliq_ibs_uf_xml if aliq_ibs_uf_xml >= 0 else metade_ibs_ref
                        ref_mun = aliq_ibs_mun_xml if aliq_ibs_mun_xml >= 0 else metade_ibs_ref

                        div_uf, msgs_uf, ibs_uf_calc = _auditar_componente_ibscbs(
                            "IBS UF", ibs_uf_xml, aliq_ibs_uf_xml, base_ibscbs_item, ref_uf, cst_ibscbs, cclass_trib
                        )
                        div_mun, msgs_mun, ibs_mun_calc = _auditar_componente_ibscbs(
                            "IBS Mun", ibs_mun_xml, aliq_ibs_mun_xml, base_ibscbs_item, ref_mun, cst_ibscbs, cclass_trib
                        )
                        if div_uf:
                            divergente = True
                            motivos_item.extend(msgs_uf)
                        if div_mun:
                            divergente = True
                            motivos_item.extend(msgs_mun)

                        ibs_calc = _r2(ibs_uf_calc + ibs_mun_calc)
                        if ibs_tot_item_xml >= 0 and abs(_r2(ibs_tot_item_xml) - ibs_calc) > tol_totais:
                            divergente = True
                            motivos_item.append(
                                f"IBS item divergente: vIBS informado R$ {_r2(ibs_tot_item_xml):.2f} vs. "
                                f"IBS UF+Mun R$ {ibs_calc:.2f} (dif: R$ {_r2(_r2(ibs_tot_item_xml) - ibs_calc):+.2f})"
                            )
                    else:
                        div_ibs, msgs_ibs, ibs_calc = _auditar_componente_ibscbs(
                            "IBS/IBC", ibs_tot_item_xml, aliq_ibs_xml, base_ibscbs_item, aliq_ibs_ref, cst_ibscbs, cclass_trib
                        )
                        if div_ibs:
                            divergente = True
                            motivos_item.extend(msgs_ibs)
                        ibs_uf_calc = Decimal("0.00")
                        ibs_mun_calc = Decimal("0.00")

                    div_cbs, msgs_cbs, cbs_calc = _auditar_componente_ibscbs(
                        "CBS", cbs_xml, aliq_cbs_xml, base_ibscbs_item, aliq_cbs_ref, cst_ibscbs, cclass_trib
                    )
                    if div_cbs:
                        divergente = True
                        motivos_item.extend(msgs_cbs)

                    ibs_uf_total_doc = _r2(ibs_uf_total_doc + ibs_uf_calc)
                    ibs_mun_total_doc = _r2(ibs_mun_total_doc + ibs_mun_calc)
                    ibs_total_doc = _r2(ibs_total_doc + ibs_calc)
                    cbs_total_doc = _r2(cbs_total_doc + cbs_calc)

                    motivo_item = " | ".join(dict.fromkeys(motivos_item))
                    if divergente:
                        divergencia_doc = True
                        for m in dict.fromkeys(motivos_item):
                            if m not in motivos_doc:
                                motivos_doc.append(m)

                    cur.execute(
                        """
                        INSERT INTO gadfiscal_itens (
                            chave_nfe, numero_nf, uf, n_item, ncm, cest, cfop, descricao,
                            valor_item, aliq_icms, aliq_fcp,
                            cst_pis, aliq_pis, valor_pis,
                            cst_cofins, aliq_cofins, valor_cofins,
                            tem_ibscbs, ibs_uf_calculado, ibs_mun_calculado,
                            ibs_calculado, cbs_calculado, divergente, motivo
                        ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                        """,
                        (
                            chave, n_nf, uf, n_item, ncm, cest, cfop, xprod,
                            _float_seguro(_r2(vprod)),
                            _float_seguro(_r4(aliq_icms_inf)), _float_seguro(_r4(aliq_fcp_inf)),
                            cst_pis, _float_seguro(_r4(aliq_pis)), _float_seguro(_r2(valor_pis)),
                            cst_cofins, _float_seguro(_r4(aliq_cofins)), _float_seguro(_r2(valor_cofins)),
                            tem_tag_ibs,
                            _float_seguro(ibs_uf_calc), _float_seguro(ibs_mun_calc),
                            _float_seguro(ibs_calc), _float_seguro(cbs_calc),
                            divergente, motivo_item,
                        ),
                    )
                    itens_salvos += 1
                    itens_novos_snap.append(
                        {
                            "n_item": str(n_item),
                            "ncm": str(ncm),
                            "cest": str(cest),
                            "cfop": str(cfop),
                            "descricao": str(xprod),
                            "valor_item": _float_seguro(_r2(vprod)),
                            "aliq_icms": _float_seguro(_r4(aliq_icms_inf)),
                            "aliq_fcp": _float_seguro(_r4(aliq_fcp_inf)),
                            "cst_pis": str(cst_pis),
                            "aliq_pis": _float_seguro(_r4(aliq_pis)),
                            "valor_pis": _float_seguro(_r2(valor_pis)),
                            "cst_cofins": str(cst_cofins),
                            "aliq_cofins": _float_seguro(_r4(aliq_cofins)),
                            "valor_cofins": _float_seguro(_r2(valor_cofins)),
                            "ibs_uf_calculado": _float_seguro(ibs_uf_calc),
                            "ibs_mun_calculado": _float_seguro(ibs_mun_calc),
                            "ibs_calculado": _float_seguro(ibs_calc),
                            "cbs_calculado": _float_seguro(cbs_calc),
                            "divergente": bool(divergente),
                            "motivo": str(motivo_item),
                        }
                    )

                ibs_xml_consolidado = (
                    vibs_tot_xml
                    if vibs_tot_xml >= 0
                    else (
                        _r2(max(Decimal("0.00"), vibs_uf_tot_xml) + max(Decimal("0.00"), vibs_mun_tot_xml))
                        if (vibs_uf_tot_xml >= 0 or vibs_mun_tot_xml >= 0)
                        else Decimal("-1")
                    )
                )

                conferencia_totais = {
                    "vProd_xml": _float_seguro(_r2(vprod_tot_xml)) if vprod_tot_xml >= 0 else None,
                    "vProd_itens": _float_seguro(soma_vprod_itens),
                    "vDesc_xml": _float_seguro(_r2(vdesc_tot_xml)) if vdesc_tot_xml >= 0 else None,
                    "vDesc_itens": _float_seguro(soma_vdesc_itens),
                    "vFrete_xml": _float_seguro(_r2(vfrete_tot_xml)) if vfrete_tot_xml >= 0 else None,
                    "vFrete_itens": _float_seguro(soma_vfrete_itens),
                    "vSeg_xml": _float_seguro(_r2(vseg_tot_xml)) if vseg_tot_xml >= 0 else None,
                    "vSeg_itens": _float_seguro(soma_vseg_itens),
                    "vOutro_xml": _float_seguro(_r2(voutro_tot_xml)) if voutro_tot_xml >= 0 else None,
                    "vOutro_itens": _float_seguro(soma_voutro_itens),
                    "vPIS_xml": _float_seguro(_r2(vpis_tot_xml)) if vpis_tot_xml >= 0 else None,
                    "vPIS_itens": _float_seguro(soma_vpis_itens),
                    "vCOFINS_xml": _float_seguro(_r2(vcofins_tot_xml)) if vcofins_tot_xml >= 0 else None,
                    "vCOFINS_itens": _float_seguro(soma_vcofins_itens),
                    "vIBSUF_xml": _float_seguro(_r2(vibs_uf_tot_xml)) if vibs_uf_tot_xml >= 0 else None,
                    "vIBSUF_itens": _float_seguro(ibs_uf_total_doc),
                    "vIBSMun_xml": _float_seguro(_r2(vibs_mun_tot_xml)) if vibs_mun_tot_xml >= 0 else None,
                    "vIBSMun_itens": _float_seguro(ibs_mun_total_doc),
                    "vIBS_xml": _float_seguro(_r2(ibs_xml_consolidado)) if ibs_xml_consolidado >= 0 else None,
                    "vIBS_itens_calc": _float_seguro(ibs_total_doc),
                    "vCBS_xml": _float_seguro(_r2(vcbs_tot_xml)) if vcbs_tot_xml >= 0 else None,
                    "vCBS_itens_calc": _float_seguro(cbs_total_doc),
                }

                if vprod_tot_xml >= 0:
                    d_vprod = _r2(_r2(vprod_tot_xml) - soma_vprod_itens)
                    if abs(d_vprod) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vProd): informado R$ {_r2(vprod_tot_xml):.2f} vs. soma dos itens R$ {soma_vprod_itens:.2f} (dif: R$ {d_vprod:+.2f})"
                        )
                if vdesc_tot_xml >= 0:
                    d_vdesc = _r2(_r2(vdesc_tot_xml) - soma_vdesc_itens)
                    if abs(d_vdesc) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vDesc): informado R$ {_r2(vdesc_tot_xml):.2f} vs. soma dos itens R$ {soma_vdesc_itens:.2f} (dif: R$ {d_vdesc:+.2f})"
                        )
                if vfrete_tot_xml >= 0 and soma_vfrete_itens > 0:
                    d_vfrete = _r2(_r2(vfrete_tot_xml) - soma_vfrete_itens)
                    if abs(d_vfrete) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vFrete): informado R$ {_r2(vfrete_tot_xml):.2f} vs. soma dos itens R$ {soma_vfrete_itens:.2f} (dif: R$ {d_vfrete:+.2f})"
                        )
                if vseg_tot_xml >= 0 and soma_vseg_itens > 0:
                    d_vseg = _r2(_r2(vseg_tot_xml) - soma_vseg_itens)
                    if abs(d_vseg) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vSeg): informado R$ {_r2(vseg_tot_xml):.2f} vs. soma dos itens R$ {soma_vseg_itens:.2f} (dif: R$ {d_vseg:+.2f})"
                        )
                if voutro_tot_xml >= 0 and soma_voutro_itens > 0:
                    d_voutro = _r2(_r2(voutro_tot_xml) - soma_voutro_itens)
                    if abs(d_voutro) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vOutro): informado R$ {_r2(voutro_tot_xml):.2f} vs. soma dos itens R$ {soma_voutro_itens:.2f} (dif: R$ {d_voutro:+.2f})"
                        )
                if vpis_tot_xml >= 0:
                    d_vpis = _r2(_r2(vpis_tot_xml) - soma_vpis_itens)
                    if abs(d_vpis) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vPIS): informado R$ {_r2(vpis_tot_xml):.2f} vs. soma dos itens R$ {soma_vpis_itens:.2f} (dif: R$ {d_vpis:+.2f})"
                        )
                if vcofins_tot_xml >= 0:
                    d_vcof = _r2(_r2(vcofins_tot_xml) - soma_vcofins_itens)
                    if abs(d_vcof) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vCOFINS): informado R$ {_r2(vcofins_tot_xml):.2f} vs. soma dos itens R$ {soma_vcofins_itens:.2f} (dif: R$ {d_vcof:+.2f})"
                        )
                if vibs_uf_tot_xml >= 0:
                    d_ibs_uf = _r2(_r2(vibs_uf_tot_xml) - ibs_uf_total_doc)
                    if abs(d_ibs_uf) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vIBSUF): informado R$ {_r2(vibs_uf_tot_xml):.2f} vs. itens IBS UF R$ {ibs_uf_total_doc:.2f} (dif: R$ {d_ibs_uf:+.2f})"
                        )
                if vibs_mun_tot_xml >= 0:
                    d_ibs_mun = _r2(_r2(vibs_mun_tot_xml) - ibs_mun_total_doc)
                    if abs(d_ibs_mun) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vIBSMun): informado R$ {_r2(vibs_mun_tot_xml):.2f} vs. itens IBS Mun R$ {ibs_mun_total_doc:.2f} (dif: R$ {d_ibs_mun:+.2f})"
                        )
                if ibs_xml_consolidado >= 0:
                    d_ibs = _r2(_r2(ibs_xml_consolidado) - ibs_total_doc)
                    if abs(d_ibs) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vIBS): informado R$ {_r2(ibs_xml_consolidado):.2f} vs. itens IBS R$ {ibs_total_doc:.2f} (dif: R$ {d_ibs:+.2f})"
                        )
                if vcbs_tot_xml >= 0:
                    d_cbs = _r2(_r2(vcbs_tot_xml) - cbs_total_doc)
                    if abs(d_cbs) > tol_totais:
                        divergencia_doc = True
                        motivos_doc.append(
                            f"Total da NF-e (vCBS): informado R$ {_r2(vcbs_tot_xml):.2f} vs. itens CBS R$ {cbs_total_doc:.2f} (dif: R$ {d_cbs:+.2f})"
                        )

                motivo_doc_str = " | ".join(dict.fromkeys(motivos_doc))

                cur.execute(
                    """
                    INSERT INTO gadfiscal_documentos (
                        chave_nfe, numero_nf, uf, emitente, data_emissao, valor_nf,
                        ibs_uf_total, ibs_mun_total, ibs_total, cbs_total,
                        possui_ibscbs, divergencia_real, motivo_divergencia,
                        xml_sha256, versao_importacao, importado_por, maquina_origem, ip_origem
                    ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    ON CONFLICT (chave_nfe) DO UPDATE SET
                        numero_nf = EXCLUDED.numero_nf,
                        uf = EXCLUDED.uf,
                        emitente = EXCLUDED.emitente,
                        data_emissao = EXCLUDED.data_emissao,
                        valor_nf = EXCLUDED.valor_nf,
                        ibs_uf_total = EXCLUDED.ibs_uf_total,
                        ibs_mun_total = EXCLUDED.ibs_mun_total,
                        ibs_total = EXCLUDED.ibs_total,
                        cbs_total = EXCLUDED.cbs_total,
                        possui_ibscbs = EXCLUDED.possui_ibscbs,
                        divergencia_real = EXCLUDED.divergencia_real,
                        motivo_divergencia = EXCLUDED.motivo_divergencia,
                        xml_sha256 = EXCLUDED.xml_sha256,
                        versao_importacao = EXCLUDED.versao_importacao,
                        importado_por = EXCLUDED.importado_por,
                        maquina_origem = EXCLUDED.maquina_origem,
                        ip_origem = EXCLUDED.ip_origem
                    """,
                    (
                        chave, n_nf, uf, emitente, dh_emi, _float_seguro(_r2(v_nf)),
                        _float_seguro(ibs_uf_total_doc), _float_seguro(ibs_mun_total_doc),
                        _float_seguro(ibs_total_doc), _float_seguro(cbs_total_doc),
                        tem_ibscbs_doc, divergencia_doc, motivo_doc_str,
                        xml_sha256, nova_versao, usuario_atual, ctx["nome_maquina"], ctx["ip_cliente"],
                    ),
                )
                docs_salvos += 1

                snap_depois = _montar_snapshot_nfe(
                    {
                        "chave_nfe": chave,
                        "numero_nf": n_nf,
                        "uf": uf,
                        "emitente": emitente,
                        "data_emissao": dh_emi,
                        "valor_nf": _float_seguro(_r2(v_nf)),
                        "ibs_uf_total": _float_seguro(ibs_uf_total_doc),
                        "ibs_mun_total": _float_seguro(ibs_mun_total_doc),
                        "ibs_total": _float_seguro(ibs_total_doc),
                        "cbs_total": _float_seguro(cbs_total_doc),
                        "possui_ibscbs": tem_ibscbs_doc,
                        "divergencia_real": divergencia_doc,
                        "motivo_divergencia": motivo_doc_str,
                        "xml_sha256": xml_sha256,
                        "versao_importacao": nova_versao,
                        "importado_por": usuario_atual,
                        "maquina_origem": ctx["nome_maquina"],
                        "ip_origem": ctx["ip_cliente"],
                    },
                    itens_novos_snap,
                )
                if snap_depois is not None:
                    snap_depois["regime_tributario"] = regime_tributario
                    snap_depois["aliquotas_referencia"] = {
                        "ibs_pct": _float_seguro(_r4(aliq_ibs_ref)),
                        "cbs_pct": _float_seguro(_r4(aliq_cbs_ref)),
                        "pis_pct": _float_seguro(_r4(aliq_pis_ref)),
                        "cofins_pct": _float_seguro(_r4(aliq_cofins_ref)),
                    }
                    snap_depois["conferencia_totais"] = conferencia_totais

                if ja_existia and snap_antes and snap_depois:
                    diff_forense = _comparar_snapshots_nfe(snap_antes, snap_depois)
                    hash_ant = str(snap_antes.get("xml_sha256") or "")
                    status_hash = (
                        "SHA256 IDENTICO"
                        if hash_ant == xml_sha256
                        else f"SHA256 ALTERADO ({hash_ant[:10]}... -> {xml_sha256[:10]}...)"
                    )
                    resumo_diff = (
                        f"Itens alterados: {diff_forense['qtd_itens_alterados']}, "
                        f"adicionados: {diff_forense['qtd_itens_adicionados']}, "
                        f"removidos: {diff_forense['qtd_itens_removidos']}"
                    )
                    detalhe_log = (
                        f"Versão v{nova_versao} • Regime: {regime_tributario} • Arquivo '{arq.name}' • "
                        f"{status_hash} • {len(dets)} item(ns) • Diff: {resumo_diff}"
                    )
                    payload_depois = {
                        "snapshot": snap_depois,
                        "diff_forense": diff_forense,
                    }
                else:
                    detalhe_log = (
                        f"Versão v1 • Regime: {regime_tributario} • Arquivo '{arq.name}' • "
                        f"SHA256: {xml_sha256[:12]}... • {len(dets)} item(ns) • Valor NF: {_r2(v_nf):.2f} • "
                        f"IBS: {ibs_total_doc:.2f} (UF {ibs_uf_total_doc:.2f} / Mun {ibs_mun_total_doc:.2f}) • "
                        f"CBS: {cbs_total_doc:.2f} • Divergência: {'SIM' if divergencia_doc else 'NÃO'}"
                    )
                    payload_depois = snap_depois

                registrar_auditoria_sistema(
                    acao=acao_nfe,
                    chave_nfe=chave,
                    numero_nf=n_nf,
                    detalhes=detalhe_log,
                    antes_dado=snap_antes,
                    depois_dado=payload_depois,
                    cur_existente=cur,
                )

            recalcular_totais_por_nfe(cur, chaves_importadas)
        conn.commit()
    finally:
        conn.close()
    return docs_salvos, itens_salvos


def _ao_mudar_menu():
    _registrar_atividade_sessao()
    escolha = st.session_state.get("select_menu_gadfiscal", "Auditoria Fiscal")
    st.session_state.menu_aberto = escolha in (
        "Menu GADFISCAL • Usuários",
        "Auditoria do Sistema",
    )


def _ao_mudar_regime_importacao():
    _registrar_atividade_sessao()
    regime_sel = st.session_state.get("sb_regime_importacao", "Lucro Real (Não Cumulativo)")
    params_reg = REGIMES_TRIBUTARIOS.get(regime_sel, {"pis": Decimal("1.65"), "cofins": Decimal("7.60")})
    st.session_state["num_ref_pis"] = float(params_reg["pis"])
    st.session_state["num_ref_cofins"] = float(params_reg["cofins"])


# ---------------------------------------------------------------------------
# Execução principal
# ---------------------------------------------------------------------------
exigir_login()

if "tick_dados" not in st.session_state:
    st.session_state.tick_dados = 0
if "ultima_atualizacao" not in st.session_state:
    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
if "menu_aberto" not in st.session_state:
    st.session_state.menu_aberto = False
if "select_menu_gadfiscal" not in st.session_state:
    st.session_state["select_menu_gadfiscal"] = "Auditoria Fiscal"

perfil_atual = st.session_state.get("perfil_logado", "")
pode_gerenciar_usuarios = tem_permissao(perfil_atual, "gerenciar_usuarios")
pode_excluir_notas = tem_permissao(perfil_atual, "excluir_notas")
pode_limpar_base = tem_permissao(perfil_atual, "limpar_base")
pode_ajustar_aliquotas = tem_permissao(perfil_atual, "ajustar_aliquotas")
pode_auditoria_sistema = tem_permissao(perfil_atual, "auditoria_sistema")

opcao_menu_atual = st.session_state.get("select_menu_gadfiscal", "Auditoria Fiscal")
visualizando_auditoria_sys = opcao_menu_atual == "Auditoria do Sistema"

db_url = get_database_url()
try:
    inicializar_tabelas()
    docs_df, itens_df, usuarios_df, auditoria_sys_df = carregar_dados(
        db_url,
        st.session_state.tick_dados,
        incluir_auditoria_sys=(visualizando_auditoria_sys and pode_auditoria_sistema),
    )
    status_banco = "PostgreSQL (Supabase)"
except Exception as exc:
    st.error(f"Erro ao carregar dados do Supabase: {exc}")
    docs_df = pd.DataFrame()
    itens_df = pd.DataFrame()
    usuarios_df = pd.DataFrame()
    auditoria_sys_df = pd.DataFrame()
    status_banco = "Conexão pendente"

ctx_sessao = obter_contexto_origem()

col_logo, col_menu_sel, col_timeout_sel, col_dica = st.columns([2, 3.2, 2.5, 4.3], vertical_alignment="center")
with col_logo:
    st.markdown('<div class="btn-logo-gadfiscal">', unsafe_allow_html=True)
    if st.button("🛡️ GADFISCAL", key="btn_logo_gadfiscal"):
        _registrar_atividade_sessao()
        st.session_state.menu_aberto = not st.session_state.menu_aberto
        if st.session_state.menu_aberto and st.session_state["select_menu_gadfiscal"] == "Auditoria Fiscal":
            st.session_state["select_menu_gadfiscal"] = "Menu GADFISCAL • Usuários"
        elif not st.session_state.menu_aberto:
            st.session_state["select_menu_gadfiscal"] = "Auditoria Fiscal"
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

with col_menu_sel:
    opcao_menu = st.selectbox(
        "Menu GADFISCAL",
        ["Auditoria Fiscal", "Menu GADFISCAL • Usuários", "Auditoria do Sistema"],
        key="select_menu_gadfiscal",
        on_change=_ao_mudar_menu,
        label_visibility="collapsed",
    )

with col_timeout_sel:
    opcoes_inatividade = {
        "⏱️ Inatividade: 5 min": 300,
        "⏱️ Inatividade: 15 min": 900,
        "⏱️ Inatividade: 30 min": 1800,
        "⏱️ Inatividade: 60 min": 3600,
    }
    rotulos_inatividade = list(opcoes_inatividade.keys())
    limite_atual_seg = int(st.session_state.get("limite_inatividade_seg") or 900)
    idx_padrao = 1
    for idx_opt, (_, seg_opt) in enumerate(opcoes_inatividade.items()):
        if seg_opt == limite_atual_seg:
            idx_padrao = idx_opt
            break
    rotulo_inativ_sel = st.selectbox(
        "Tempo de inatividade",
        options=rotulos_inatividade,
        index=idx_padrao,
        key="sb_limite_inatividade",
        label_visibility="collapsed",
    )
    novo_limite_seg = opcoes_inatividade[rotulo_inativ_sel]
    if novo_limite_seg != limite_atual_seg:
        st.session_state.limite_inatividade_seg = novo_limite_seg
        _registrar_atividade_sessao()

with col_dica:
    st.markdown(
        '<div class="dica-menu-topo">Selecione <strong>Menu GADFISCAL • Usuários</strong> ou <strong>Auditoria do Sistema</strong></div>',
        unsafe_allow_html=True,
    )

if opcao_menu == "Menu GADFISCAL • Usuários":
    with st.sidebar:
        st.markdown("### 🛡️ Menu GADFISCAL")
        st.caption(
            f"Usuário: **{st.session_state.usuario_logado}** • Perfil: **{perfil_atual}**"
        )
        st.caption(
            f"Máquina: **{ctx_sessao['nome_maquina']}** • IP: **{ctx_sessao['ip_cliente']}**"
        )
        st.caption(
            f"Auto-logout inatividade: **{int(st.session_state.limite_inatividade_seg // 60)} min**"
        )
        st.success(f"Conectado: {status_banco}")
        st.markdown("#### Cadastro de Usuários")
        if not pode_gerenciar_usuarios:
            st.warning("Apenas perfil MASTER pode cadastrar usuários.")
            render_guia_permissoes()
        else:
            with st.form("form_sidebar_usuario", clear_on_submit=True):
                u_novo = st.text_input("Usuário")
                s_novo = st.text_input("Senha inicial", type="password")
                p_novo = st.selectbox("Perfil", ["OPERADOR", "AUDITOR", "MASTER"])
                salvar_u = st.form_submit_button("Cadastrar usuário")
            render_guia_permissoes(p_novo)
            if salvar_u:
                _registrar_atividade_sessao()
                if not u_novo.strip() or not s_novo.strip():
                    st.error("Informe usuário e senha.")
                else:
                    try:
                        salvar_usuario_supabase(u_novo, s_novo, p_novo)
                        st.cache_data.clear()
                        st.session_state.tick_dados += 1
                        st.success(f"Usuário '{u_novo.strip()}' salvo.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Erro ao salvar usuário: {exc}")

        if st.button("Sair do sistema", key="btn_sair_sidebar"):
            _saida_limpa_manual()
            st.rerun()

if opcao_menu == "Menu GADFISCAL • Usuários":
    with st.expander("👥 Gerenciar e Cadastrar Usuários (Menu GADFISCAL)", expanded=True):
        if not pode_gerenciar_usuarios:
            st.warning("Apenas perfil MASTER pode cadastrar usuários.")
            render_guia_permissoes()
        else:
            with st.form("form_topo_usuario", clear_on_submit=True):
                c1, c2, c3 = st.columns([2, 2, 1])
                with c1:
                    u_top = st.text_input("Novo usuário", key="u_top")
                with c2:
                    s_top = st.text_input("Senha inicial", type="password", key="s_top")
                with c3:
                    p_top = st.selectbox("Perfil", ["OPERADOR", "AUDITOR", "MASTER"], key="p_top")
                env_top = st.form_submit_button("Salvar usuário", type="primary")

            render_guia_permissoes(p_top)

            if env_top:
                _registrar_atividade_sessao()
                if not u_top.strip() or not s_top.strip():
                    st.error("Informe usuário e senha.")
                else:
                    try:
                        salvar_usuario_supabase(u_top, s_top, p_top)
                        st.cache_data.clear()
                        st.session_state.tick_dados += 1
                        st.success(f"Usuário '{u_top.strip()}' salvo com sucesso.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Erro ao salvar usuário: {exc}")

        if not usuarios_df.empty:
            st.dataframe(usuarios_df, width="stretch", hide_index=True)

    with st.expander("📐 Tabelas Fiscais de Referência (NCM x CEST e Alíquotas por UF)", expanded=False):
        if not pode_gerenciar_usuarios:
            st.warning("Apenas perfil MASTER pode alterar as tabelas de referência NCM/CEST e alíquotas por UF.")
        else:
            tab_ncm_cest, tab_uf_aliq = st.tabs(["NCM x CEST", "Alíquotas por UF"])
            with tab_ncm_cest:
                with st.form("form_ncm_cest", clear_on_submit=True):
                    fc1, fc2, fc3 = st.columns([1.5, 1.5, 3])
                    with fc1:
                        ncm_in = st.text_input("NCM (8 dígitos)", placeholder="Ex.: 23099010")
                    with fc2:
                        cest_in = st.text_input("CEST (7 dígitos)", placeholder="Ex.: 2200100")
                    with fc3:
                        anexo_in = st.text_input("Anexo / Observação", placeholder="Ex.: Anexo XXII - Rações")
                    desc_in = st.text_input("Descrição do item de referência")
                    btn_ncm_cest = st.form_submit_button("Salvar vínculo NCM x CEST", type="primary")
                if btn_ncm_cest:
                    _registrar_atividade_sessao()
                    try:
                        salvar_vinculo_ncm_cest(ncm_in, cest_in, anexo_in, desc_in)
                        st.success("Vínculo NCM x CEST salvo com sucesso.")
                    except Exception as exc:
                        st.error(f"Erro ao salvar NCM x CEST: {exc}")

                mapa_atual = carregar_mapa_ncm_cest_banco()
                linhas_ncm_cest = [
                    {"NCM": k, "CEST": c}
                    for k, set_c in sorted(mapa_atual.items())
                    for c in sorted(set_c)
                ]
                if linhas_ncm_cest:
                    st.dataframe(pd.DataFrame(linhas_ncm_cest), width="stretch", hide_index=True)
                else:
                    st.info("Nenhum vínculo NCM x CEST cadastrado ainda.")

            with tab_uf_aliq:
                mapa_uf_atual = carregar_aliquotas_uf_banco()
                with st.form("form_aliquota_uf"):
                    fu1, fu2, fu3 = st.columns([1.2, 1.5, 1.5])
                    with fu1:
                        uf_sel = st.selectbox("UF", sorted(list(UFS_BRASIL)))
                    ref_uf_sel = mapa_uf_atual.get(uf_sel, {"interna": Decimal("18.00"), "fcp": Decimal("0.00")})
                    with fu2:
                        aliq_int_in = st.number_input(
                            "Alíquota Interna (%)",
                            min_value=0.0,
                            max_value=40.0,
                            value=float(ref_uf_sel["interna"]),
                            step=0.5,
                        )
                    with fu3:
                        aliq_fcp_in = st.number_input(
                            "Adicional FCP / FECP (%)",
                            min_value=0.0,
                            max_value=10.0,
                            value=float(ref_uf_sel["fcp"]),
                            step=0.5,
                        )
                    btn_uf_aliq = st.form_submit_button("Atualizar alíquota da UF", type="primary")
                if btn_uf_aliq:
                    _registrar_atividade_sessao()
                    try:
                        salvar_aliquota_uf(uf_sel, Decimal(str(aliq_int_in)), Decimal(str(aliq_fcp_in)))
                        st.success(f"Alíquota da UF {uf_sel} atualizada.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Erro ao atualizar UF: {exc}")

                df_uf_ref = pd.DataFrame(
                    [
                        {
                            "UF": u,
                            "Alíquota Interna (%)": _float_seguro(_r2(v["interna"])),
                            "FCP / FECP (%)": _float_seguro(_r2(v["fcp"])),
                        }
                        for u, v in sorted(mapa_uf_atual.items())
                    ]
                )
                st.dataframe(df_uf_ref, width="stretch", hide_index=True)

col_banner, col_acoes = st.columns([8, 4], gap="medium")

with col_banner:
    st.markdown(
        f"""
        <div class="hero-banner">
            <div class="hero-badges">
                <span class="badge-azul">REFORMA TRIBUTÁRIA • IBS / CBS</span>
                <span class="badge-master">USUÁRIO {perfil_atual or 'MASTER'}</span>
                <span class="badge-azul">NCM • CEST • ALÍQUOTAS UF • CFOP x CST</span>
            </div>
            <h1 class="hero-titulo">Auditoria Fiscal NF-e</h1>
            <p class="hero-meta">
                Usuário: <strong>{st.session_state.usuario_logado}</strong> • Máquina: <strong>{ctx_sessao['nome_maquina']}</strong> • IP: <strong>{ctx_sessao['ip_cliente']}</strong> • Sessão: <strong>{int(st.session_state.limite_inatividade_seg // 60)} min</strong> • Última atualização: <strong>{st.session_state.ultima_atualizacao}</strong>
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

with col_acoes:
    if st.button("🔄 Atualizar dados", type="primary", key="btn_atualizar_topo"):
        _registrar_atividade_sessao()
        st.cache_data.clear()
        st.session_state.tick_dados += 1
        st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
        st.rerun()

    excel_bytes = gerar_excel_gadfiscal(
        docs_df,
        itens_df,
        auditoria_sys_df if pode_auditoria_sistema else None,
    )
    st.download_button(
        label="📊 Exportar planilha (.xlsx)",
        data=excel_bytes,
        file_name=f"gadfiscal_auditoria_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="btn_exportar_topo",
        width="stretch",
        on_click=_registrar_atividade_sessao,
    )

    if st.button("🚪 Sair do sistema", key="btn_sair_topo"):
        _saida_limpa_manual()
        st.rerun()

if opcao_menu == "Auditoria do Sistema":
    st.markdown("### 🛡️ Auditoria do Sistema — Rastreabilidade Forense Imutável (Antes / Depois)")
    st.caption(
        "Registros somente-inserção (INSERT) com bloqueio de UPDATE/DELETE no banco e snapshot JSON completo de alterações/exclusões."
    )
    if not pode_auditoria_sistema:
        st.error(
            f"Acesso negado: o perfil **{perfil_atual}** não tem permissão para acessar a Auditoria do Sistema. "
            "Apenas o usuário **MASTER** pode visualizar e auditar as manipulações do sistema."
        )
    elif not auditoria_sys_df.empty:
        c_aud1, c_aud2 = st.columns([1, 1], gap="medium")
        acoes_disp = sorted(
            [str(a).strip() for a in auditoria_sys_df["acao"].dropna().unique() if str(a).strip()]
        )
        with c_aud1:
            acoes_sel = st.multiselect(
                "Filtrar por ação no sistema",
                options=acoes_disp,
                placeholder="Ex.: IMPORTAR_XML, REIMPORTAR_XML, EXCLUIR_NOTA...",
                key="aud_acao_sel",
                on_change=_registrar_atividade_sessao,
            )
        with c_aud2:
            busca_aud = st.text_input(
                "Buscar por usuário, NF-e, chave, IP, SHA256 ou máquina",
                placeholder="Ex.: master, 299050, 192.168..., DESKTOP...",
                key="aud_busca_txt",
                on_change=_registrar_atividade_sessao,
            ).strip().lower()

        df_aud_filt = auditoria_sys_df.copy()
        if acoes_sel and "acao" in df_aud_filt.columns:
            df_aud_filt = df_aud_filt[df_aud_filt["acao"].astype(str).isin(acoes_sel)]
        if busca_aud:
            masc_aud = pd.Series(False, index=df_aud_filt.index)
            for col_a in df_aud_filt.columns:
                masc_aud = masc_aud | df_aud_filt[col_a].astype(str).str.lower().str.contains(busca_aud, na=False)
            df_aud_filt = df_aud_filt[masc_aud]

        cols_aud = [
            c for c in [
                "id", "registrado_em", "usuario", "perfil", "acao",
                "numero_nf", "chave_nfe", "ip_cliente", "nome_maquina",
                "sistema_operacional", "navegador", "detalhes",
                "antes_json", "depois_json",
            ] if c in df_aud_filt.columns
        ]
        st.dataframe(df_aud_filt[cols_aud], width="stretch", hide_index=True)

        if not df_aud_filt.empty:
            st.markdown("#### 🔍 Inspetor de Snapshot Forense (Antes / Depois por Evento)")
            opcoes_ev = {}
            for _, ev in df_aud_filt.iterrows():
                ev_id = ev.get("id")
                rot = (
                    f"#{ev_id} • {ev.get('registrado_em')} • {ev.get('acao')} • "
                    f"NF {ev.get('numero_nf') or 'N/A'} • Usuário: {ev.get('usuario')}"
                )
                opcoes_ev[rot] = ev
            ev_sel_rot = st.selectbox(
                "Selecione um evento para inspecionar o diff e os JSONs antes/depois",
                options=list(opcoes_ev.keys()),
                key="sb_inspetor_forense",
                on_change=_registrar_atividade_sessao,
            )
            ev_row = opcoes_ev[ev_sel_rot]
            antes_raw = ev_row.get("antes_json")
            depois_raw = ev_row.get("depois_json")

            if isinstance(depois_raw, dict) and "diff_forense" in depois_raw:
                st.markdown("**Resumo do Diff Item a Item (Reimportação):**")
                st.json(depois_raw["diff_forense"])

            c_snap1, c_snap2 = st.columns(2, gap="medium")
            with c_snap1:
                st.markdown("**Antes (`antes_json`):**")
                st.json(antes_raw if antes_raw is not None else {})
            with c_snap2:
                st.markdown("**Depois (`depois_json`):**")
                st.json(depois_raw if depois_raw is not None else {})
    else:
        st.info("Nenhum registro de manipulação encontrado na auditoria do sistema ainda.")
    st.stop()

total_docs = len(docs_df) if not docs_df.empty else 0
total_itens = len(itens_df) if not itens_df.empty else 0

if not docs_df.empty and "valor_nf" in docs_df.columns:
    valor_nf_total = sum((_r2(x) for x in docs_df["valor_nf"]), Decimal("0.00"))
else:
    valor_nf_total = Decimal("0.00")

if not itens_df.empty and ("ibs_calculado" in itens_df.columns or "cbs_calculado" in itens_df.columns):
    ibs_soma = sum((_r2(x) for x in itens_df.get("ibs_calculado", [])), Decimal("0.00"))
    cbs_soma = sum((_r2(x) for x in itens_df.get("cbs_calculado", [])), Decimal("0.00"))
    total_ibscbs_val = _r2(ibs_soma + cbs_soma)
else:
    ibs_soma = Decimal("0.00")
    cbs_soma = Decimal("0.00")
    total_ibscbs_val = Decimal("0.00")

if not docs_df.empty and "divergencia_real" in docs_df.columns:
    qtd_div_reais = int(docs_df["divergencia_real"].fillna(False).astype(bool).sum())
else:
    qtd_div_reais = 0

if not itens_df.empty and "divergente" in itens_df.columns:
    qtd_itens_div_total = int(itens_df["divergente"].fillna(False).astype(bool).sum())
else:
    qtd_itens_div_total = 0

div_kpi_texto = (
    f"{qtd_div_reais:,} ({qtd_itens_div_total:,} it.)".replace(",", ".")
    if qtd_itens_div_total > 0
    else f"{qtd_div_reais:,}".replace(",", ".")
)

tem_divergencia_alerta = (qtd_div_reais > 0) or (qtd_itens_div_total > 0)
classe_card_div = "kpi-card kpi-card-div-alerta" if tem_divergencia_alerta else "kpi-card"
classe_val_div = "kpi-value kpi-val-div-alerta" if tem_divergencia_alerta else "kpi-value"

kpis = [
    (
        "📄 Documentos",
        f"{total_docs:,}".replace(",", "."),
        "kpi-card kpi-card-docs",
        "kpi-value kpi-val-docs",
    ),
    (
        "📦 Itens",
        f"{total_itens:,}".replace(",", "."),
        "kpi-card kpi-card-itens",
        "kpi-value kpi-val-itens",
    ),
    (
        "💰 Valor NF",
        formatar_moeda(valor_nf_total),
        "kpi-card kpi-card-valor",
        "kpi-value kpi-val-valor",
    ),
    (
        "🧾 IBS + CBS Calc.",
        formatar_moeda(total_ibscbs_val),
        "kpi-card kpi-card-ibs",
        "kpi-value kpi-val-ibs",
    ),
    (
        "⚠️ Divergências Reais",
        div_kpi_texto,
        classe_card_div,
        classe_val_div,
    ),
]

kpi_cols = st.columns(5, gap="small")
for col, (rotulo, valor_str, card_cls, val_cls) in zip(kpi_cols, kpis):
    with col:
        st.markdown(
            f"""
            <div class="{card_cls}">
                <div class="kpi-label">{rotulo}</div>
                <div class="{val_cls}">{valor_str}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

st.markdown("<br>", unsafe_allow_html=True)

aba_div, aba_itens, aba_uf, aba_regras, aba_importar, aba_excluir = st.tabs(
    [
        "⚠️ Divergências Reais",
        "🧾 Itens (PIS/COFINS/IBS/CBS)",
        "🗺️ Totais por UF",
        "📌 Regras e Exportação",
        "📂 Importar XMLs",
        "🗑️ Excluir Importados",
    ]
)


def render_filtros_e_tabela(df_base: pd.DataFrame, titulo: str, prefixo: str):
    st.markdown(f"### {titulo}")
    c_uf, c_busca = st.columns([1, 1], gap="medium")

    ufs_disponiveis = []
    if not df_base.empty and "uf" in df_base.columns:
        ufs_disponiveis = sorted(
            [str(u).strip() for u in df_base["uf"].dropna().unique() if str(u).strip()]
        )

    with c_uf:
        ufs_sel = st.multiselect(
            "Filtrar por UF",
            options=ufs_disponiveis,
            placeholder="Escolha uma ou mais UFs...",
            key=f"{prefixo}_uf",
            on_change=_registrar_atividade_sessao,
        )

    with c_busca:
        termo = st.text_input(
            "Buscar por documento, item, NCM, CEST, CFOP, CST ou produto",
            placeholder="Ex.: 5101, CST 01, 23099010, 2200100 ou descrição...",
            key=f"{prefixo}_busca",
            on_change=_registrar_atividade_sessao,
        ).strip().lower()

    df_filtrado = df_base.copy() if not df_base.empty else pd.DataFrame()
    if not df_filtrado.empty:
        if ufs_sel and "uf" in df_filtrado.columns:
            df_filtrado = df_filtrado[df_filtrado["uf"].astype(str).isin(ufs_sel)]
        if termo:
            mascara = pd.Series(False, index=df_filtrado.index)
            for col_name in df_filtrado.columns:
                mascara = mascara | df_filtrado[col_name].astype(str).str.lower().str.contains(termo, na=False)
            df_filtrado = df_filtrado[mascara]

    if df_filtrado.empty:
        st.info("Nenhum registro encontrado para os critérios selecionados.")
    else:
        st.dataframe(df_filtrado, width="stretch", hide_index=True)


with aba_div:
    df_div = (
        docs_df[docs_df["divergencia_real"].fillna(False).astype(bool)].copy()
        if (not docs_df.empty and "divergencia_real" in docs_df.columns)
        else pd.DataFrame()
    )

    if not df_div.empty:
        campos_div = df_div.get("motivo_divergencia", pd.Series("", index=df_div.index)).apply(
            separar_motivos_em_campos
        )
        campos_div_df = pd.DataFrame(list(campos_div), index=df_div.index)
        df_div = pd.concat([df_div, campos_div_df], axis=1)

    render_filtros_e_tabela(df_div, "Divergências Reais (Documentos)", "div")

    st.markdown("### 🔎 Motivos de Divergência por Campo")
    df_itens_div = (
        itens_df[itens_df["divergente"].fillna(False).astype(bool)].copy()
        if (not itens_df.empty and "divergente" in itens_df.columns)
        else pd.DataFrame()
    )

    if not df_itens_div.empty:
        campos_itens = df_itens_div.get("motivo", pd.Series("", index=df_itens_div.index)).apply(
            separar_motivos_em_campos
        )
        campos_itens_df = pd.DataFrame(list(campos_itens), index=df_itens_div.index)
        df_itens_div = pd.concat([df_itens_div, campos_itens_df], axis=1)

        txt_cst = " / ".join(sorted(set([x for x in df_itens_div["motivo_cst"] if x])))
        txt_ncm = " / ".join(sorted(set([x for x in df_itens_div["motivo_ncm"] if x])))
        txt_pis = " / ".join(sorted(set([x for x in df_itens_div["motivo_pis"] if x])))
        txt_cof = " / ".join(sorted(set([x for x in df_itens_div["motivo_cofins"] if x])))
        txt_ibs = " / ".join(sorted(set([x for x in df_itens_div["motivo_ibscbs"] if x])))

        m_cst, m_ncm, m_pis, m_cof, m_ibs = st.columns(5, gap="small")
        with m_cst:
            _render_card_motivo_campo("CAMPO CST / CFOP", txt_cst, "Sem divergência de CST/CFOP")
        with m_ncm:
            _render_card_motivo_campo("NCM / CEST / UF", txt_ncm, "Sem divergência de NCM/CEST/UF")
        with m_pis:
            _render_card_motivo_campo("CAMPO PIS", txt_pis, "Sem divergência de PIS")
        with m_cof:
            _render_card_motivo_campo("CAMPO COFINS", txt_cof, "Sem divergência de COFINS")
        with m_ibs:
            _render_card_motivo_campo("IBS / CBS / TOTAIS", txt_ibs, "Sem divergência de IBS/CBS/Totais")

        cols_motivos_sep = [
            c for c in [
                "numero_nf", "uf", "n_item", "ncm", "cest", "cfop", "descricao",
                "cst_pis", "cst_cofins",
                "motivo_cst", "motivo_ncm", "motivo_pis", "motivo_cofins", "motivo_ibscbs",
            ] if c in df_itens_div.columns
        ]
        st.dataframe(df_itens_div[cols_motivos_sep], width="stretch", hide_index=True)
    else:
        st.info("Nenhum motivo de divergência registrado nos itens.")

    st.markdown("### Itens com Divergência Detalhada (PIS / COFINS / IBS / CBS / NCM / CEST / UF)")
    if not df_itens_div.empty:
        cols_prioritarias = [
            c for c in [
                "numero_nf", "uf", "n_item", "ncm", "cest", "cfop", "descricao",
                "valor_item", "aliq_icms", "aliq_fcp",
                "cst_pis", "aliq_pis", "valor_pis",
                "cst_cofins", "aliq_cofins", "valor_cofins",
                "ibs_uf_calculado", "ibs_mun_calculado", "ibs_calculado", "cbs_calculado",
                "motivo_cst", "motivo_ncm", "motivo_pis", "motivo_cofins", "motivo_ibscbs",
            ] if c in df_itens_div.columns
        ]
        st.dataframe(df_itens_div[cols_prioritarias], width="stretch", hide_index=True)
    else:
        st.info("Nenhum item divergente encontrado.")

with aba_itens:
    if not itens_df.empty:
        df_itens_exib = itens_df.copy()
        df_itens_exib["ibs_plus_cbs_item"] = [
            _float_seguro(_r2(_d(a) + _d(b)))
            for a, b in zip(
                df_itens_exib.get("ibs_calculado", [0] * len(df_itens_exib)),
                df_itens_exib.get("cbs_calculado", [0] * len(df_itens_exib)),
            )
        ]

        agrup_nfe = (
            df_itens_exib.groupby("chave_nfe", dropna=False)
            .agg(
                qtd_itens_nfe=("n_item", "count"),
                ibs_uf_nota=("ibs_uf_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_mun_nota=("ibs_mun_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_total_nota=("ibs_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                cbs_total_nota=("cbs_calculado", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
            )
            .reset_index()
        )
        agrup_nfe["ibs_plus_cbs_nota"] = [
            _float_seguro(_r2(_d(a) + _d(b)))
            for a, b in zip(agrup_nfe["ibs_total_nota"], agrup_nfe["cbs_total_nota"])
        ]

        df_itens_exib = df_itens_exib.merge(agrup_nfe, on="chave_nfe", how="left")

        ordem_cols = [
            c for c in [
                "numero_nf", "uf", "n_item", "ncm", "cest", "cfop", "descricao", "valor_item",
                "aliq_icms", "aliq_fcp",
                "cst_pis", "aliq_pis", "valor_pis",
                "cst_cofins", "aliq_cofins", "valor_cofins",
                "ibs_uf_calculado", "ibs_mun_calculado", "ibs_calculado", "cbs_calculado", "ibs_plus_cbs_item",
                "qtd_itens_nfe", "ibs_uf_nota", "ibs_mun_nota", "ibs_total_nota", "cbs_total_nota", "ibs_plus_cbs_nota",
                "divergente", "motivo", "chave_nfe",
            ] if c in df_itens_exib.columns
        ]
        df_itens_exib = df_itens_exib[ordem_cols]
    else:
        df_itens_exib = pd.DataFrame()
        agrup_nfe = pd.DataFrame()

    render_filtros_e_tabela(
        df_itens_exib,
        "Itens Importados — NCM/CEST, Alíquotas UF, CFOP, PIS/COFINS e Cálculo IBS/CBS",
        "itens_det",
    )

    st.markdown("### 🧾 Resumo de IBS e CBS Consolidado por NF-e (Soma dos Itens da Mesma Nota)")
    if not df_itens_exib.empty and not agrup_nfe.empty:
        resumo_nfe_exib = (
            df_itens_exib[["chave_nfe", "numero_nf", "uf"]]
            .drop_duplicates(subset=["chave_nfe"])
            .merge(agrup_nfe, on="chave_nfe", how="inner")
        )
        st.dataframe(resumo_nfe_exib, width="stretch", hide_index=True)
    else:
        st.info("Nenhum item importado para consolidar por NF-e.")

with aba_uf:
    st.markdown("### Totais por UF")
    if not docs_df.empty and "uf" in docs_df.columns:
        resumo_uf = (
            docs_df.assign(
                valor_nf_num=docs_df["valor_nf"].apply(lambda x: _float_seguro(_r2(x))),
                ibs_uf_num=docs_df.get("ibs_uf_total", 0).apply(lambda x: _float_seguro(_r2(x))),
                ibs_mun_num=docs_df.get("ibs_mun_total", 0).apply(lambda x: _float_seguro(_r2(x))),
                ibs_num=docs_df.get("ibs_total", 0).apply(lambda x: _float_seguro(_r2(x))),
                cbs_num=docs_df.get("cbs_total", 0).apply(lambda x: _float_seguro(_r2(x))),
            )
            .groupby("uf", dropna=False)
            .agg(
                documentos=("id", "count"),
                valor_nf=("valor_nf_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_uf_total=("ibs_uf_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_mun_total=("ibs_mun_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                ibs_total=("ibs_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                cbs_total=("cbs_num", lambda s: _float_seguro(sum((_r2(x) for x in s), Decimal("0.00")))),
                divergencias=("divergencia_real", lambda s: int(s.fillna(False).astype(bool).sum())),
            )
            .reset_index()
        )
        st.dataframe(resumo_uf, width="stretch", hide_index=True)
    else:
        st.info("Nenhum registro encontrado para os critérios selecionados.")

with aba_regras:
    st.markdown("### Regras e Exportação")
    st.markdown(
        f"""
        * **Regras NCM, CEST e Alíquota por UF:** Valida NCM de 8 dígitos, CEST de 7 dígitos (vínculo `NCM x CEST` cadastrável e obrigatoriedade em operações com indicativo de ICMS-ST) e alíquota de ICMS / FCP por UF (interna vs. interestadual 4% / 7% / 12% conforme `orig`, `UF` emitente e `UF` destinatária).
        * **IBS / CBS Calculado:** Soma atual de **IBS ({formatar_moeda(ibs_soma)})** + **CBS ({formatar_moeda(cbs_soma)})** = **{formatar_moeda(total_ibscbs_val)}**.
        * **Precisão Decimal (`ROUND_HALF_UP`):** Todos os cálculos de tributos, bases e conferência de totais usam aritmética decimal exata em vez de `float` binário.
        * **Leitura Detalhada IBS/CBS:** Separa `vIBSUF`/`pIBSUF`, `vIBSMun`/`pIBSMun`, `vIBS`/`pIBS` e `vCBS`/`pCBS`, respeitando `vBC` própria quando informada no XML e cenários isentos/diferidos/sem cobrança.
        * **Conferência de Totais e Diferenças:** Compara `<total>` (`vProd`, `vDesc`, `vFrete`, `vSeg`, `vOutro`, `vPIS`, `vCOFINS`, `vIBSUF`, `vIBSMun`, `vIBS`, `vCBS`) contra a soma dos itens exibindo a diferença exata em centavos.
        * **Integridade, Permissões e Auditoria:** `xml_sha256`, `versao_importacao`, senhas PBKDF2-HMAC-SHA256, perfis (`MASTER`, `AUDITOR`, `OPERADOR`), auditoria imutável com diff JSON e timeout por inatividade (**{int(st.session_state.limite_inatividade_seg // 60)} min**).
        """
    )
    st.download_button(
        label="📊 Baixar planilha completa (.xlsx)",
        data=gerar_excel_gadfiscal(
            docs_df,
            itens_df,
            auditoria_sys_df if pode_auditoria_sistema else None,
        ),
        file_name=f"gadfiscal_completo_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="btn_exportar_aba",
        on_click=_registrar_atividade_sessao,
    )

with aba_importar:
    st.markdown("### Importar XMLs")
    regime_sel = st.selectbox(
        "Regime Tributário de Referência",
        options=list(REGIMES_TRIBUTARIOS.keys()),
        key="sb_regime_importacao",
        on_change=_ao_mudar_regime_importacao,
    )
    if "num_ref_pis" not in st.session_state:
        st.session_state["num_ref_pis"] = float(REGIMES_TRIBUTARIOS[regime_sel]["pis"])
    if "num_ref_cofins" not in st.session_state:
        st.session_state["num_ref_cofins"] = float(REGIMES_TRIBUTARIOS[regime_sel]["cofins"])

    if not pode_ajustar_aliquotas:
        st.caption(
            f"Perfil **{perfil_atual}**: alíquotas de referência bloqueadas para edição manual (apenas `MASTER` e `AUDITOR` podem alterar)."
        )
    p_ibs, p_cbs, p_pis, p_cof = st.columns(4)
    with p_ibs:
        aliq_ibs_inp = st.number_input(
            "Alíquota IBS (%)",
            min_value=0.0,
            max_value=50.0,
            value=0.10,
            step=0.05,
            disabled=not pode_ajustar_aliquotas,
            on_change=_registrar_atividade_sessao,
        )
    with p_cbs:
        aliq_cbs_inp = st.number_input(
            "Alíquota CBS (%)",
            min_value=0.0,
            max_value=50.0,
            value=0.90,
            step=0.05,
            disabled=not pode_ajustar_aliquotas,
            on_change=_registrar_atividade_sessao,
        )
    with p_pis:
        aliq_pis_inp = st.number_input(
            "Ref. PIS (%)",
            min_value=0.0,
            max_value=20.0,
            key="num_ref_pis",
            step=0.05,
            disabled=not pode_ajustar_aliquotas,
            on_change=_registrar_atividade_sessao,
        )
    with p_cof:
        aliq_cof_inp = st.number_input(
            "Ref. COFINS (%)",
            min_value=0.0,
            max_value=30.0,
            key="num_ref_cofins",
            step=0.05,
            disabled=not pode_ajustar_aliquotas,
            on_change=_registrar_atividade_sessao,
        )

    arquivos = st.file_uploader(
        "Selecione um ou mais arquivos XML de NF-e",
        type=["xml"],
        accept_multiple_files=True,
        on_change=_registrar_atividade_sessao,
    )
    if arquivos and st.button("Processar e salvar XMLs no Supabase", type="primary"):
        _registrar_atividade_sessao()
        pis_padrao_regime = float(REGIMES_TRIBUTARIOS.get(regime_sel, {}).get("pis", Decimal("1.65")))
        cof_padrao_regime = float(REGIMES_TRIBUTARIOS.get(regime_sel, {}).get("cofins", Decimal("7.60")))
        try:
            n_docs, n_itens = importar_xmls_para_supabase(
                arquivos,
                aliq_ibs_pct=float(aliq_ibs_inp if pode_ajustar_aliquotas else 0.10),
                aliq_cbs_pct=float(aliq_cbs_inp if pode_ajustar_aliquotas else 0.90),
                aliq_pis_ref_pct=float(aliq_pis_inp if pode_ajustar_aliquotas else pis_padrao_regime),
                aliq_cofins_ref_pct=float(aliq_cof_inp if pode_ajustar_aliquotas else cof_padrao_regime),
                regime_tributario=regime_sel,
            )
            st.cache_data.clear()
            st.session_state.tick_dados += 1
            st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
            st.success(f"Importação concluída: {n_docs} documento(s) e {n_itens} item(ns) salvos.")
            st.rerun()
        except Exception as exc:
            st.error(f"Erro ao importar XMLs: {exc}")

with aba_excluir:
    st.markdown("### Excluir Notas Importadas e Limpar Itens Vinculados")
    if not (pode_excluir_notas or pode_limpar_base):
        st.warning(
            f"Perfil **{perfil_atual}** não possui permissão para excluir notas ou limpar a base. "
            "Apenas perfil **MASTER** pode executar exclusões."
        )

    if docs_df.empty:
        st.info("Não há documentos importados no momento.")
    else:
        opcoes_docs = {}
        for _, row in docs_df.iterrows():
            chave = str(row.get("chave_nfe", "") or "")
            num_nf = str(row.get("numero_nf", "") or "S/N")
            emit = str(row.get("emitente", "") or "")
            val_fmt = formatar_moeda(row.get("valor_nf", 0))
            rotulo = f"NF {num_nf} • {emit} • {val_fmt} • Chave: {chave}"
            opcoes_docs[rotulo] = chave

        selecionados_rotulos = st.multiselect(
            "Selecione uma ou mais notas para excluir (os itens dessas notas também serão removidos)",
            options=list(opcoes_docs.keys()),
            key="ms_excluir_notas",
            disabled=not pode_excluir_notas,
            on_change=_registrar_atividade_sessao,
        )

        col_exc1, col_exc2 = st.columns([2, 2], gap="medium")
        with col_exc1:
            if st.button(
                "🗑️ Excluir notas selecionadas e seus itens",
                type="primary",
                disabled=(not pode_excluir_notas) or (not selecionados_rotulos),
            ):
                _registrar_atividade_sessao()
                chaves_alvo = [opcoes_docs[r] for r in selecionados_rotulos]
                try:
                    d_rem, i_rem = excluir_documentos_e_itens(chaves_alvo)
                    st.cache_data.clear()
                    st.session_state.tick_dados += 1
                    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
                    st.success(f"Excluídos {d_rem} documento(s) e {i_rem} item(ns) vinculados.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Erro ao excluir notas: {exc}")

        with col_exc2:
            confirmar_limpar_tudo = st.checkbox(
                "Confirmar limpeza total de todos os documentos e itens importados",
                key="chk_limpar_tudo",
                disabled=not pode_limpar_base,
                on_change=_registrar_atividade_sessao,
            )
            if st.button(
                "🧹 Limpar toda a base importada",
                disabled=(not pode_limpar_base) or (not confirmar_limpar_tudo),
            ):
                _registrar_atividade_sessao()
                try:
                    d_rem, i_rem = limpar_toda_base_importada()
                    st.cache_data.clear()
                    st.session_state.tick_dados += 1
                    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
                    st.success(f"Base limpa: {d_rem} documento(s) e {i_rem} item(ns) removidos.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Erro ao limpar base: {exc}")

        st.dataframe(docs_df, width="stretch", hide_index=True)
