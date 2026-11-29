codigo_atualizado = '''from datetime import datetime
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

# Referência de alíquotas internas padrão por UF (ex.: 2026) e FCP padrão ilustrativo.
# Em produção, recomenda-se carregar e atualizar via tabela gadfiscal_aliquotas_uf no banco.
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
    "RJ": {"interna": Decimal("22.00"), "fcp": Decimal("2.00")},  # Inclui FECP padrão de 2% quando aplicável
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

    txt = re.sub(r"[^0-9,.\\-+]", "", txt)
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


def normalizar_ncm(ncm: str) -> str:
    return re.sub(r"\\D", "", str(ncm or ""))


def normalizar_cest(cest: str) -> str:
    return re.sub(r"\\D", "", str(cest or ""))


def aliquota_interestadual_esperada(uf_origem: str, uf_destino: str, origem_mercadoria: str = "0") -> Decimal:
    """
    Calcula a alíquota interestadual de ICMS esperada:
    - Origem estrangeira com importação direta ou sem similar nacional (1, 2, 3, 8): 4,00%
    - Sul/Sudeste (exceto ES) -> Norte/Nordeste/Centro-Oeste/ES: 7,00%
    - Demais rotas interestaduais: 12,00%
    """
    uo = (uf_origem or "").upper().strip()
    ud = (uf_destino or "").upper().strip()
    orig = str(origem_mercadoria or "0").strip()

    if not uo or not ud or uo == ud:
        return ALIQUOTAS_UF_PADRAO.get(ud or uo, {}).get("interna", Decimal("18.00"))

    if orig in {"1", "2", "3", "8"}:
        return Decimal("4.00")

    destinos_7 = {"AC", "AL", "AM", "AP", "BA", "CE", "DF", "ES", "GO", "MA", "MS", "MT", "PA", "PB", "PE", "PI", "RN", "RO", "RR", "SE", "TO"}
    if uo in UFS_SUL_SUDESTE_EXCETO_ES and ud in destinos_7:
        return Decimal("7.00")

    return Decimal("12.00")


def validar_regras_fiscais_item(
    item: dict,
    uf_origem: str = "",
    uf_destino: str = "",
    mapa_ncm_cest: dict[str, set[str]] | None = None,
    mapa_aliquotas_uf: dict[str, dict[str, Decimal]] | None = None,
) -> tuple[bool, list[str], dict]:
    """
    Valida regras específicas de NCM, CEST e Alíquotas por UF (inclui checagens de transição IBS/CBS).
    Retorna: (possui_inconsistencia, lista_mensagens, detalhes_calculados)
    """
    inconsistencias: list[str] = []
    aliquotas_ref = mapa_aliquotas_uf or ALIQUOTAS_UF_PADRAO
    ncm_limpo = normalizar_ncm(item.get("ncm", ""))
    cest_limpo = normalizar_cest(item.get("cest", ""))
    cfop_limpo = re.sub(r"\\D", "", str(item.get("cfop", "")))
    cst_icms = re.sub(r"\\D", "", str(item.get("cst_icms", item.get("csosn", ""))))
    orig_merc = str(item.get("origem_mercadoria", "0")).strip()

    uo = (uf_origem or item.get("uf_origem") or "").upper().strip()
    ud = (uf_destino or item.get("uf_destino") or item.get("uf") or "").upper().strip()

    # 1. Validação de NCM (8 dígitos)
    if not re.fullmatch(r"\\d{8}", ncm_limpo):
        inconsistencias.append(f"NCM inválido ou incompleto ('{item.get('ncm', '')}'): esperado 8 dígitos.")

    # 2. Validação de CEST (7 dígitos + vínculo NCM/CEST + operação ST)
    indica_st = cst_icms in {"10", "30", "60", "70", "201", "202", "203", "500"} or cfop_limpo.endswith(("401", "402", "403", "404", "405", "408", "409", "410", "411", "414", "415"))
    if cest_limpo:
        if not re.fullmatch(r"\\d{7}", cest_limpo):
            inconsistencias.append(f"CEST inválido ('{item.get('cest', '')}'): esperado 7 dígitos numéricos.")
        elif mapa_ncm_cest and ncm_limpo in mapa_ncm_cest:
            cests_permitidos = mapa_ncm_cest[ncm_limpo]
            if cests_permitidos and cest_limpo not in cests_permitidos:
                inconsistencias.append(
                    f"CEST {cest_limpo} incompatível com o NCM {ncm_limpo} na tabela de referência."
                )
    elif indica_st:
        inconsistencias.append(
            f"Operação com indicativo de ICMS-ST (CST/CFOP {cst_icms or cfop_limpo}) sem CEST informado."
        )

    # 3. Validação de UF e Alíquota por UF
    aliq_icms_informada = _r4(item.get("aliq_icms", Decimal("0")))
    aliq_fcp_informada = _r4(item.get("aliq_fcp", Decimal("0")))
    uf_alvo = ud if ud in UFS_BRASIL else (uo if uo in UFS_BRASIL else "")

    aliq_esperada = Decimal("0")
    fcp_esperado = Decimal("0")
    tipo_regra_uf = ""

    if ud and ud not in UFS_BRASIL:
        inconsistencias.append(f"UF de destino inválida ('{ud}').")

    if uf_alvo in aliquotas_ref:
        ref_uf = aliquotas_ref[uf_alvo]
        fcp_esperado = _r4(ref_uf.get("fcp", Decimal("0")))
        if uo and ud and uo != ud:
            aliq_esperada = _r4(aliquota_interestadual_esperada(uo, ud, orig_merc))
            tipo_regra_uf = f"Interestadual {uo}->{ud}"
        else:
            aliq_esperada = _r4(ref_uf.get("interna", Decimal("18.00")))
            tipo_regra_uf = f"Interna {uf_alvo}"

        # Confere alíquota de ICMS informada quando houver tributação normal
        cst_isento_ou_st = cst_icms in {"40", "41", "50", "60", "102", "103", "300", "400", "500"}
        if not cst_isento_ou_st and aliq_icms_informada > Decimal("0"):
            if abs(aliq_icms_informada - aliq_esperada) > Decimal("0.01"):
                inconsistencias.append(
                    f"Alíquota ICMS ({aliq_icms_informada}%) diverge da referência {tipo_regra_uf} ({aliq_esperada}%)."
                )

        if aliq_fcp_informada > Decimal("0") and abs(aliq_fcp_informada - fcp_esperado) > Decimal("0.01"):
            inconsistencias.append(
                f"Alíquota FCP/FECP ({aliq_fcp_informada}%) diverge da referência da UF {uf_alvo} ({fcp_esperado}%)."
            )

    # 4. Checagem de transição IBS/CBS (quando tags estiverem presentes)
    tem_ibscbs = bool(item.get("tem_ibscbs"))
    ibs_uf = _r2(item.get("ibs_uf_calculado", Decimal("0")))
    ibs_mun = _r2(item.get("ibs_mun_calculado", Decimal("0")))
    ibs_tot = _r2(item.get("ibs_calculado", Decimal("0")))
    cbs_tot = _r2(item.get("cbs_calculado", Decimal("0")))

    if tem_ibscbs and (ibs_uf + ibs_mun) > Decimal("0") and ibs_tot > Decimal("0"):
        if abs((ibs_uf + ibs_mun) - ibs_tot) > CENT:
            inconsistencias.append(
                f"Divergência na composição do IBS: IBS UF ({ibs_uf}) + IBS Mun ({ibs_mun}) != IBS Total ({ibs_tot})."
            )

    detalhes = {
        "ncm_normalizado": ncm_limpo,
        "cest_normalizado": cest_limpo,
        "uf_origem": uo,
        "uf_destino": ud,
        "tipo_regra_uf": tipo_regra_uf,
        "aliq_icms_esperada": _float_seguro(aliq_esperada),
        "aliq_fcp_esperada": _float_seguro(fcp_esperado),
        "cbs_calculado": _float_seguro(cbs_tot),
        "ibs_calculado": _float_seguro(ibs_tot),
    }
    return len(inconsistencias) > 0, inconsistencias, detalhes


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
                        return v.strip().strip(\'"\').strip("\'")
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
                "alterar alíquotas de referência, excluir notas, limpar base, cadastrar/alterar usuários e exportar .xlsx."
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
                <div style="font-weight:800;color:#0f172a;margin-bottom:0.35rem;">O que o perfil <strong>{info[\'titulo\']}</strong> faz:</div>
                <div class="perm-libera">✅ <strong>LIBERA:</strong> {info[\'libera\']}</div>
                <div class="perm-bloqueia">⛔ <strong>BLOQUEIA:</strong> {info[\'bloqueia\']}</div>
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
                    perfil TEXT NOT NULL DEFAULT \'OPERADOR\',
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
                    motivo_divergencia TEXT DEFAULT \'\',
                    xml_sha256 TEXT DEFAULT \'\',
                    versao_importacao INTEGER DEFAULT 1,
                    importado_por TEXT DEFAULT \'\',
                    maquina_origem TEXT DEFAULT \'\',
                    ip_origem TEXT DEFAULT \'\',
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
                    cest TEXT DEFAULT \'\',
                    cfop TEXT,
                    descricao TEXT,
                    valor_item NUMERIC(14, 2) DEFAULT 0,
                    aliq_icms NUMERIC(10, 4) DEFAULT 0,
                    aliq_fcp NUMERIC(10, 4) DEFAULT 0,
                    cst_pis TEXT DEFAULT \'\',
                    aliq_pis NUMERIC(10, 4) DEFAULT 0,
                    valor_pis NUMERIC(14, 2) DEFAULT 0,
                    cst_cofins TEXT DEFAULT \'\',
                    aliq_cofins NUMERIC(10, 4) DEFAULT 0,
                    valor_cofins NUMERIC(14, 2) DEFAULT 0,
                    tem_ibscbs BOOLEAN DEFAULT FALSE,
                    ibs_uf_calculado NUMERIC(14, 2) DEFAULT 0,
                    ibs_mun_calculado NUMERIC(14, 2) DEFAULT 0,
                    ibs_calculado NUMERIC(14, 2) DEFAULT 0,
                    cbs_calculado NUMERIC(14, 2) DEFAULT 0,
                    divergente BOOLEAN DEFAULT FALSE,
                    motivo TEXT DEFAULT \'\'
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_ncm_cest (
                    id SERIAL PRIMARY KEY,
                    ncm VARCHAR(8) NOT NULL,
                    cest VARCHAR(7) NOT NULL,
                    anexo TEXT DEFAULT \'\',
                    descricao TEXT DEFAULT \'\',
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
                    usuario TEXT DEFAULT \'\',
                    perfil TEXT DEFAULT \'\',
                    acao TEXT NOT NULL,
                    chave_nfe TEXT DEFAULT \'\',
                    numero_nf TEXT DEFAULT \'\',
                    ip_cliente TEXT DEFAULT \'\',
                    nome_maquina TEXT DEFAULT \'\',
                    sistema_operacional TEXT DEFAULT \'\',
                    navegador TEXT DEFAULT \'\',
                    detalhes TEXT DEFAULT \'\',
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
                    ADD COLUMN IF NOT EXISTS xml_sha256 TEXT DEFAULT \'\',
                    ADD COLUMN IF NOT EXISTS versao_importacao INTEGER DEFAULT 1,
                    ADD COLUMN IF NOT EXISTS importado_por TEXT DEFAULT \'\',
                    ADD COLUMN IF NOT EXISTS maquina_origem TEXT DEFAULT \'\',
                    ADD COLUMN IF NOT EXISTS ip_origem TEXT DEFAULT \'\';
                """
            )
            cur.execute(
                """
                ALTER TABLE gadfiscal_itens
                    ADD COLUMN IF NOT EXISTS cest TEXT DEFAULT \'\',
                    ADD COLUMN IF NOT EXISTS aliq_icms NUMERIC(10, 4) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS aliq_fcp NUMERIC(10, 4) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS cst_pis TEXT DEFAULT \'\',
                    ADD COLUMN IF NOT EXISTS aliq_pis NUMERIC(10, 4) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS valor_pis NUMERIC(14, 2) DEFAULT 0,
                    ADD COLUMN IF NOT EXISTS cst_cofins TEXT DEFAULT \'\',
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
                    RAISE EXCEPTION \'Imutabilidade de auditoria: registros em gadfiscal_auditoria_sistema não podem ser alterados ou excluídos (operação: %).\', TG_OP;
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
                    uf_cod = (row.get("uf") or "").upper().strip()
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
                        "ncm": id_.get("ncm") or ia.get("ncm"),
                        "cest": id_.get("cest") or ia.get("cest"),
                        "descricao": id_.get("descricao") or ia.get("descricao"),
                        "alteracoes": diffs,
                    }
                )
        if len(lista_d) > qtd_comum:
            for extra in lista_d[qtd_comum:]:
                itens_adicionados.append(extra)
        elif len(lista_a) > qtd_comum:
            for faltante in lista_a[qtd_comum:]:
                itens_removidos.append(faltante)

    campos_doc = [
        "numero_nf", "uf", "emitente", "data_emissao", "valor_nf",
        "ibs_uf_total", "ibs_mun_total", "ibs_total", "cbs_total",
        "possui_ibscbs", "divergencia_real", "motivo_divergencia", "xml_sha256",
    ]
    alteracoes_doc = {}
    for c in campos_doc:
        if snap_antes.get(c) != snap_depois.get(c):
            alteracoes_doc[c] = {"antes": snap_antes.get(c), "depois": snap_depois.get(c)}

    return {
        "chave_nfe": snap_depois.get("chave_nfe") or snap_antes.get("chave_nfe"),
        "numero_nf": snap_depois.get("numero_nf") or snap_antes.get("numero_nf"),
        "versao_anterior": snap_antes.get("versao_importacao"),
        "versao_nova": snap_depois.get("versao_importacao"),
        "alteracoes_documento": alteracoes_doc,
        "itens_alterados": itens_alterados,
        "itens_adicionados": itens_adicionados,
        "itens_removidos": itens_removidos,
    }
'''

with open("app.py", "w", encoding="utf-8") as f:
    f.write(codigo_atualizado)

print("app.py atualizado com sucesso. Linhas:", len(codigo_atualizado.splitlines()))
