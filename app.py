from datetime import datetime
import hashlib
import hmac
import io
import json
import os
import re
import tarfile
from typing import Any
import xml.etree.ElementTree as ET
import zipfile
import pandas as pd
import psycopg
import streamlit as st

st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal NF-e (IBS/CBS)",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 4.2rem;
            padding-bottom: 2.4rem;
        }
        .gadfiscal-logo-box {
            display: inline-flex;
            align-items: center;
            gap: 10px;
            background: linear-gradient(135deg, #0f172a 0%, #1d4ed8 60%, #0284c7 100%);
            color: #ffffff;
            border: 1.5px solid #38bdf8;
            border-radius: 12px;
            padding: 8px 16px;
            box-shadow: 0 6px 18px rgba(2, 132, 199, 0.25);
            margin-top: 4px;
            margin-bottom: 8px;
        }
        .gadfiscal-logo-mark {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 28px;
            height: 28px;
            border-radius: 8px;
            background: rgba(255, 255, 255, 0.16);
            font-weight: 900;
            font-size: 0.95rem;
            color: #7dd3fc;
        }
        .gadfiscal-logo-text {
            font-weight: 800;
            font-size: 1rem;
            letter-spacing: 0.08em;
            color: #ffffff;
        }
        .brand-tagline {
            font-size: 0.84rem;
            color: #475569;
            font-weight: 600;
            margin-top: 8px;
        }
        .hero-banner {
            background: linear-gradient(120deg, rgba(15, 23, 42, 0.94) 0%, rgba(30, 58, 138, 0.92) 55%, rgba(14, 116, 144, 0.88) 100%);
            border: 1px solid rgba(148, 163, 184, 0.25);
            border-radius: 16px;
            padding: 20px 24px;
            color: #f8fafc;
            box-shadow: 0 10px 25px -5px rgba(15, 23, 42, 0.25);
            margin-bottom: 14px;
        }
        .hero-badge {
            display: inline-block;
            background: rgba(56, 189, 248, 0.18);
            border: 1px solid rgba(125, 211, 252, 0.45);
            color: #e0f2fe;
            font-size: 0.78rem;
            font-weight: 600;
            letter-spacing: 0.04em;
            padding: 4px 10px;
            border-radius: 999px;
            margin-bottom: 8px;
            margin-right: 6px;
        }
        .hero-badge-master {
            display: inline-block;
            background: rgba(245, 158, 11, 0.22);
            border: 1px solid rgba(251, 191, 36, 0.65);
            color: #fef3c7;
            font-size: 0.78rem;
            font-weight: 700;
            letter-spacing: 0.04em;
            padding: 4px 10px;
            border-radius: 999px;
            margin-bottom: 8px;
        }
        .hero-title {
            font-size: 1.75rem;
            font-weight: 700;
            line-height: 1.2;
            margin: 0 0 6px 0;
            color: #ffffff;
        }
        .hero-sub {
            font-size: 0.92rem;
            color: #cbd5e1;
            margin: 0;
        }
        .login-card {
            max-width: 460px;
            margin: 1.5rem auto 1rem auto;
            background: linear-gradient(180deg, rgba(15, 23, 42, 0.95) 0%, rgba(30, 41, 59, 0.95) 100%);
            border: 1px solid rgba(148, 163, 184, 0.28);
            border-radius: 16px;
            padding: 26px 28px;
            color: #f8fafc;
            box-shadow: 0 14px 32px rgba(2, 6, 23, 0.35);
        }
        [data-testid="stMetric"] {
            background: linear-gradient(180deg, rgba(255, 255, 255, 0.04) 0%, rgba(128, 128, 128, 0.05) 100%);
            border: 1px solid rgba(148, 163, 184, 0.22);
            border-top: 4px solid #38bdf8;
            border-radius: 12px;
            padding: 14px 16px;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.06);
            transition: transform 0.15s ease, border-color 0.15s ease;
        }
        [data-testid="stMetric"]:hover {
            transform: translateY(-2px);
            border-color: rgba(56, 189, 248, 0.55);
        }
        [data-testid="stMetricLabel"] {
            font-weight: 600;
            opacity: 0.85;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.45rem;
            font-weight: 700;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
            border-bottom: 1px solid rgba(148, 163, 184, 0.25);
            padding-bottom: 4px;
        }
        .stTabs [data-baseweb="tab"] {
            height: 42px;
            padding: 8px 18px;
            border-radius: 10px 10px 0 0;
            font-weight: 600;
            background-color: rgba(148, 163, 184, 0.08);
            border: 1px solid transparent;
        }
        .stTabs [aria-selected="true"] {
            background-color: rgba(56, 189, 248, 0.16) !important;
            border-color: rgba(56, 189, 248, 0.45) !important;
        }
        .stButton > button, .stDownloadButton > button {
            border-radius: 10px;
            font-weight: 600;
            transition: all 0.15s ease;
        }
        .resumo-faixa {
            background: rgba(56, 189, 248, 0.07);
            border: 1px solid rgba(56, 189, 248, 0.22);
            border-radius: 10px;
            padding: 10px 14px;
            margin: 8px 0 12px 0;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

OPCOES_LINHAS = [10, 20, 30, 40, 50, 60, 70, 80, 90, 100]
EXTENSOES_UPLOAD = ["xml", "zip", "rar", "7z", "tar", "gz", "tgz", "bz2"]


def formatar_moeda_br(valor: float) -> str:
    return f"R$ {float(valor or 0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def formatar_inteiro_br(valor: int | float) -> str:
    return f"{int(valor or 0):,}".replace(",", ".")


def _hash_senha(senha: str, salt: bytes = b"gadfiscal_salt_2026") -> str:
    dk = hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), salt, 120_000)
    return dk.hex()


def _verificar_senha(senha_digitada: str, senha_esperada: str) -> bool:
    if not senha_digitada or not senha_esperada:
        return False
    hash_digitado = _hash_senha(senha_digitada)
    hash_esperado = _hash_senha(senha_esperada)
    return hmac.compare_digest(hash_digitado, hash_esperado)


def validar_senha_usuario(senha: str) -> tuple[bool, str]:
    if not senha:
        return False, "Informe uma senha."
    if len(senha) < 4 or len(senha) > 6:
        return False, "A senha deve ter de 4 a 6 caracteres."
    if not re.search(r"[A-Z]", senha):
        return False, "A senha deve conter ao menos uma letra maiúscula."
    if not re.search(r"[a-z]", senha):
        return False, "A senha deve conter ao menos uma letra minúscula."
    if not re.search(r"[0-9]", senha):
        return False, "A senha deve conter ao menos um número."
    if not re.search(r"[^A-Za-z0-9]", senha):
        return False, "A senha deve conter ao menos um caractere especial."
    return True, "Senha válida."


def _carregar_credenciais_base() -> tuple[str, str, dict[str, str]]:
    master_user = "master"
    master_pass = "M@s1"
    usuarios: dict[str, str] = {}

    if "auth" in st.secrets:
        secao_auth = st.secrets["auth"]
        if "master_user" in secao_auth and str(secao_auth["master_user"]).strip():
            master_user = str(secao_auth["master_user"]).strip()
        if "master_password" in secao_auth and str(secao_auth["master_password"]).strip():
            master_pass = str(secao_auth["master_password"]).strip()
        if "users" in secao_auth:
            for k, v in dict(secao_auth["users"]).items():
                if str(k).strip() and str(v).strip():
                    usuarios[str(k).strip().lower()] = str(v).strip()

    env_master_user = os.environ.get("AUTH_MASTER_USER", "").strip()
    env_master_pass = os.environ.get("AUTH_MASTER_PASSWORD", "").strip()
    env_users_json = os.environ.get("AUTH_USERS_JSON", "").strip()

    if env_master_user:
        master_user = env_master_user
    if env_master_pass:
        master_pass = env_master_pass
    if env_users_json:
        try:
            parsed = json.loads(env_users_json)
            if isinstance(parsed, dict):
                for k, v in parsed.items():
                    if str(k).strip() and str(v).strip():
                        usuarios[str(k).strip().lower()] = str(v).strip()
        except Exception:
            pass

    return master_user, master_pass, usuarios


def _obter_usuarios_ativos() -> tuple[str, str, dict[str, str]]:
    master_user, master_pass, usuarios_base = _carregar_credenciais_base()
    if "usuarios_cadastrados" not in st.session_state:
        st.session_state["usuarios_cadastrados"] = dict(usuarios_base)
    return master_user, master_pass, st.session_state["usuarios_cadastrados"]


def cadastrar_novo_usuario(novo_usuario: str, nova_senha: str, confirmar_senha: str) -> tuple[bool, str]:
    master_user, _, _ = _obter_usuarios_ativos()
    login_limpo = novo_usuario.strip().lower()

    if not login_limpo:
        return False, "Informe um nome de usuário válido."
    if login_limpo == master_user.lower():
        return False, "Este nome pertence ao usuário master."
    if nova_senha != confirmar_senha:
        return False, "A senha e a confirmação de senha não coincidem."

    senha_ok, msg_senha = validar_senha_usuario(nova_senha)
    if not senha_ok:
        return False, msg_senha

    st.session_state["usuarios_cadastrados"][login_limpo] = nova_senha
    return True, f"Usuário
