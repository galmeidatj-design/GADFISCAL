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
engine = create_engine(DATABASE_URL, pool_pre_ping=True, future=True)
SessionLocal = sessionmaker(bind=engine, autoflush=False, autocommit=False, expire_on_commit=False)
Base = declarative_base()


def main() -> None:
    st.title("GADFISCAL — Auditoria Fiscal")
    if DB_FALLBACK_AVISO:
        st.warning(DB_FALLBACK_AVISO)


if __name__ == "__main__":
    main()
