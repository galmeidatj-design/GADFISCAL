import hashlib
import hmac
import os
import random
import re
import string
import unicodedata
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any, Callable, Dict, List, Optional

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
    inspect,
    text,
)


def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _norm_nome(val: Any) -> str:
    txt = " ".join(str(val or "").strip().lower().split())
    return "".join(
        ch for ch in unicodedata.normalize("NFD", txt) if unicodedata.category(ch) != "Mn"
    )


def _to_dec(val: Any, default: Decimal = Decimal("0")) -> Decimal:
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


def _q2(val: Any) -> Decimal:
    d = val if isinstance(val, Decimal) else _to_dec(val, Decimal("0.00"))
    if not d.is_finite():
        return Decimal("0.00")
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _fmt_brl(val: Any) -> str:
    d = _q2(_to_dec(val, Decimal("0.00")))
    sinal = "-" if d < 0 else ""
    abs_d = abs(d)
    inteiro, frac = f"{abs_d:.2f}".split(".")
    inteiro_fmt = re.sub(r"\B(?=(\d{3})+(?!\d))", ".", inteiro)
    return f"{sinal}R$ {inteiro_fmt},{frac}"


def _so_digitos(s: Any) -> str:
    return re.sub(r"\D", "", str(s or ""))


def _fmt_doc(doc: Any) -> str:
    d = _so_digitos(doc)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return str(doc or "").strip()


def _esta_em_modo_interno_sessao() -> bool:
    try:
        if str(st.query_params.get("modo", "") or "").strip().lower() == "cliente":
            return False
    except Exception:
        pass
    usuario = st.session_state.get("usuario_logado")
    if not isinstance(usuario, dict):
        return False
    papel = str(usuario.get("papel") or "").strip().upper()
    if papel == "CLIENTE":
        return False
    if str(usuario.get("codigo_passaporte") or "").strip() or bool(usuario.get("acesso_passaporte")):
        return False
    if papel not in {"ADMIN", "GESTOR"}:
        return False
    if "modo_interno" in st.session_state:
        return bool(st.session_state.get("modo_interno"))
    return True


import json
from pathlib import Path

ETAPAS_PASSAPORTE_PRESETS: Dict[str, Dict[str, Any]] = {
    "piloto": {"fase": "piloto", "max_clientes_ativos": 3, "max_xmls_por_lote": 200},
    "parceiro_fundador": {"fase": "parceiro_fundador", "max_clientes_ativos": 15, "max_xmls_por_lote": 1000},
    "padrao": {"fase": "padrao", "max_clientes_ativos": 5, "max_xmls_por_lote": 500},
}


def _caminho_overrides_limites() -> Path:
    return Path(__file__).resolve().with_name("limites_overrides.json")


def _carregar_overrides_passaporte() -> Dict[str, Any]:
    p = _caminho_overrides_limites()
    if not p.exists():
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _obter_etapa_passaporte(doc_cliente: Any, escritorio_id: Any = 1) -> str:
    dados = _carregar_overrides_passaporte()
    doc_d = _so_digitos(doc_cliente)
    por_doc = dados.get("por_doc") if isinstance(dados.get("por_doc"), dict) else {}
    if doc_d and isinstance(por_doc.get(doc_d), dict) and por_doc[doc_d].get("fase"):
        return str(por_doc[doc_d]["fase"])
    esc_entry = dados.get(str(int(escritorio_id or 1)))
    if isinstance(esc_entry, dict) and esc_entry.get("fase"):
        return str(esc_entry["fase"])
    return "piloto"


def _salvar_etapa_passaporte(doc_cliente: Any, escritorio_id: Any, etapa: str) -> None:
    etapa_norm = str(etapa or "piloto").strip().lower()
    preset = ETAPAS_PASSAPORTE_PRESETS.get(etapa_norm, ETAPAS_PASSAPORTE_PRESETS["piloto"])
    p = _caminho_overrides_limites()
    dados = _carregar_overrides_passaporte()
    doc_d = _so_digitos(doc_cliente)
    esc_k = str(int(escritorio_id or 1))

    if doc_d:
        por_doc = dados.setdefault("por_doc", {})
        if not isinstance(por_doc, dict):
            por_doc = {}
            dados["por_doc"] = por_doc
        por_doc[doc_d] = {
            "fase": etapa_norm,
            "max_clientes_ativos": int(preset["max_clientes_ativos"]),
            "max_xmls_por_lote": int(preset["max_xmls_por_lote"]),
            "escritorio_id": int(escritorio_id or 1),
        }

    if esc_k not in dados or not isinstance(dados.get(esc_k), dict):
        dados[esc_k] = {
            "fase": etapa_norm,
            "max_clientes_ativos": int(preset["max_clientes_ativos"]),
            "max_xmls_por_lote": int(preset["max_xmls_por_lote"]),
        }

    tmp_p = p.with_suffix(".json.tmp")
    tmp_p.write_text(json.dumps(dados, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp_p.replace(p)


def _competencia_fatura(f: Any) -> str:
    return str(getattr(f, "competencia", None) or getattr(f, "competencia_cobranca", None) or "")


def _status_pago_fatura(status_raw: Any) -> bool:
    return str(status_raw or "").upper() in {"PAGO", "ISENTO", "QUITADO"}


def hash_credencial_passaporte(credencial: str) -> str:
    raw = str(credencial or "").strip()
    if not raw:
        return ""
    salt = os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_passaporte_salt_v2").strip()
    return hashlib.sha256(f"{salt}:{raw}".encode("utf-8")).hexdigest()


def gerar_senha_master_passaporte(doc_cliente: Any, codigo_passaporte: Any) -> str:
    doc_d = _so_digitos(doc_cliente)
    suf_doc = doc_d[-4:] if len(doc_d) >= 4 else (doc_d or "0000")
    cod_limpo = re.sub(r"[^A-Za-z0-9]", "", str(codigo_passaporte or "").strip().upper())
    suf_cod = cod_limpo[-4:] if len(cod_limpo) >= 4 else (cod_limpo or "0000")
    return f"GADF@{suf_doc}{suf_cod}"


def _verificar_credencial(informada: str, armazenada: Optional[str], senha_master_esperada: str = "") -> bool:
    raw_in = str(informada or "").strip()
    if not raw_in:
        return False
    if senha_master_esperada and hmac.compare_digest(raw_in, senha_master_esperada):
        return True
    alvo = str(armazenada or "").strip()
    if not alvo:
        return False
    cand_hash = hash_credencial_passaporte(raw_in)
    if cand_hash and hmac.compare_digest(cand_hash, alvo):
        return True
    if hmac.compare_digest(raw_in, alvo):
        return True
    return False


def autenticar_cliente_passaporte(
    session_factory: Any,
    licenca_model: Any,
    fatura_model: Any,
    identificador: str,
    senha: str,
    somente_digitos_fn: Any = _so_digitos,
    formatar_doc_fn: Any = _fmt_doc,
) -> Optional[Dict[str, Any]]:
    ident_raw = " ".join(str(identificador or "").strip().split())
    senha_raw = str(senha or "").strip()
    if not ident_raw or not senha_raw or licenca_model is None:
        return None

    ident_doc = somente_digitos_fn(ident_raw)
    ident_cod = ident_raw.upper()
    ident_norm = _norm_nome(ident_raw)

    db = session_factory()
    try:
        todos_pass = db.query(licenca_model).order_by(licenca_model.id.desc()).all()
        passaporte_match = None
        for p in todos_pass:
            p_doc = somente_digitos_fn(getattr(p, "doc_cliente", ""))
            p_cod = str(getattr(p, "codigo_passaporte", "") or "").strip().upper()
            p_nome = _norm_nome(getattr(p, "nome_cliente", ""))
            casou_ident = (
                (bool(ident_doc) and p_doc == ident_doc)
                or (bool(ident_cod) and p_cod == ident_cod)
                or (bool(ident_norm) and p_nome == ident_norm)
            )
            if not casou_ident:
                continue
            senha_m = gerar_senha_master_passaporte(p_doc, p_cod)
            hash_arm = getattr(p, "senha_passaporte_hash", "") or getattr(p, "senha_usuario_hash", "")
            if _verificar_credencial(senha_raw, hash_arm, senha_master_esperada=senha_m):
                passaporte_match = p
                break

        if passaporte_match is None:
            return None

        esc_id = int(getattr(passaporte_match, "escritorio_id", 1) or 1)
        doc_cli = somente_digitos_fn(getattr(passaporte_match, "doc_cliente", ""))

        check = verificar_passaporte_cliente(
            session_factory=session_factory,
            licenca_model=licenca_model,
            fatura_model=fatura_model,
            doc_cliente=doc_cli,
            somente_digitos_fn=somente_digitos_fn,
            formatar_doc_fn=formatar_doc_fn,
            dias_tolerancia=5,
            exigir_cadastro=False,
            escritorio_id=esc_id,
        )
        if isinstance(check, dict) and check.get("tem_passaporte") and not check.get("permitido_operar", True):
            return {
                "bloqueado": True,
                "motivo": check.get("motivo") or "Acesso bloqueado pelo passaporte.",
            }

        return {
            "bloqueado": False,
            "id": f"pass:{passaporte_match.id}",
            "escritorio_id": esc_id,
            "doc_cliente": doc_cli,
            "nome_cliente": getattr(passaporte_match, "nome_cliente", "") or formatar_doc_fn(doc_cli),
            "codigo_passaporte": str(getattr(passaporte_match, "codigo_passaporte", "") or "").strip().upper(),
        }
    finally:
        db.close()


def criar_modelos_passaporte(base_declarative: Any):
    if base_declarative is not None and hasattr(base_declarative, "metadata") and "licencas_passaporte" in base_declarative.metadata.tables:
        lic_cls = None
        fat_cls = None
        for mapper in base_declarative.registry.mappers:
            tbl_name = getattr(mapper.class_, "__tablename__", None)
            if tbl_name == "licencas_passaportes":
                lic_cls = mapper.class_
            elif tbl_name == "faturas_mensalidades":
                fat_cls = mapper.class_
        if lic_cls is not None and fat_cls is not None:
            return lic_cls, fat_cls

    class LicencaPassaporte(base_declarative):
        __tablename__ = "licencas_passaporte"
        __table_args__ = {"extend_existing": True}

        id = Column(Integer, primary_key=True, index=True)
        escritorio_id = Column(Integer, default=1, nullable=False, index=True)
        usuario_id = Column(Integer, nullable=False, index=True)
        codigo_passaporte = Column(String(64), unique=True, nullable=False, index=True)
        doc_cliente = Column(String(20), nullable=False, index=True)
        tipo_pessoa = Column(String(10), default="PJ")
        nome_cliente = Column(String(220), nullable=False)
        plano = Column(String(60), default="MENSAL_PRO")
        valor_mensalidade = Column(Float, default=0.0)
        dia_vencimento = Column(Integer, default=10)
        data_validade = Column(DateTime, nullable=True)
        status = Column(String(30), default="ATIVA", index=True)
        senha_passaporte_hash = Column(String(256), default="")
        senha_usuario_hash = Column(String(256), default="")
        precisa_trocar_senha = Column(Boolean, default=False, nullable=False)
        observacao = Column(Text, default="")
        criado_em = Column(DateTime, default=_utc_now)

    class MensalidadeFatura(base_declarative):
        __tablename__ = "mensalidades_faturas"
        __table_args__ = (
            UniqueConstraint("passaporte_id", "competencia", name="uq_fatura_passaporte_comp"),
            {"extend_existing": True},
        )

        id = Column(Integer, primary_key=True, index=True)
        passaporte_id = Column(Integer, ForeignKey("licencas_passaporte.id"), nullable=False, index=True)
        doc_cliente = Column(String(20), nullable=False, index=True)
        competencia = Column(String(7), nullable=False, index=True)
        valor = Column(Float, default=0.0)
        data_vencimento = Column(DateTime, nullable=True)
        data_pagamento = Column(DateTime, nullable=True)
        status = Column(String(30), default="EM_ABERTO", index=True)
        observacao = Column(Text, default="")
        criado_em = Column(DateTime, default=_utc_now)

    return LicencaPassaporte, MensalidadeFatura


_PASSAPORTE_SCHEMA_VERIFICADO = False


def _garantir_colunas_passaporte(engine: Any) -> None:
    global _PASSAPORTE_SCHEMA_VERIFICADO
    if _PASSAPORTE_SCHEMA_VERIFICADO or engine is None:
        return
    colunas_extras = [
        ("escritorio_id", "INTEGER DEFAULT 1"),
        ("senha_passaporte_hash", "VARCHAR(256) DEFAULT ''"),
        ("senha_usuario_hash", "VARCHAR(256) DEFAULT ''"),
        ("precisa_trocar_senha", "BOOLEAN DEFAULT FALSE"),
    ]
    try:
        insp = inspect(engine)
        if not insp.has_table("licencas_passaporte"):
            return
        existentes = {c["name"] for c in insp.get_columns("licencas_passaporte")}
        with engine.begin() as conn:
            for col_name, col_def in colunas_extras:
                if col_name not in existentes:
                    conn.execute(text(f"ALTER TABLE licencas_passaporte ADD COLUMN {col_name} {col_def}"))
            try:
                conn.execute(text("CREATE INDEX IF NOT EXISTS ix_licencas_passaporte_escritorio_id ON licencas_passaporte (escritorio_id)"))
            except Exception:
                pass
        _PASSAPORTE_SCHEMA_VERIFICADO = True
    except Exception:
        pass


def gerar_codigo_passaporte(doc_limpo: str) -> str:
    sufixo = "".join(random.choices(string.ascii_uppercase + string.digits, k=4))
    base_doc = doc_limpo[-6:] if len(doc_limpo) >= 6 else (doc_limpo or "000000")
    return f"GADF-{base_doc}-{sufixo}"


def montar_vencimento_competencia(competencia: str, dia_venc: int) -> datetime:
    m = re.match(r"^(\d{4})-(\d{2})$", (competencia or "").strip())
    if not m:
        return _utc_now() + timedelta(days=10)
    ano = int(m.group(1))
    mes = int(m.group(2))
    dia_seguro = max(1, min(28, int(dia_venc or 10)))
    return datetime(ano, mes, dia_seguro, 23, 59, 59)


def _avaliar_registro_passaporte(
    passaporte: Any,
    faturas: List[Any],
    doc_limpo: str,
    formatar_doc_fn: Callable[[Any], str],
    dias_tolerancia: int = 5,
) -> Dict[str, Any]:
    agora = _utc_now()
    st_pass = (getattr(passaporte, "status", "") or "").upper()
    if st_pass == "BLOQUEADA":
        return {
            "doc_cliente": doc_limpo,
            "tem_passaporte": True,
            "permitido_operar": False,
            "situacao": "BLOQUEADA",
            "motivo": f"Passaporte {passaporte.codigo_passaporte} ({formatar_doc_fn(doc_limpo)}) está BLOQUEADO.",
            "passaporte": passaporte,
            "faturas_abertas": 0,
        }

    validade = getattr(passaporte, "data_validade", None)
    if validade and agora > validade:
        return {
            "doc_cliente": doc_limpo,
            "tem_passaporte": True,
            "permitido_operar": False,
            "situacao": "EXPIRADA",
            "motivo": (
                f"Passaporte {passaporte.codigo_passaporte} ({formatar_doc_fn(doc_limpo)}) "
                f"expirado em {validade.strftime('%d/%m/%Y')}."
            ),
            "passaporte": passaporte,
            "faturas_abertas": 0,
        }

    abertas = 0
    vencidas_alem_tol = 0
    for f in faturas:
        if not _status_pago_fatura(getattr(f, "status", "")):
            abertas += 1
            dt_venc = getattr(f, "data_vencimento", None)
            if dt_venc and (agora - dt_venc).days > dias_tolerancia:
                vencidas_alem_tol += 1

    if vencidas_alem_tol > 0:
        return {
            "doc_cliente": doc_limpo,
            "tem_passaporte": True,
            "permitido_operar": False,
            "situacao": "INADIMPLENTE",
            "motivo": (
                f"Cliente {passaporte.nome_cliente} ({formatar_doc_fn(doc_limpo)}) — "
                f"Passaporte {passaporte.codigo_passaporte} com {vencidas_alem_tol} mensalidade(s) "
                f"vencida(s) há mais de {dias_tolerancia} dia(s)."
            ),
            "passaporte": passaporte,
            "faturas_abertas": abertas,
        }

    return {
        "doc_cliente": doc_limpo,
        "tem_passaporte": True,
        "permitido_operar": True,
        "situacao": "REGULAR",
        "motivo": (
            f"Passaporte {passaporte.codigo_passaporte} ({formatar_doc_fn(doc_limpo)}) REGULAR "
            f"({abertas} mensalidade(s) no prazo)."
        ),
        "passaporte": passaporte,
        "faturas_abertas": abertas,
    }


def verificar_passaporte_cliente(
    session_factory: Any,
    licenca_model: Any,
    fatura_model: Any,
    doc_cliente: str,
    somente_digitos_fn: Any = _so_digitos,
    formatar_doc_fn: Any = _fmt_doc,
    dias_tolerancia: int = 5,
    exigir_cadastro: bool = False,
    escritorio_id: Optional[int] = None,
) -> Dict[str, Any]:
    doc_limpo = somente_digitos_fn(doc_cliente)
    if not doc_limpo:
        return {
            "doc_cliente": "",
            "tem_passaporte": False,
            "permitido_operar": not exigir_cadastro,
            "situacao": "SEM_DOC",
            "motivo": "Documento (CNPJ/CPF) não informado.",
            "passaporte": None,
            "faturas_abertas": 0,
        }

    db = session_factory()
    try:
        q_all_doc = db.query(licenca_model).filter(licenca_model.doc_cliente == doc_limpo).order_by(licenca_model.id.desc())
        passaporte = None
        if escritorio_id is not None and hasattr(licenca_model, "escritorio_id"):
            passaporte = q_all_doc.filter(licenca_model.escritorio_id == int(escritorio_id)).first()
        if passaporte is None:
            passaporte = q_all_doc.first()

        if not passaporte:
            return {
                "doc_cliente": doc_limpo,
                "tem_passaporte": False,
                "permitido_operar": not exigir_cadastro,
                "situacao": "SEM_PASSAPORTE",
                "motivo": (
                    f"Cliente {formatar_doc_fn(doc_limpo)} sem passaporte cadastrado."
                    if exigir_cadastro
                    else f"Cliente {formatar_doc_fn(doc_limpo)} sem passaporte restritivo (liberado)."
                ),
                "passaporte": None,
                "faturas_abertas": 0,
            }

        faturas = (
            db.query(fatura_model)
            .filter(fatura_model.passaporte_id == passaporte.id)
            .all()
        )
        return _avaliar_registro_passaporte(
            passaporte=passaporte,
            faturas=faturas,
            doc_limpo=doc_limpo,
            formatar_doc_fn=formatar_doc_fn,
            dias_tolerancia=dias_tolerancia,
        )
    finally:
        db.close()


def renderizar_fluxo_acesso_cliente(
    session_factory: Any,
    licenca_model: Any,
    fatura_model: Any,
    on_sucesso_cliente: Callable[[Dict[str, Any]], None],
    somente_digitos_fn: Callable[[Any], str] = _so_digitos,
    formatar_doc_fn: Callable[[Any], str] = _fmt_doc,
) -> None:
    with st.container(border=True):
        st.subheader("Acesso do Cliente")
        st.caption("Informe o nome do funcionário e a senha de acesso.")
        with st.form("form_acesso_passaporte_cli"):
            nome_func_in = st.text_input("Nome do Funcionário", value="")
            senha_in = st.text_input("Senha de Acesso", type="password", value="")
            if st.form_submit_button("Entrar", type="primary", use_container_width=True):
                nome_limpo = " ".join(str(nome_func_in or "").strip().split())
                nome_norm = _norm_nome(nome_limpo)
                if not nome_norm:
                    st.warning("Informe o nome do funcionário.")
                    return

                db = session_factory()
                try:
                    todos_pass = db.query(licenca_model).order_by(licenca_model.id.desc()).all()
                    candidatos = [
                        p
                        for p in todos_pass
                        if _norm_nome(getattr(p, "nome_cliente", "")) == nome_norm
                        and _verificar_credencial(
                            senha_in,
                            getattr(p, "senha_passaporte_hash", "") or getattr(p, "senha_usuario_hash", ""),
                            senha_master_esperada=gerar_senha_master_passaporte(
                                getattr(p, "doc_cliente", ""), getattr(p, "codigo_passaporte", "")
                            ),
                        )
                    ]
                    if len(candidatos) != 1:
                        st.error("Nome do funcionário ou senha inválidos.")
                        return

                    passaporte = candidatos[0]
                    check = verificar_passaporte_cliente(
                        session_factory=session_factory,
                        licenca_model=licenca_model,
                        fatura_model=fatura_model,
                        doc_cliente=passaporte.doc_cliente,
                        somente_digitos_fn=somente_digitos_fn,
                        formatar_doc_fn=formatar_doc_fn,
                        dias_tolerancia=5,
                        exigir_cadastro=False,
                        escritorio_id=getattr(passaporte, "escritorio_id", None),
                    )
                    if not check.get("permitido_operar", False):
                        st.error(check.get("motivo", "Acesso bloqueado pelo passaporte."))
                        return

                    dados_sessao = {
                        "escritorio_id": int(getattr(passaporte, "escritorio_id", 1) or 1),
                        "doc_cliente": passaporte.doc_cliente,
                        "nome_cliente": passaporte.nome_cliente,
                        "codigo_passaporte": passaporte.codigo_passaporte,
                    }
                finally:
                    db.close()

                on_sucesso_cliente(dados_sessao)


def renderizar_secao_troca_senha_cliente(
    session_factory: Any,
    licenca_model: Any,
    doc_cliente: str,
    somente_digitos_fn: Callable[[Any], str] = _so_digitos,
    escritorio_id: Optional[int] = None,
) -> None:
    doc_limpo = somente_digitos_fn(doc_cliente)
    if not doc_limpo:
        return
    with st.expander("🔐 Trocar Senha do Passaporte"):
        with st.form("form_troca_senha_passaporte_cli"):
            nova_s = st.text_input("Nova Senha (mín. 6 caracteres)", type="password", value="")
            conf_s = st.text_input("Confirmar Nova Senha", type="password", value="")
            if st.form_submit_button("Salvar Nova Senha"):
                if len(nova_s) < 6 or nova_s != conf_s:
                    st.warning("As senhas devem coincidir e ter ao menos 6 caracteres.")
                else:
                    db = session_factory()
                    try:
                        q_p = db.query(licenca_model).filter(licenca_model.doc_cliente == doc_limpo)
                        if escritorio_id is not None and hasattr(licenca_model, "escritorio_id"):
                            q_p = q_p.filter(licenca_model.escritorio_id == int(escritorio_id))
                        p = q_p.order_by(licenca_model.id.desc()).first()
                        if p:
                            h = hash_credencial_passaporte(nova_s)
                            p.senha_passaporte_hash = h
                            p.senha_usuario_hash = h
                            p.precisa_trocar_senha = False
                            db.commit()
                            st.success("Senha atualizada com sucesso.")
                    finally:
                        db.close()


def renderizar_aba_passaportes_mensalidades(
    session_factory: Any,
    licenca_model: Any,
    fatura_model: Any,
    usuario_id: int,
    somente_digitos_fn: Any = _so_digitos,
    formatar_doc_fn: Any = _fmt_doc,
    fmt_brl_fn: Any = _fmt_brl,
    escritorio_id: Optional[int] = None,
) -> None:
    if not _esta_em_modo_interno_sessao():
        return

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">🎟️ Passaportes e Mensalidades por Cliente (CNPJ / CPF)</div>', unsafe_allow_html=True)

    db = session_factory()
    try:
        q_pass = db.query(licenca_model)
        if escritorio_id is not None and hasattr(licenca_model, "escritorio_id"):
            q_pass = q_pass.filter(licenca_model.escritorio_id == int(escritorio_id))
        passaportes = q_pass.order_by(licenca_model.id.desc()).all()

        pass_ids = [p.id for p in passaportes]
        if pass_ids:
            col_comp = getattr(fatura_model, "competencia", None) or getattr(fatura_model, "competencia_cobranca", None)
            order_cols = [col_comp.desc(), fatura_model.id.desc()] if col_comp is not None else [fatura_model.id.desc()]
            faturas = (
                db.query(fatura_model)
                .filter(fatura_model.passaporte_id.in_(pass_ids))
                .order_by(*order_cols)
                .all()
            )
        else:
            faturas = []
    finally:
        db.close()

    zero = Decimal("0.00")
    total_pass = len(passaportes)
    ativos_pass = sum(1 for p in passaportes if (getattr(p, "status", "") or "").upper() == "ATIVA")
    receita_mensal_prev = _q2(
        sum(
            _to_dec(getattr(p, "valor_mensalidade", 0.0), zero)
            for p in passaportes
            if (getattr(p, "status", "") or "").upper() == "ATIVA"
        )
    )
    faturas_aberto_vl = _q2(
        sum(
            _to_dec(getattr(f, "valor", 0.0), zero)
            for f in faturas
            if not _status_pago_fatura(getattr(f, "status", ""))
        )
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Passaportes Cadastrados", total_pass)
    m2.metric("Passaportes Ativos", ativos_pass)
    m3.metric("Mensalidade Mensal (Ativos)", fmt_brl_fn(receita_mensal_prev))
    m4.metric("Faturas em Aberto", fmt_brl_fn(faturas_aberto_vl))

    st.divider()
    st.markdown("#### 1. Cadastrar Novo Passaporte e Mensalidade (CNPJ ou CPF)")
    with st.form("form_novo_passaporte_cli"):
        p1, p2, p3, p4 = st.columns(4)
        doc_cli_in = p1.text_input("CNPJ (14 dígitos) ou CPF (11 dígitos)", placeholder="00.000.000/0001-00")
        nome_cli_in = p2.text_input("Nome do Funcionário / Cliente", placeholder="Nome completo")
        plano_cli_in = p3.selectbox("Plano", ["MENSAL_PRO", "ESCRITORIO_MULTI", "EMPRESA_UNICA", "ANUAL"])
        vl_mens_in = p4.number_input("Valor da Mensalidade (R$)", min_value=0.0, step=25.0, format="%.2f")

        p5, p6, p7, p8 = st.columns(4)
        dia_venc_in = p5.number_input("Dia do Vencimento", min_value=1, max_value=28, value=10)
        etapa_in = p6.selectbox("Etapa / Limites", ["piloto", "parceiro_fundador", "padrao"], index=0)
        cod_custom_in = p7.text_input("Código do Passaporte (opcional — gera automático)", value="")
        obs_cli_in = p8.text_input("Observação / Contato", value="")

        if st.form_submit_button("Criar Passaporte", type="primary"):
            doc_limpo = somente_digitos_fn(doc_cli_in)
            if len(doc_limpo) not in (11, 14):
                st.warning("Informe um CNPJ válido (14 dígitos) ou CPF válido (11 dígitos).")
            elif not nome_cli_in.strip():
                st.warning("Informe o nome do funcionário / cliente.")
            else:
                codigo_final = (cod_custom_in or "").strip().upper() or gerar_codigo_passaporte(doc_limpo)
                db_p = session_factory()
                try:
                    q_ex = db_p.query(licenca_model).filter(licenca_model.doc_cliente == doc_limpo)
                    if escritorio_id is not None and hasattr(licenca_model, "escritorio_id"):
                        q_ex = q_ex.filter(licenca_model.escritorio_id == int(escritorio_id))
                    existente_doc = q_ex.first()
                    if existente_doc:
                        st.error(
                            f"Já existe passaporte ({existente_doc.codigo_passaporte}) "
                            f"para o documento {formatar_doc_fn(doc_limpo)}."
                        )
                    else:
                        kwargs_pass: Dict[str, Any] = {
                            "codigo_passaporte": codigo_final,
                            "doc_cliente": doc_limpo,
                            "nome_cliente": " ".join(nome_cli_in.strip().split()),
                            "valor_mensalidade": float(vl_mens_in),
                            "dia_vencimento": int(dia_venc_in),
                            "status": "ATIVA",
                        }
                        if hasattr(licenca_model, "escritorio_id"):
                            kwargs_pass["escritorio_id"] = int(escritorio_id or 1)
                        if hasattr(licenca_model, "usuario_id"):
                            kwargs_pass["usuario_id"] = usuario_id
                        if hasattr(licenca_model, "tipo_pessoa"):
                            kwargs_pass["tipo_pessoa"] = "PJ" if len(doc_limpo) == 14 else "PF"
                        if hasattr(licenca_model, "plano"):
                            kwargs_pass["plano"] = plano_cli_in
                        elif hasattr(licenca_model, "plano_nome"):
                            kwargs_pass["plano_nome"] = plano_cli_in
                        if hasattr(licenca_model, "data_validade"):
                            kwargs_pass["data_validade"] = _utc_now() + timedelta(days=30)
                        if hasattr(licenca_model, "observacao"):
                            kwargs_pass["observacao"] = obs_cli_in.strip()

                        db_p.add(licenca_model(**kwargs_pass))
                        db_p.commit()
                        _salvar_etapa_passaporte(doc_limpo, escritorio_id, etapa_in)
                        st.success(f"Passaporte **{codigo_final}** criado para {formatar_doc_fn(doc_limpo)}.")
                        st.rerun()
                finally:
                    db_p.close()

    st.divider()
    st.markdown("#### 2. Passaportes Cadastrados, Status e Geração de Mensalidades")
    if passaportes:
        df_pass = pd.DataFrame(
            [
                {
                    "ID": p.id,
                    "Passaporte": p.codigo_passaporte,
                    "CNPJ / CPF": formatar_doc_fn(p.doc_cliente),
                    "Senha Master": gerar_senha_master_passaporte(p.doc_cliente, p.codigo_passaporte),
                    "Tipo": getattr(p, "tipo_pessoa", "PJ" if len(_so_digitos(p.doc_cliente)) == 14 else "PF"),
                    "Funcionário / Cliente": p.nome_cliente,
                    "Plano": _plano_passaporte(p),
                    "Mensalidade": float(_q2(_to_dec(getattr(p, "valor_mensalidade", 0.0), zero))),
                    "Dia Venc.": getattr(p, "dia_vencimento", 10),
                    "Status": getattr(p, "status", "ATIVA"),
                    "Etapa": _obter_etapa_passaporte(p.doc_cliente, getattr(p, "escritorio_id", escritorio_id)),
                    "Obs.": getattr(p, "observacao", "") or "",
                }
                for p in passaportes
            ]
        )
        st.dataframe(df_pass, use_container_width=True, hide_index=True)

        mapa_pass = {
            f"{p.codigo_passaporte} — {p.nome_cliente} ({formatar_doc_fn(p.doc_cliente)}) [{getattr(p, 'status', 'ATIVA')}]": p
            for p in passaportes
        }
        sel_pass_lbl = st.selectbox("Selecionar Passaporte", list(mapa_pass.keys()), key="sel_pass_admin")
        pass_sel = mapa_pass[sel_pass_lbl]

        a1, a2, a3 = st.columns([1, 1.3, 1.7])
        with a1:
            if st.button("Alternar ATIVA / BLOQUEADA", use_container_width=True):
                db_a = session_factory()
                try:
                    obj_p = db_a.query(licenca_model).filter(licenca_model.id == pass_sel.id).first()
                    if obj_p:
                        obj_p.status = "BLOQUEADA" if (getattr(obj_p, "status", "") or "").upper() == "ATIVA" else "ATIVA"
                        db_a.commit()
                finally:
                    db_a.close()
                st.rerun()

        a1, a2, a3 = st.columns([1, 1.3, 1.7])
        with a1:
            if st.button("Alternar ATIVA / BLOQUEADA", use_container_width=True):
                db_a = session_factory()
                try:
                    obj_p = db_a.query(licenca_model).filter(licenca_model.id == pass_sel.id).first()
                    if obj_p:
                        obj_p.status = "BLOQUEADA" if (getattr(obj_p, "status", "") or "").upper() == "ATIVA" else "ATIVA"
                        db_a.commit()
                finally:
                    db_a.close()
                st.rerun()

        with a2:
            etapas_opts = ["piloto", "parceiro_fundador", "padrao"]
            etapa_atual_sel = _obter_etapa_passaporte(
                pass_sel.doc_cliente, getattr(pass_sel, "escritorio_id", escritorio_id)
            )
            idx_et = etapas_opts.index(etapa_atual_sel) if etapa_atual_sel in etapas_opts else 0
            etapa_sel = st.selectbox("Etapa do Passaporte", etapas_opts, index=idx_et, key=f"etapa_pass_{pass_sel.id}")
            preset_sel = ETAPAS_PASSAPORTE_PRESETS[etapa_sel]
            st.caption(
                f"Limites: {preset_sel['max_clientes_ativos']} clientes • "
                f"{preset_sel['max_xmls_por_lote']} XMLs/lote"
            )
            if st.button("Salvar Etapa", use_container_width=True, key=f"btn_salvar_etapa_{pass_sel.id}"):
                _salvar_etapa_passaporte(
                    pass_sel.doc_cliente, getattr(pass_sel, "escritorio_id", escritorio_id), etapa_sel
                )
                st.session_state["ultimo_passaporte_etapa_id"] = int(pass_sel.id)
                st.success(f"Etapa '{etapa_sel}' vinculada ao passaporte {pass_sel.codigo_passaporte}.")
                st.rerun()

        with a3:
            with st.form("form_gerar_fatura_cli"):
                f_c1, f_c2 = st.columns(2)
                comp_fat_in = f_c1.text_input("Competência Fatura (AAAA-MM)", value="2026-12")
                vl_padrao_fat = float(getattr(pass_sel, "valor_mensalidade", 0.0) or 0.0)
                vl_fat_in = f_c2.number_input(
                    "Valor (R$)",
                    min_value=0.0,
                    value=vl_padrao_fat,
                    step=10.0,
                    format="%.2f",
                )
                if st.form_submit_button("Gerar Mensalidade", type="primary", use_container_width=True):
                    comp_limpa = comp_fat_in.strip()
                    if not re.match(r"^\d{4}-\d{2}$", comp_limpa):
                        st.warning("Use o formato AAAA-MM (ex.: 2026-12).")
                    else:
                        doc_pass_sel = _so_digitos(getattr(pass_sel, "doc_cliente", ""))
                        dia_venc_sel = int(getattr(pass_sel, "dia_vencimento", 10) or 10)
                        db_f = session_factory()
                        try:
                            col_comp = getattr(fatura_model, "competencia", None) or getattr(
                                fatura_model, "competencia_cobranca", None
                            )
                            q_ex_f = db_f.query(fatura_model).filter(
                                fatura_model.passaporte_id == int(pass_sel.id)
                            )
                            if col_comp is not None:
                                q_ex_f = q_ex_f.filter(col_comp == comp_limpa)
                            if q_ex_f.first():
                                st.warning(
                                    f"Já existe mensalidade da competência {comp_limpa} para este passaporte."
                                )
                            else:
                                kwargs_fat: Dict[str, Any] = {
                                    "passaporte_id": int(pass_sel.id),
                                    "doc_cliente": doc_pass_sel,
                                    "valor": float(_q2(_to_dec(vl_fat_in, Decimal("0.00")))),
                                    "data_vencimento": montar_vencimento_competencia(
                                        comp_limpa, dia_venc_sel
                                    ),
                                    "status": "EM_ABERTO",
                                }
                                if hasattr(fatura_model, "escritorio_id") and escritorio_id is not None:
                                    kwargs_fat["escritorio_id"] = int(escritorio_id)
                                if hasattr(fatura_model, "competencia"):
                                    kwargs_fat["competencia"] = comp_limpa
                                elif hasattr(fatura_model, "competencia_cobranca"):
                                    kwargs_fat["competencia_cobranca"] = comp_limpa
                                db_f.add(fatura_model(**kwargs_fat))
                                db_f.commit()
                                st.success(f"Mensalidade {comp_limpa} gerada.")
                                st.rerun()
                        except Exception:
                            db_f.rollback()
                            raise
                        finally:
                            db_f.close()

        with st.expander("⚡ Gerar Mensalidades em Lote para Todos os Passaportes Ativos", expanded=False):
            with st.form("form_lote_faturas"):
                comp_lote = st.text_input("Competência em Lote (AAAA-MM)", value="2026-12")
                if st.form_submit_button("Gerar Mensalidades da Competência"):
                    c_lote = comp_lote.strip()
                    if re.match(r"^\d{4}-\d{2}$", c_lote):
                        db_l = session_factory()
                        try:
                            q_at = db_l.query(licenca_model).filter(licenca_model.status == "ATIVA")
                            if escritorio_id is not None and hasattr(licenca_model, "escritorio_id"):
                                q_at = q_at.filter(licenca_model.escritorio_id == int(escritorio_id))
                            ativos_l = q_at.all()
                            ativos_ids = [pa.id for pa in ativos_l]
                            ja_ids = set()
                            col_comp = getattr(fatura_model, "competencia", None) or getattr(fatura_model, "competencia_cobranca", None)
                            if ativos_ids and col_comp is not None:
                                ja_ids = {
                                    r[0]
                                    for r in db_l.query(fatura_model.passaporte_id)
                                    .filter(fatura_model.passaporte_id.in_(ativos_ids), col_comp == c_lote)
                                    .all()
                                }
                            criadas = 0
                            for pa in ativos_l:
                                if pa.id not in ja_ids:
                                    kwargs_l: Dict[str, Any] = {
                                        "passaporte_id": pa.id,
                                        "doc_cliente": pa.doc_cliente,
                                        "valor": float(getattr(pa, "valor_mensalidade", 0.0) or 0.0),
                                        "data_vencimento": montar_vencimento_competencia(c_lote, getattr(pa, "dia_vencimento", 10) or 10),
                                        "status": "EM_ABERTO",
                                    }
                                    if hasattr(fatura_model, "escritorio_id") and escritorio_id is not None:
                                        kwargs_l["escritorio_id"] = int(escritorio_id)
                                    if hasattr(fatura_model, "competencia"):
                                        kwargs_l["competencia"] = c_lote
                                    elif hasattr(fatura_model, "competencia_cobranca"):
                                        kwargs_l["competencia_cobranca"] = c_lote
                                    db_l.add(fatura_model(**kwargs_l))
                                    criadas += 1
                            db_l.commit()
                            st.success(f"{criadas} mensalidade(s) gerada(s) para a competência {c_lote}.")
                            st.rerun()
                        finally:
                            db_l.close()
                    else:
                        st.warning("Informe a competência no formato AAAA-MM.")
                        kwargs_fat: Dict[str, Any] = {
                            "passaporte_id": pass_sel.id,
                            "doc_cliente": pass_sel.doc_cliente,
                            "valor": float(vl_fat_in),
                            "data_vencimento": montar_vencimento_competencia(comp_limpa, getattr(pass_sel, "dia_vencimento", 10) or 10),
                            "status": "EM_ABERTO",
                        }
                        if hasattr(fatura_model, "escritorio_id") and escritorio_id is not None:
                            kwargs_fat["escritorio_id"] = int(escritorio_id)
                        if hasattr(fatura_model, "competencia"):
                            kwargs_fat["competencia"] = comp_limpa
                        elif hasattr(fatura_model, "competencia_cobranca"):
                            kwargs_fat["competencia_cobranca"] = comp_limpa
                        db_f.add(fatura_model(**kwargs_fat))
                        db_f.commit()
                        st.success(f"Mensalidade {comp_limpa} gerada.")
                        st.rerun()
                finally:
                    db_f.close()
            else:
                st.warning("Use o formato AAAA-MM (ex.: 2026-12).")
                
        with st.expander("⚡ Gerar Mensalidades em Lote para Todos os Passaportes Ativos", expanded=False):
            with st.form("form_lote_faturas"):
                comp_lote = st.text_input("Competência em Lote (AAAA-MM)", value="2026-12")
                if st.form_submit_button("Gerar Mensalidades da Competência"):
                    c_lote = comp_lote.strip()
                    if re.match(r"^\d{4}-\d{2}$", c_lote):
                        db_l = session_factory()
                        try:
                            q_at = db_l.query(licenca_model).filter(licenca_model.status == "ATIVA")
                            if escritorio_id is not None and hasattr(licenca_model, "escritorio_id"):
                                q_at = q_at.filter(licenca_model.escritorio_id == int(escritorio_id))
                            ativos_l = q_at.all()
                            ativos_ids = [pa.id for pa in ativos_l]
                            ja_ids = set()
                            col_comp = getattr(fatura_model, "competencia", None) or getattr(fatura_model, "competencia_cobranca", None)
                            if ativos_ids and col_comp is not None:
                                ja_ids = {
                                    r[0]
                                    for r in db_l.query(fatura_model.passaporte_id)
                                    .filter(fatura_model.passaporte_id.in_(ativos_ids), col_comp == c_lote)
                                    .all()
                                }
                            criadas = 0
                            for pa in ativos_l:
                                if pa.id not in ja_ids:
                                    kwargs_l: Dict[str, Any] = {
                                        "passaporte_id": pa.id,
                                        "doc_cliente": pa.doc_cliente,
                                        "valor": float(getattr(pa, "valor_mensalidade", 0.0) or 0.0),
                                        "data_vencimento": montar_vencimento_competencia(c_lote, getattr(pa, "dia_vencimento", 10) or 10),
                                        "status": "EM_ABERTO",
                                    }
                                    if hasattr(fatura_model, "escritorio_id") and escritorio_id is not None:
                                        kwargs_l["escritorio_id"] = int(escritorio_id)
                                    if hasattr(fatura_model, "competencia"):
                                        kwargs_l["competencia"] = c_lote
                                    elif hasattr(fatura_model, "competencia_cobranca"):
                                        kwargs_l["competencia_cobranca"] = c_lote
                                    db_l.add(fatura_model(**kwargs_l))
                                    criadas += 1
                            db_l.commit()
                            st.success(f"{criadas} mensalidade(s) gerada(s) para a competência {c_lote}.")
                            st.rerun()
                        finally:
                            db_l.close()
                    else:
                        st.warning("Informe a competência no formato AAAA-MM.")

    st.divider()
    st.markdown("#### 3. Mensalidades / Faturas e Baixa de Pagamento")
    if faturas:
        mapa_pass_nome = {p.id: f"{p.codigo_passaporte} — {p.nome_cliente}" for p in passaportes}
        df_fat = pd.DataFrame(
            [
                {
                    "ID": f.id,
                    "Passaporte / Funcionário": mapa_pass_nome.get(f.passaporte_id, f"ID #{f.passaporte_id}"),
                    "CNPJ / CPF": formatar_doc_fn(f.doc_cliente),
                    "Competência": _competencia_fatura(f),
                    "Valor": float(_q2(_to_dec(getattr(f, "valor", 0.0), zero))),
                    "Vencimento": f.data_vencimento.strftime("%d/%m/%Y") if getattr(f, "data_vencimento", None) else "",
                    "Pagamento": f.data_pagamento.strftime("%d/%m/%Y") if getattr(f, "data_pagamento", None) else "",
                    "Status": getattr(f, "status", "EM_ABERTO"),
                }
                for f in faturas
            ]
        )
        st.dataframe(df_fat, use_container_width=True, hide_index=True)

        faturas_abertas_list = [f for f in faturas if not _status_pago_fatura(getattr(f, "status", ""))]
        if faturas_abertas_list:
            mapa_fat = {
                f"Fatura #{f.id} | {formatar_doc_fn(f.doc_cliente)} | Comp. {_competencia_fatura(f)} | {fmt_brl_fn(getattr(f, 'valor', 0.0))} [{getattr(f, 'status', 'EM_ABERTO')}]": f.id
                for f in faturas_abertas_list
            }
            fat_sel_lbl = st.selectbox("Selecionar Mensalidade para Baixar", list(mapa_fat.keys()), key="sel_fat_baixa")
            if st.button("✅ Registrar Pagamento (Dar Baixa)", type="primary"):
                db_b = session_factory()
                try:
                    fat_obj = db_b.query(fatura_model).filter(fatura_model.id == mapa_fat[fat_sel_lbl]).first()
                    if fat_obj:
                        fat_obj.status = "PAGO"
                        if hasattr(fat_obj, "data_pagamento"):
                            fat_obj.data_pagamento = _utc_now()
                        db_b.commit()
                finally:
                    db_b.close()
                st.success("Mensalidade marcada como PAGA.")
                st.rerun()
    else:
        st.info("Nenhuma mensalidade gerada ainda.")

    st.markdown("</div>", unsafe_allow_html=True)
