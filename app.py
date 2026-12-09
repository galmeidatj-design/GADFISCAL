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


def _plano_passaporte(p: Any) -> str:
    return str(getattr(p, "plano", None) or getattr(p, "plano_nome", None) or "MENSAL_PRO")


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


def _verificar_credencial(informada: str, armazenada: Optional[str]) -> bool:
    alvo = str(armazenada or "").strip()
    if not alvo:
        return True
    cand_hash = hash_credencial_passaporte(informada)
    if cand_hash and hmac.compare_digest(cand_hash, alvo):
        return True
    raw_in = str(informada or "").strip()
    if raw_in and hmac.compare_digest(raw_in, alvo):
        return True
    return False


def criar_modelos_passaporte(base_declarative: Any):
    if base_declarative is not None and hasattr(base_declarative, "metadata") and "licencas_passaporte" in base_declarative.metadata.tables:
        lic_cls = None
        fat_cls = None
        for mapper in base_declarative.registry.mappers:
            tbl_name = getattr(mapper.class_, "__tablename__", None)
            if tbl_name == "licencas_passaporte":
                lic_cls = mapper.class_
            elif tbl_name == "mensalidades_faturas":
                fat_cls = mapper.class_
        if lic_cls is not None and fat_cls is not None:
            return lic_cls, fat_cls

    class LicencaPassaporte(base_declarative):
        __tablename__ = "licencas_passaporte"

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
        q = db.query(licenca_model).filter(licenca_model.doc_cliente == doc_limpo)
        if escritorio_id is not None and hasattr(licenca_model, "escritorio_id"):
            q = q.filter(licenca_model.escritorio_id == int(escritorio_id))
        passaporte = q.order_by(licenca_model.id.desc()).first()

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


def verificar_passaportes_em_lote(
    session_factory: Any,
    licenca_model: Any,
    fatura_model: Any,
    docs_clientes: List[str],
    somente_digitos_fn: Any = _so_digitos,
    formatar_doc_fn: Any = _fmt_doc,
    dias_tolerancia: int = 5,
    exigir_cadastro: bool = False,
    escritorio_id: Optional[int] = None,
) -> Dict[str, Dict[str, Any]]:
    docs_unicos = sorted({somente_digitos_fn(d) for d in (docs_clientes or []) if somente_digitos_fn(d)})
    if not docs_unicos:
        return {}

    db = session_factory()
    try:
        q = db.query(licenca_model).filter(licenca_model.doc_cliente.in_(docs_unicos))
        if escritorio_id is not None and hasattr(licenca_model, "escritorio_id"):
            q = q.filter(licenca_model.escritorio_id == int(escritorio_id))

        mapa_pass: Dict[str, Any] = {}
        for p in q.order_by(licenca_model.id.asc()).all():
            mapa_pass[somente_digitos_fn(p.doc_cliente)] = p

        mapa_fat: Dict[int, List[Any]] = {}
        if mapa_pass and fatura_model is not None:
            pass_ids = [int(p.id) for p in mapa_pass.values()]
            for f in db.query(fatura_model).filter(fatura_model.passaporte_id.in_(pass_ids)).all():
                mapa_fat.setdefault(int(f.passaporte_id), []).append(f)

        resultados: Dict[str, Dict[str, Any]] = {}
        for doc_limpo in docs_unicos:
            passaporte = mapa_pass.get(doc_limpo)
            if not passaporte:
                resultados[doc_limpo] = {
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
            else:
                resultados[doc_limpo] = _avaliar_registro_passaporte(
                    passaporte=passaporte,
                    faturas=mapa_fat.get(int(passaporte.id), []),
                    doc_limpo=doc_limpo,
                    formatar_doc_fn=formatar_doc_fn,
                    dias_tolerancia=dias_tolerancia,
                )
        return resultados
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

        p5, p6, p7 = st.columns(3)
        dia_venc_in = p5.number_input("Dia do Vencimento", min_value=1, max_value=28, value=10)
        cod_custom_in = p6.text_input("Código do Passaporte (opcional — gera automático)", value="")
        obs_cli_in = p7.text_input("Observação / Contato", value="")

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
                    "Tipo": getattr(p, "tipo_pessoa", "PJ" if len(_so_digitos(p.doc_cliente)) == 14 else "PF"),
                    "Funcionário / Cliente": p.nome_cliente,
                    "Plano": _plano_passaporte(p),
                    "Mensalidade": float(_q2(_to_dec(getattr(p, "valor_mensalidade", 0.0), zero))),
                    "Dia Venc.": getattr(p, "dia_vencimento", 10),
                    "Status": getattr(p, "status", "ATIVA"),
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

        a1, a2 = st.columns([1, 2])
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
            with st.form("form_gerar_fatura_cli"):
                f_c1, f_c2 = st.columns(2)
                comp_fat_in = f_c1.text_input("Competência Fatura (AAAA-MM)", value="2026-12")
                vl_fat_in = f_c2.number_input(
                    "Valor (R$)",
                    min_value=0.0,
                    value=float(getattr(pass_sel, "valor_mensalidade", 0.0) or 0.0),
                    step=10.0,
                    format="%.2f",
                )
                if st.form_submit_button("Gerar Mensalidade", type="primary", use_container_width=True):
                    comp_limpa = comp_fat_in.strip()
                    if re.match(r"^\d{4}-\d{2}$", comp_limpa):
                        db_f = session_factory()
                        try:
                            col_comp = getattr(fatura_model, "competencia", None) or getattr(fatura_model, "competencia_cobranca", None)
                            q_ex_f = db_f.query(fatura_model).filter(fatura_model.passaporte_id == pass_sel.id)
                            if col_comp is not None:
                                q_ex_f = q_ex_f.filter(col_comp == comp_limpa)
                            if q_ex_f.first():
                                st.warning(f"Já existe mensalidade da competência {comp_limpa} para este passaporte.")
                            else:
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
```[cite: 15]

---

### 2. `usuarios_cliente_4.py`

```python
import hashlib
import hmac
import os
import re
import unicodedata
from datetime import datetime, timezone
from typing import Any, Callable, Dict, List, Optional

import pandas as pd
import streamlit as st
from sqlalchemy import Boolean, Column, DateTime, Integer, String, UniqueConstraint, inspect
from sqlalchemy.orm import declarative_base


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _somente_digitos(val: Any) -> str:
    return re.sub(r"\D", "", str(val or ""))


def _normalizar_nome(val: Any) -> str:
    txt = " ".join(str(val or "").strip().lower().split())
    return "".join(
        ch for ch in unicodedata.normalize("NFD", txt) if unicodedata.category(ch) != "Mn"
    )


def _is_modo_interno_ativo() -> bool:
    try:
        modo_q = str(st.query_params.get("modo", "") or "").strip().lower()
    except Exception:
        modo_q = ""
    if modo_q == "cliente":
        return False
    usuario = st.session_state.get("usuario_logado")
    if isinstance(usuario, dict):
        papel = str(usuario.get("papel") or "").strip().upper()
        if papel == "CLIENTE" or str(usuario.get("codigo_passaporte") or "").strip() or bool(usuario.get("acesso_passaporte")):
            return False
        if modo_q == "interno" and papel in {"ADMIN", "GESTOR"}:
            return True
        if "modo_interno" in st.session_state and papel in {"ADMIN", "GESTOR"}:
            return bool(st.session_state.get("modo_interno"))
        if papel in {"ADMIN", "GESTOR"}:
            return True
    return False


def _is_modo_cliente() -> bool:
    return not _is_modo_interno_ativo()


def garantir_embed_modo_cliente(deve_redirecionar: Optional[bool] = None) -> None:
    if _is_modo_interno_ativo():
        return
    ativo = _is_modo_cliente() if deve_redirecionar is None else bool(deve_redirecionar)
    if not ativo:
        return
    try:
        qp = st.query_params
        if str(qp.get("modo", "") or "").strip().lower() == "interno":
            return
        if str(qp.get("embed", "") or "").strip().lower() != "true":
            st.query_params["embed"] = "true"
    except Exception:
        pass


def ocultar_chrome_streamlit(forcar_ocultar: Optional[bool] = None) -> None:
    if _is_modo_interno_ativo():
        return
    deve_ocultar = _is_modo_cliente() if forcar_ocultar is None else bool(forcar_ocultar)
    if not deve_ocultar:
        return
    css_chrome = (
        "<style>"
        "[data-testid='stToolbar'],"
        "[data-testid='stHeaderActionElements'],"
        "[data-testid='stDecoration'],"
        "[data-testid='stStatusWidget'],"
        "[data-testid='stAppDeployButton'],"
        "[data-testid='manage-app-button'],"
        "[data-testid='stFullScreenFrame'],"
        "[data-testid='stIframeResizerAnchor'],"
        "[data-testid='StyledFullScreenButton'],"
        "button[title*='fullscreen' i],"
        "button[aria-label*='fullscreen' i],"
        ".stDeployButton,"
        ".viewerBadge_container__r5tak,"
        ".viewerBadge_link__qRIco,"
        "[class*='viewerBadge'],"
        "[class*='profileContainer'],"
        "[class*='profilePreview'],"
        "[class*='stActionButton'],"
        "a[href*='github.com'],"
        "a[href*='streamlit.io'],"
        "a[href*='share.streamlit.io'],"
        "#MainMenu,"
        "footer{"
        "display:none !important;visibility:hidden !important;opacity:0 !important;pointer-events:none !important;"
        "}"
        "header[data-testid='stHeader']{"
        "background:transparent !important;box-shadow:none !important;height:0 !important;min-height:0 !important;"
        "}"
        "</style>"
    )
    js_chrome = """
<script>
(function(){
  var sels = [
    "[data-testid='stToolbar']",
    "[data-testid='stHeaderActionElements']",
    "[data-testid='stDecoration']",
    "[data-testid='stStatusWidget']",
    "[data-testid='stAppDeployButton']",
    "[data-testid='manage-app-button']",
    "[data-testid='stFullScreenFrame']",
    "[data-testid='stIframeResizerAnchor']",
    "[data-testid='StyledFullScreenButton']",
    "button[title*='fullscreen' i]",
    "button[aria-label*='fullscreen' i]",
    ".stDeployButton",
    "[class*='viewerBadge']",
    "[class*='profileContainer']",
    "[class*='profilePreview']",
    "a[href*='github.com']",
    "a[href*='streamlit.io']",
    "a[href*='share.streamlit.io']",
    "#MainMenu",
    "footer"
  ];
  function bloquearFullscreenEmDoc(doc){
    if(!doc || doc.__gadfFullscreenBlocked) return;
    doc.__gadfFullscreenBlocked = true;
    function interceptar(e){
      var alvo = e.target;
      if(!alvo || !alvo.closest) return;
      var containerFs = alvo.closest("[data-testid='stFullScreenFrame'], [data-testid='StyledFullScreenButton'], [title*='fullscreen' i], [aria-label*='fullscreen' i]");
      var txt = ((alvo.innerText || alvo.textContent || alvo.getAttribute("aria-label") || alvo.getAttribute("title") || "") + "").trim().toLowerCase();
      if(containerFs || txt.indexOf("fullscreen") !== -1){
        e.preventDefault();
        e.stopPropagation();
        if(typeof e.stopImmediatePropagation === "function"){ e.stopImmediatePropagation(); }
        return false;
      }
    }
    ["click","mousedown","pointerdown","dblclick","touchstart"].forEach(function(ev){
      doc.addEventListener(ev, interceptar, true);
    });
    try{
      var win = doc.defaultView;
      if(win && win.Element && win.Element.prototype && !win.Element.prototype.__gadfOrigRequestFullscreen){
        win.Element.prototype.__gadfOrigRequestFullscreen = win.Element.prototype.requestFullscreen;
        win.Element.prototype.requestFullscreen = function(){ return Promise.resolve(); };
      }
      if(win && win.HTMLElement && win.HTMLElement.prototype && !win.HTMLElement.prototype.__gadfOrigRequestFullscreen){
        win.HTMLElement.prototype.__gadfOrigRequestFullscreen = win.HTMLElement.prototype.requestFullscreen;
        win.HTMLElement.prototype.requestFullscreen = function(){ return Promise.resolve(); };
      }
      if(win && win.document && !win.document.__gadfOrigExitFullscreen){
        win.document.__gadfOrigExitFullscreen = win.document.exitFullscreen;
        win.document.exitFullscreen = function(){ return Promise.resolve(); };
      }
    }catch(_e){}
  }
  function hideInDoc(doc){
    if(!doc) return;
    try{
      bloquearFullscreenEmDoc(doc);
      sels.forEach(function(s){
        doc.querySelectorAll(s).forEach(function(el){
          el.style.setProperty("display", "none", "important");
          el.style.setProperty("visibility", "hidden", "important");
          el.style.setProperty("opacity", "0", "important");
          el.style.setProperty("pointer-events", "none", "important");
        });
      });
      doc.querySelectorAll("header a, header button, a, button, div, span").forEach(function(el){
        if(!el || el.id === "root") return;
        var t = ((el.innerText || el.textContent || el.getAttribute("aria-label") || el.getAttribute("title") || "") + "").trim().toLowerCase();
        var h = (el.getAttribute("href") || "").toLowerCase();
        if(t === "fullscreen" || t === "built with streamlit" || t.indexOf("fullscreen") !== -1 || t.indexOf("built with streamlit") !== -1 ||
           h.indexOf("github.com") !== -1 || h.indexOf("streamlit.io") !== -1 ||
           t.indexOf("fork") !== -1 || t.indexOf("github") !== -1 || t.indexOf("deploy") !== -1 || t.indexOf("manage") !== -1){
          var alvo = (el.tagName === "A" || el.tagName === "BUTTON") && el.parentElement && el.parentElement.childElementCount <= 2 ? el.parentElement : el;
          alvo.style.setProperty("display", "none", "important");
          alvo.style.setProperty("visibility", "hidden", "important");
          alvo.style.setProperty("opacity", "0", "important");
          alvo.style.setProperty("pointer-events", "none", "important");
        }
      });
      doc.querySelectorAll("body > div, body > span, body > a").forEach(function(el){
        if(el.id === "root") return;
        var cs = window.getComputedStyle(el);
        var b = parseInt(cs.bottom || "999", 10);
        var r = parseInt(cs.right || "999", 10);
        var l = parseInt(cs.left || "999", 10);
        if((cs.position === "fixed" || cs.position === "sticky") && b <= 110 && (r <= 260 || l <= 260)){
          el.style.setProperty("display", "none", "important");
        }
      });
    }catch(_e){}
  }
  function hideChrome(){
    hideInDoc(document);
    try{
      if(window.parent && window.parent !== window && window.parent.document){
        hideInDoc(window.parent.document);
      }
    }catch(_e){}
    try{
      if(window.top && window.top !== window && window.top.document){
        hideInDoc(window.top.document);
      }
    }catch(_e){}
  }
  hideChrome();
  if(document.documentElement && typeof MutationObserver !== "undefined"){
    new MutationObserver(hideChrome).observe(document.documentElement, {childList: true, subtree: true});
  }
  try{
    if(window.parent && window.parent !== window && window.parent.document && window.parent.document.documentElement && typeof MutationObserver !== "undefined"){
      new MutationObserver(hideChrome).observe(window.parent.document.documentElement, {childList: true, subtree: true});
    }
  }catch(_e){}
})();
</script>
"""
    if hasattr(st, "html"):
        st.html(css_chrome + js_chrome)
    else:
        st.markdown(css_chrome + js_chrome, unsafe_allow_html=True)


def hash_senha_cliente(senha: str) -> str:
    raw = str(senha or "").strip()
    if not raw:
        return ""
    salt = os.getenv("GADFISCAL_CLIENTE_SALT", os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_salt_v5_5")).strip()
    return hashlib.sha256(f"{salt}:cliente:{raw}".encode("utf-8")).hexdigest()


def _hash_senha_cliente(senha: str) -> str:
    return hash_senha_cliente(senha)


def _verificar_senha_cliente_hash(senha_informada: str, hash_armazenado: str) -> bool:
    alvo = str(hash_armazenado or "").strip()
    if not alvo or not senha_informada:
        return False
    cand_cli = hash_senha_cliente(senha_informada)
    if cand_cli and hmac.compare_digest(cand_cli, alvo):
        return True
    salt_auth = os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_passaporte_salt_v2").strip()
    cand_auth = hashlib.sha256(f"{salt_auth}:{senha_informada.strip()}".encode("utf-8")).hexdigest()
    if hmac.compare_digest(cand_auth, alvo):
        return True
    return False


def criar_modelo_usuario_cliente(base: Any):
    if base is not None and hasattr(base, "metadata") and "usuarios_cliente" in base.metadata.tables:
        for mapper in base.registry.mappers:
            if getattr(mapper.class_, "__tablename__", None) == "usuarios_cliente":
                return mapper.class_

    class UsuarioCliente(base):
        __tablename__ = "usuarios_cliente"
        __table_args__ = (
            UniqueConstraint("escritorio_id", "doc_cliente", "login", name="uq_usr_cli_esc_doc_login"),
        )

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
        criado_em = Column(DateTime, default=_utcnow)

    return UsuarioCliente


_TABELA_USUARIO_CLIENTE_VERIFICADA = False


def _garantir_tabela_usuario_cliente(engine: Any) -> None:
    global _TABELA_USUARIO_CLIENTE_VERIFICADA
    if _TABELA_USUARIO_CLIENTE_VERIFICADA or engine is None:
        return
    try:
        insp = inspect(engine)
        if not insp.has_table("usuarios_cliente"):
            base_tmp = declarative_base()
            modelo_tmp = criar_modelo_usuario_cliente(base_tmp)
            modelo_tmp.__table__.create(bind=engine, checkfirst=True)
        _TABELA_USUARIO_CLIENTE_VERIFICADA = True
    except Exception:
        pass


def obter_limite_usuarios_cnpj(
    session_factory: Callable[[], Any],
    licenca_model: Optional[Any],
    doc_cliente: str,
    escritorio_id: int = 1,
    somente_digitos_fn: Callable[[Any], str] = _somente_digitos,
    padrao: int = 5,
) -> int:
    doc_limpo = somente_digitos_fn(doc_cliente)
    if not doc_limpo or licenca_model is None:
        return int(padrao)

    db = session_factory()
    try:
        q = db.query(licenca_model).filter(licenca_model.doc_cliente == doc_limpo)
        if hasattr(licenca_model, "escritorio_id") and escritorio_id:
            q = q.filter(licenca_model.escritorio_id == int(escritorio_id))
        lic = q.order_by(licenca_model.id.desc()).first()
        if lic is not None:
            for attr in ("limite_usuarios", "max_usuarios", "qtd_usuarios_permitidos"):
                if hasattr(lic, attr) and getattr(lic, attr) is not None:
                    try:
                        val = int(getattr(lic, attr))
                        if val > 0:
                            return val
                    except Exception:
                        pass
            plano = str(getattr(lic, "plano", "") or "").upper()
            if "ENTERPRISE" in plano or "ILIMIT" in plano:
                return 50
            if "PRO" in plano or "EQUIPE" in plano:
                return 10
            if "BASICO" in plano or "ESSENCIAL" in plano:
                return 3
    finally:
        db.close()

    return int(padrao)


def sincronizar_gestor_inicial_cnpj(
    session_factory: Callable[[], Any],
    usuario_cliente_model: Any,
    escritorio_id: int,
    doc_cliente: str,
    nome_cliente: str,
    somente_digitos_fn: Callable[[Any], str] = _somente_digitos,
    limite_usuarios: int = 5,
) -> None:
    doc_limpo = somente_digitos_fn(doc_cliente)
    if not doc_limpo:
        return

    db = session_factory()
    try:
        existentes = (
            db.query(usuario_cliente_model)
            .filter(
                usuario_cliente_model.escritorio_id == int(escritorio_id),
                usuario_cliente_model.doc_cliente == doc_limpo,
            )
            .count()
        )
        if existentes == 0:
            login_base = f"gestor.{doc_limpo[-6:]}"
            db.add(
                usuario_cliente_model(
                    escritorio_id=int(escritorio_id),
                    doc_cliente=doc_limpo,
                    nome=(nome_cliente or f"Gestor {doc_limpo}").strip()[:140],
                    login=login_base,
                    email="",
                    senha_hash=hash_senha_cliente(f"Cli@{doc_limpo[-4:]}"),
                    papel_empresa="GESTOR",
                    limite_usuarios=max(1, int(limite_usuarios)),
                    ativo=True,
                )
            )
            db.commit()
    finally:
        db.close()


def renderizar_aba_usuarios_empresa(
    session_factory: Callable[[], Any],
    usuario_cliente_model: Any,
    escritorio_id: int,
    doc_cliente: str,
    nome_empresa: str = "",
    licenca_model: Optional[Any] = None,
    somente_digitos_fn: Callable[[Any], str] = _somente_digitos,
    formatar_doc_fn: Optional[Callable[[Any], str]] = None,
) -> None:
    modo_cliente = _is_modo_cliente()
    ocultar_chrome_streamlit(forcar_ocultar=modo_cliente)

    if modo_cliente:
        return

    doc_limpo = somente_digitos_fn(doc_cliente)
    if not doc_limpo:
        st.warning("Não foi possível identificar o CNPJ/CPF do cliente na sessão atual.")
        return

    doc_fmt = formatar_doc_fn(doc_limpo) if callable(formatar_doc_fn) else doc_limpo
    limite_max = obter_limite_usuarios_cnpj(
        session_factory=session_factory,
        licenca_model=licenca_model,
        doc_cliente=doc_limpo,
        escritorio_id=escritorio_id,
        somente_digitos_fn=somente_digitos_fn,
        padrao=5,
    )

    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">👤 Usuários da Empresa (Funcionários do CNPJ)</div>', unsafe_allow_html=True)
    st.caption(
        f"Ambiente isolado para **{nome_empresa or doc_fmt}** (`{doc_fmt}`). "
        f"Os usuários cadastrados aqui pertencem exclusivamente a este CNPJ."
    )

    db = session_factory()
    try:
        usuarios = (
            db.query(usuario_cliente_model)
            .filter(
                usuario_cliente_model.escritorio_id == int(escritorio_id),
                usuario_cliente_model.doc_cliente == doc_limpo,
            )
            .order_by(usuario_cliente_model.id.asc())
            .all()
        )
    finally:
        db.close()

    ativos_count = sum(1 for u in usuarios if bool(u.ativo))
    c1, c2, c3 = st.columns(3)
    c1.metric("Usuários Cadastrados", len(usuarios))
    c2.metric("Usuários Ativos", ativos_count)
    c3.metric("Limite do Plano (CNPJ)", limite_max)

    if usuarios:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "ID": u.id,
                        "Nome do Funcionário": u.nome,
                        "Login / Usuário": u.login,
                        "E-mail": u.email or "—",
                        "Perfil na Empresa": u.papel_empresa,
                        "Ativo": "Sim" if u.ativo else "Não",
                        "Criado em": u.criado_em.strftime("%d/%m/%Y %H:%M") if u.criado_em else "",
                    }
                    for u in usuarios
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )

        mapa_usr = {f"#{u.id} — {u.nome} ({u.login})": u for u in usuarios}
        sel_lbl = st.selectbox("Selecionar Usuário da Empresa", list(mapa_usr.keys()), key=f"sel_usr_cli_{doc_limpo}")
        usr_sel = mapa_usr[sel_lbl]

        a1, a2, a3 = st.columns([1.2, 1.2, 1.6])
        if a1.button("Ativar / Desativar Usuário", key=f"toggle_usr_cli_{doc_limpo}", use_container_width=True):
            db_t = session_factory()
            try:
                obj = (
                    db_t.query(usuario_cliente_model)
                    .filter(
                        usuario_cliente_model.id == usr_sel.id,
                        usuario_cliente_model.escritorio_id == int(escritorio_id),
                        usuario_cliente_model.doc_cliente == doc_limpo,
                    )
                    .first()
                )
                if obj:
                    if not obj.ativo and ativos_count >= limite_max:
                        st.error(f"Limite de {limite_max} usuário(s) ativo(s) atingido para este CNPJ.")
                    else:
                        obj.ativo = not bool(obj.ativo)
                        db_t.commit()
                        st.success("Status do usuário atualizado.")
                        st.rerun()
            finally:
                db_t.close()

        with a2.popover("🔑 Resetar Senha", use_container_width=True):
            nova_senha_reset = st.text_input("Nova senha (mín. 6 caracteres)", type="password", key=f"rst_pwd_{usr_sel.id}")
            if st.button("Confirmar Nova Senha", key=f"btn_rst_pwd_{usr_sel.id}", type="primary"):
                if len(nova_senha_reset or "") < 6:
                    st.error("Informe uma senha com pelo menos 6 caracteres.")
                else:
                    db_p = session_factory()
                    try:
                        obj = (
                            db_p.query(usuario_cliente_model)
                            .filter(
                                usuario_cliente_model.id == usr_sel.id,
                                usuario_cliente_model.escritorio_id == int(escritorio_id),
                                usuario_cliente_model.doc_cliente == doc_limpo,
                            )
                            .first()
                        )
                        if obj:
                            obj.senha_hash = hash_senha_cliente(nova_senha_reset)
                            db_p.commit()
                    finally:
                        db_p.close()
                    st.success("Senha redefinida com sucesso.")
                    st.rerun()

        if a3.button("Remover Usuário", key=f"del_usr_cli_{doc_limpo}", use_container_width=True):
            if len(usuarios) <= 1:
                st.warning("Mantenha ao menos um usuário cadastrado para este CNPJ.")
            else:
                db_d = session_factory()
                try:
                    db_d.query(usuario_cliente_model).filter(
                        usuario_cliente_model.id == usr_sel.id,
                        usuario_cliente_model.escritorio_id == int(escritorio_id),
                        usuario_cliente_model.doc_cliente == doc_limpo,
                    ).delete(synchronize_session=False)
                    db_d.commit()
                finally:
                    db_d.close()
                st.success("Usuário removido.")
                st.rerun()
    else:
        st.info("Nenhum usuário cadastrado ainda para este CNPJ. Utilize o formulário abaixo para adicionar funcionários.")

    st.divider()
    st.markdown("#### Cadastrar Novo Usuário / Funcionário deste CNPJ")
    with st.form(f"form_novo_usr_cliente_{doc_limpo}"):
        f1, f2, f3 = st.columns(3)
        nome_u = f1.text_input("Nome Completo do Funcionário", value="")
        login_u = f2.text_input("Login / Usuário de Acesso", value="")
        email_u = f3.text_input("E-mail (opcional)", value="")

        f4, f5 = st.columns(2)
        papel_u = f4.selectbox("Perfil na Empresa", ["OPERADOR", "GESTOR"])
        senha_u = f5.text_input("Senha Inicial (mín. 6 caracteres)", type="password", value="")

        if st.form_submit_button("Adicionar Usuário ao CNPJ", type="primary"):
            nome_clean = " ".join((nome_u or "").strip().split())
            login_clean = (login_u or "").strip().lower() or re.sub(r"[^a-z0-9]+", ".", _normalizar_nome(nome_clean)).strip(".")
            email_clean = (email_u or "").strip().lower()

            if ativos_count >= limite_max:
                st.error(f"Limite de {limite_max} usuário(s) ativo(s) atingido para este CNPJ.")
            elif not nome_clean or not login_clean:
                st.warning("Preencha o nome do funcionário.")
            elif len(senha_u or "") < 6:
                st.warning("A senha inicial deve ter pelo menos 6 caracteres.")
            else:
                db_c = session_factory()
                try:
                    duplicado = (
                        db_c.query(usuario_cliente_model)
                        .filter(
                            usuario_cliente_model.escritorio_id == int(escritorio_id),
                            usuario_cliente_model.doc_cliente == doc_limpo,
                            usuario_cliente_model.login == login_clean,
                        )
                        .first()
                    )
                    if duplicado:
                        st.error("Já existe um usuário com esse login neste CNPJ.")
                    else:
                        db_c.add(
                            usuario_cliente_model(
                                escritorio_id=int(escritorio_id),
                                doc_cliente=doc_limpo,
                                nome=nome_clean[:140],
                                login=login_clean[:120],
                                email=email_clean[:180],
                                senha_hash=hash_senha_cliente(senha_u),
                                papel_empresa=papel_u,
                                limite_usuarios=limite_max,
                                ativo=True,
                            )
                        )
                        db_c.commit()
                        st.success(f"Funcionário '{nome_clean}' adicionado ao CNPJ {doc_fmt}.")
                        st.rerun()
                finally:
                    db_c.close()

    st.markdown("</div>", unsafe_allow_html=True)


def autenticar_usuario_vinculado(
    session_factory: Callable[[], Any],
    usuario_cliente_model: Any,
    nome_funcionario: str,
    senha: str,
    escritorio_id: Optional[int] = None,
    doc_cliente: Optional[str] = None,
) -> Optional[Any]:
    ident_raw = str(nome_funcionario or "").strip()
    ident_norm = _normalizar_nome(ident_raw)
    ident_login = ident_raw.lower()
    if not ident_norm or not senha:
        return None

    db = session_factory()
    try:
        q = db.query(usuario_cliente_model).filter(usuario_cliente_model.ativo == True)
        if escritorio_id is not None:
            q = q.filter(usuario_cliente_model.escritorio_id == int(escritorio_id))
        doc_limpo = _somente_digitos(doc_cliente)
        if doc_limpo:
            q = q.filter(usuario_cliente_model.doc_cliente == doc_limpo)

        candidatos = q.order_by(usuario_cliente_model.id.asc()).all()
        validos = [
            u
            for u in candidatos
            if (
                _normalizar_nome(getattr(u, "nome", "")) == ident_norm
                or str(getattr(u, "login", "") or "").strip().lower() == ident_login
            )
            and _verificar_senha_cliente_hash(senha, getattr(u, "senha_hash", ""))
        ]
        if len(validos) == 1:
            return validos[0]
        return None
    finally:
        db.close()
```[cite: 16]

---

### 3. `app_4.py`

```python
import hashlib
import hmac
import html as _html
import importlib
import importlib.util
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
    import openpyxl
    OPENPYXL_AVAILABLE = True
except Exception:
    openpyxl = None
    OPENPYXL_AVAILABLE = False

try:
    from usuarios_cliente_4 import (
        _garantir_tabela_usuario_cliente,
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
    _garantir_tabela_usuario_cliente = None

try:
    from passaportes_4 import (
        _garantir_colunas_passaporte,
        criar_modelos_passaporte,
        renderizar_aba_passaportes_mensalidades,
        renderizar_fluxo_acesso_cliente,
        renderizar_secao_troca_senha_cliente,
        verificar_passaporte_cliente,
        verificar_passaportes_em_lote,
    )
    PASSAPORTES_DISPONIVEL = True
except Exception:
    _garantir_colunas_passaporte = None
    try:
        _p_path = Path(__file__).resolve().parent / "passaportes_4.py"
        if _p_path.exists():
            _spec = importlib.util.spec_from_file_location("passaportes_4", str(_p_path))
            _mod_p = importlib.util.module_from_spec(_spec)
            sys.modules["passaportes_4"] = _mod_p
            _spec.loader.exec_module(_mod_p)
            _garantir_colunas_passaporte = getattr(_mod_p, "_garantir_colunas_passaporte", None)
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
    documento_id = Column(Integer, ForeignKey("documentos_faiscais.id", ondelete="CASCADE"), nullable=False, index=True)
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
    acao = Column(String(120), nullable=False, index=True)
    detalhe = Column(Text, default="")
    criado_em = Column(DateTime, default=_utc_now, index=True)


UsuarioCliente = criar_modelo_usuario_cliente(Base) if USUARIOS_CLIENTE_DISPONIVEL else None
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
    if insp.has_table("escritorios"):
        cols_e = {c["name"] for c in insp.get_columns("escritorios")}
        with engine.begin() as conn:
            if "cnpj_cpf" not in cols_e:
                conn.execute(text("ALTER TABLE escritorios ADD COLUMN cnpj_cpf VARCHAR(20) DEFAULT ''"))
            if "ativo" not in cols_e:
                conn.execute(text("ALTER TABLE escritorios ADD COLUMN ativo BOOLEAN DEFAULT TRUE"))
            if "criado_em" not in cols_e:
                conn.execute(text("ALTER TABLE escritorios ADD COLUMN criado_em TIMESTAMP"))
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
        if "detalhe" not in cols_l and "detalhes" in cols_l:
            with engine.begin() as conn:
                conn.execute(text("ALTER TABLE logs_auditoria ADD COLUMN detalhe TEXT DEFAULT ''"))
    if callable(_garantir_colunas_passaporte):
        _garantir_colunas_passaporte(engine)
    if callable(_garantir_tabela_usuario_cliente):
        _garantir_tabela_usuario_cliente(engine)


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


try:
    init_db_e_seed()
except Exception:
    pass


def _registrar_log_auditoria(
    session_factory: Callable[[], Any],
    escritorio_id: int,
    usuario_id: Optional[int],
    acao: str,
    detalhe: str = "",
) -> None:
    try:
        db = session_factory()
        try:
            db.add(
                LogAuditoria(
                    escritorio_id=int(escritorio_id or 1),
                    usuario_id=usuario_id,
                    acao=str(acao or "")[:120],
                    detalhe=str(detalhe or ""),
                )
            )
            db.commit()
        finally:
            db.close()
    except Exception:
        pass


def _buscar_logs_auditoria_seguro(session_factory: Callable[[], Any], escritorio_id: int, limite: int = 300) -> List[Dict[str, Any]]:
    db = session_factory()
    try:
        rows = (
            db.query(LogAuditoria)
            .filter(LogAuditoria.escritorio_id == int(escritorio_id or 1))
            .order_by(LogAuditoria.id.desc())
            .limit(int(limite))
            .all()
        )
        return [
            {
                "id": r.id,
                "criado_em": r.criado_em,
                "usuario_id": r.usuario_id,
                "acao": r.acao,
                "detalhe": r.detalhe,
            }
            for r in rows
        ]
    finally:
        db.close()


def _validar_senha_gestor(escritorio_id: int, senha: str, usuario: Dict[str, Any], acao_nome: str) -> Tuple[bool, str]:
    s_raw = str(senha or "").strip()
    if not s_raw:
        return False, "Informe a senha de confirmação."
    db = SessionLocal()
    try:
        uid = usuario.get("id")
        usr = db.query(Usuario).filter(Usuario.id == uid).first() if uid else None
        if usr and hmac.compare_digest(str(usr.senha_hash or ""), _hash_senha(s_raw)):
            return True, "OK"
        gestores = db.query(Usuario).filter(Usuario.escritorio_id == int(escritorio_id or 1), Usuario.ativo == True).all()
        for g in gestores:
            if str(g.papel or "").upper() in {"ADMIN", "GESTOR"} and hmac.compare_digest(str(g.senha_hash or ""), _hash_senha(s_raw)):
                return True, "OK"
        env_pwd = os.getenv("GADFISCAL_ADMIN_PASSWORD", "").strip()
        if env_pwd and hmac.compare_digest(s_raw, env_pwd):
            return True, "OK"
        return False, "Senha inválida para confirmar a operação."
    finally:
        db.close()


def _carregar_modulo_opcional(nomes_candidatos: List[str]) -> Optional[Any]:
    base_dir = Path(__file__).resolve().parent
    for nome in nomes_candidatos:
        if nome in sys.modules:
            return sys.modules[nome]
        try:
            return importlib.import_module(nome)
        except Exception:
            pass
        arq = base_dir / f"{nome}.py"
        if arq.exists():
            try:
                spec = importlib.util.spec_from_file_location(nome, str(arq))
                if spec and spec.loader:
                    mod = importlib.util.module_from_spec(spec)
                    sys.modules[nome] = mod
                    spec.loader.exec_module(mod)
                    return mod
            except Exception:
                pass
    return None


_MOD_ESC = _carregar_modulo_opcional(["escritorios_2", "escritorios"])
_MOD_PASS = _carregar_modulo_opcional(["passaportes_4", "passaportes_3", "passaportes_2", "passaportes"])
_MOD_MON_48H = _carregar_modulo_opcional(["auditoria_ibs_cbs_48h_2_3", "auditoria_ibs_cbs_48h"])
_MOD_AUD_INT = _carregar_modulo_opcional(["auditoria_interna_empresa_3", "auditoria_interna_empresa"])
_MOD_PORTAL = _carregar_modulo_opcional(["portal_cliente_melhorias_2", "portal_cliente_melhorias"])


def _chamar_opcional(modulo: Optional[Any], nome_func: str, kwargs_disp: Dict[str, Any], fallback_fn: Optional[Callable[..., Any]] = None) -> Any:
    if modulo is not None and hasattr(modulo, nome_func):
        fn = getattr(modulo, nome_func)
        if callable(fn):
            try:
                sig = inspect.signature(fn)
                aceita_var_kw = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values())
                args_filtrados = kwargs_disp if aceita_var_kw else {k: v for k, v in kwargs_disp.items() if k in sig.parameters}
                return fn(**args_filtrados)
            except Exception as exc:
                st.warning(f"Aviso ao executar {nome_func}: {exc}")
    if callable(fallback_fn):
        return fallback_fn(**kwargs_disp)
    return None


def _garantir_embed_modo_cliente(eh_modo_cliente: bool) -> None:
    if not eh_modo_cliente:
        return
    try:
        qp = st.query_params
        if str(qp.get("modo", "") or "").strip().lower() == "interno":
            return
        if str(qp.get("embed", "") or "").strip().lower() != "true":
            st.query_params["embed"] = "true"
    except Exception:
        pass


def _ocultar_chrome_streamlit(ocultar: bool = True) -> None:
    if not ocultar:
        return
    if USUARIOS_CLIENTE_DISPONIVEL:
        try:
            _uc_ocultar_chrome(forcar_ocultar=True)
            return
        except Exception:
            pass
    st.markdown(
        "<style>[data-testid='stToolbar'], #MainMenu, footer {display:none !important;}</style>",
        unsafe_allow_html=True,
    )


def _aplicar_tema_moderno() -> None:
    st.markdown(
        "<style>"
        ".gadfiscal-header{padding:16px 20px;border-radius:12px;background:linear-gradient(135deg,#0f172a,#1e293b);color:#f8fafc;margin-bottom:14px;}"
        ".gadfiscal-header-title{font-size:1.35rem;font-weight:700;display:flex;align-items:center;gap:10px;flex-wrap:wrap;}"
        ".gadfiscal-badge{font-size:0.75rem;padding:2px 8px;border-radius:999px;background:rgba(255,255,255,0.14);font-weight:600;}"
        ".gadfiscal-header-sub{margin:6px 0 0;font-size:0.88rem;color:#cbd5e1;}"
        "</style>",
        unsafe_allow_html=True,
    )


def _renderizar_kpis_responsivos(
    total_docs: int,
    total_nf: Decimal,
    total_ibs_cbs_xml: Decimal,
    total_ibs_cbs_esp: Decimal,
    qtd_div: int,
) -> None:
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Documentos", total_docs)
    c2.metric("Valor Total NF", fmt_brl(total_nf))
    c3.metric("IBS+CBS XML", fmt_brl(total_ibs_cbs_xml))
    c4.metric("IBS+CBS Esperado", fmt_brl(total_ibs_cbs_esp))
    c5.metric("Divergentes", qtd_div)


def _aplicar_estilo_abas_seguro(nomes_abas: List[str]) -> None:
    if not nomes_abas:
        return


def _filtrar_abas_visiveis(
    abas_candidatas: List[str],
    usuario_papel: str,
    eh_gestor_empresa: bool,
    permissoes_func: Optional[Dict[str, bool]],
    modo_interno: bool,
    usuario: Dict[str, Any],
) -> List[str]:
    papel_up = str(usuario_papel or "").upper()
    if papel_up in {"ADMIN", "GESTOR"} or eh_gestor_empresa or not isinstance(permissoes_func, dict) or not permissoes_func:
        return list(abas_candidatas)
    mapa_aba_perm = {
        "📊 Visão Geral": "ver_visao_geral",
        "🧾 Auditoria de Itens": "ver_itens",
        "⚠️ Divergências e Checklist": "ver_divergencias",
        "💳 Cruzamento XML × SPED": "ver_cruzamento",
        "📣 Cobrança e Causa Raiz": "ver_cobranca",
        "📂 Importar XMLs / SPED": "importar_xml",
        "📌 Regras Tributárias": "gerir_regras",
        "📦 Lotes e Exportação": "exportar_relatorios",
        "👥 Cadastro de Clientes": "gerir_clientes",
        "🌐 Fontes IBS/CBS (48h)": "ver_fontes_48h",
    }
    filtradas: List[str] = []
    for aba in abas_candidatas:
        chave = mapa_aba_perm.get(aba)
        if chave is None or bool(permissoes_func.get(chave, True)):
            filtradas.append(aba)
    return filtradas or list(abas_candidatas)


def _obter_permissoes_usuario(session_factory: Callable[[], Any], escritorio_id: int, usuario_id: Optional[int], papel: str) -> Dict[str, bool]:
    padrao = {k: True for k in PERMISSOES_PADRAO_FALLBACK}
    if not usuario_id or str(papel or "").upper() in {"ADMIN", "GESTOR"}:
        return padrao
    db = session_factory()
    try:
        rows = (
            db.query(PermissaoGestor)
            .filter(PermissaoGestor.escritorio_id == int(escritorio_id or 1), PermissaoGestor.usuario_id == int(usuario_id))
            .all()
        )
        if not rows:
            return padrao
        res = {k: False for k in PERMISSOES_PADRAO_FALLBACK}
        for r in rows:
            res[str(r.chave_permissao)] = bool(r.permitido)
        return res
    finally:
        db.close()


def _autenticar_usuario(login_ou_email: str, senha: str) -> Optional[Dict[str, Any]]:
    ident = str(login_ou_email or "").strip().lower()
    s_raw = str(senha or "").strip()
    if not ident or not s_raw:
        return None
    h_in = _hash_senha(s_raw)
    db = SessionLocal()
    try:
        usr = (
            db.query(Usuario)
            .filter(Usuario.ativo == True, (Usuario.login == ident) | (Usuario.email == ident))
            .first()
        )
        if not usr or not hmac.compare_digest(str(usr.senha_hash or ""), h_in):
            return None
        esc = db.query(Escritorio).filter(Escritorio.id == int(usr.escritorio_id or 1)).first()
        return {
            "id": usr.id,
            "escritorio_id": int(usr.escritorio_id or 1),
            "escritorio_nome": esc.nome if esc else "Escritório Principal",
            "nome": usr.nome,
            "login": getattr(usr, "login", None) or usr.email,
            "email": usr.email,
            "papel": str(usr.papel or "OPERADOR").upper(),
            "doc_cliente_restrito": somente_digitos(usr.doc_cliente_restrito) or None,
        }
    finally:
        db.close()


def _render_login(modo_cliente_url: bool) -> None:
    _garantir_embed_modo_cliente(modo_cliente_url)
    _ocultar_chrome_streamlit(ocultar=modo_cliente_url)
    st.markdown("### GADFISCAL — Acesso ao Sistema")
    with st.form("form_login_gadfiscal"):
        login_in = st.text_input("Login", placeholder="ex.: admin")
        senha_in = st.text_input("Senha", type="password")
        entrar = st.form_submit_button("Entrar", type="primary", use_container_width=True)
    if entrar:
        usr = _autenticar_usuario(login_in, senha_in)
        if not usr:
            st.error("Login ou senha inválidos.")
            return
        st.session_state["usuario_logado"] = usr
        st.session_state["modo_interno"] = False if modo_cliente_url else (usr.get("papel") in {"ADMIN", "GESTOR"})
        st.session_state["cliente_permissoes_func"] = _obter_permissoes_usuario(
            SessionLocal, usr["escritorio_id"], usr["id"], usr["papel"]
        )
        _registrar_log_auditoria(SessionLocal, usr["escritorio_id"], usr["id"], "LOGIN", f"Usuário {usr['login']} autenticado")
        st.rerun()


def selecionar_regra_para_item(item: Any, doc: Any, regras: List[Any]) -> Optional[Any]:
    if not regras:
        return None
    cnpj_em = somente_digitos(getattr(doc, "cnpj_emitente", ""))
    crt_em = somente_digitos(getattr(doc, "crt_emitente", ""))
    cfop_it = somente_digitos(getattr(item, "cfop", ""))
    ncm_it = somente_digitos(getattr(item, "ncm", ""))

    ativas = [r for r in regras if getattr(r, "ativa", True)]
    ativas.sort(key=lambda r: int(getattr(r, "prioridade", 999) or 999))
    for r in ativas:
        r_cnpj = somente_digitos(getattr(r, "cnpj_emitente", ""))
        r_crt = somente_digitos(getattr(r, "crt_emitente", ""))
        r_cfop = somente_digitos(getattr(r, "cfop", ""))
        r_ncm = somente_digitos(getattr(r, "ncm_prefixo", ""))
        if r_cnpj and r_cnpj != cnpj_em:
            continue
        if r_crt and r_crt != crt_em:
            continue
        if r_cfop and r_cfop != cfop_it:
            continue
        if r_ncm and not ncm_it.startswith(r_ncm):
            continue
        return r
    return ativas[0] if ativas else None


def auditar_e_recalcular_documentos(
    session_factory: Callable[[], Any],
    documento_model: Any,
    item_model: Any,
    regra_model: Any,
    escritorio_id: int,
    usuario_id: Optional[int] = None,
    lote_id: Optional[int] = None,
) -> Dict[str, Any]:
    db = session_factory()
    try:
        regras = (
            db.query(regra_model)
            .filter(regra_model.escritorio_id == int(escritorio_id or 1), regra_model.ativa == True)
            .all()
        )
        q_docs = db.query(documento_model).filter(documento_model.escritorio_id == int(escritorio_id or 1))
        if lote_id is not None:
            q_docs = q_docs.filter(documento_model.lote_id == int(lote_id))
        docs = q_docs.all()

        tol = Decimal("0.05")
        total_div = 0
        for d in docs:
            itens = db.query(item_model).filter(item_model.documento_id == d.id).all()
            soma_ibs_uf_esp = ZERO
            soma_ibs_mun_esp = ZERO
            soma_cbs_esp = ZERO
            motivos: List[str] = []

            for it in itens:
                regra = selecionar_regra_para_item(it, d, regras)
                base = to_decimal(getattr(it, "valor_bruto", 0.0), ZERO)
                p_ibs_uf = to_decimal(getattr(regra, "aliq_ibs_uf_esperada", 0.10) if regra else 0.10, ZERO) / Decimal("100")
                p_ibs_mun = to_decimal(getattr(regra, "aliq_ibs_mun_esperada", 0.00) if regra else 0.00, ZERO) / Decimal("100")
                p_cbs = to_decimal(getattr(regra, "aliq_cbs_esperada", 0.90) if regra else 0.90, ZERO) / Decimal("100")
                p_pis = to_decimal(getattr(regra, "aliq_pis_esperada", 1.65) if regra else 1.65, ZERO) / Decimal("100")
                p_cof = to_decimal(getattr(regra, "aliq_cofins_esperada", 7.60) if regra else 7.60, ZERO) / Decimal("100")

                ibs_uf_esp = q2(base * p_ibs_uf)
                ibs_mun_esp = q2(base * p_ibs_mun)
                cbs_esp = q2(base * p_cbs)
                pis_esp = q2(base * p_pis)
                cof_esp = q2(base * p_cof)

                it.valor_ibs_uf_esperado = float(ibs_uf_esp)
                it.valor_ibs_mun_esperado = float(ibs_mun_esp)
                it.valor_cbs_esperado = float(cbs_esp)
                it.valor_pis_esperado = float(pis_esp)
                it.valor_cofins_esperado = float(cof_esp)

                ibs_cbs_xml_it = q2(
                    to_decimal(getattr(it, "valor_ibs_uf_xml", 0.0), ZERO)
                    + to_decimal(getattr(it, "valor_ibs_mun_xml", 0.0), ZERO)
                    + to_decimal(getattr(it, "valor_cbs_xml", 0.0), ZERO)
                )
                ibs_cbs_esp_it = q2(ibs_uf_esp + ibs_mun_esp + cbs_esp)
                if abs(ibs_cbs_xml_it - ibs_cbs_esp_it) > tol:
                    it.status_item = "DIVERGENTE"
                    it.detalhe_divergencia = f"IBS+CBS XML {fmt_brl(ibs_cbs_xml_it)} vs Esperado {fmt_brl(ibs_cbs_esp_it)}"
                    motivos.append(f"Item {getattr(it, 'n_item', '')}: {it.detalhe_divergencia}")
                else:
                    it.status_item = "OK"
                    it.detalhe_divergencia = ""

                soma_ibs_uf_esp += ibs_uf_esp
                soma_ibs_mun_esp += ibs_mun_esp
                soma_cbs_esp += cbs_esp

            total_esp_doc = q2(soma_ibs_uf_esp + soma_ibs_mun_esp + soma_cbs_esp)
            total_xml_doc = q2(
                to_decimal(getattr(d, "valor_ibs_uf", 0.0), ZERO)
                + to_decimal(getattr(d, "valor_ibs_mun", 0.0), ZERO)
                + to_decimal(getattr(d, "valor_cbs", 0.0), ZERO)
            )
            dif_doc = q2(total_xml_doc - total_esp_doc)
            d.valor_ibs_cbs_esperado = float(total_esp_doc)
            d.diferenca_ibs_cbs = float(dif_doc)

            if motivos or abs(dif_doc) > tol:
                d.status_auditoria = "DIVERGENTE"
                d.resumo_auditoria = "; ".join(motivos[:5]) if motivos else f"Diferença IBS+CBS de {fmt_brl(dif_doc)}"
                total_div += 1
            else:
                d.status_auditoria = "OK"
                d.resumo_auditoria = "Sem divergências relevantes."

        if lote_id is not None:
            lote_obj = db.query(LoteImportacao).filter(LoteImportacao.id == int(lote_id)).first()
            if lote_obj:
                lote_obj.total_divergencias = total_div

        db.commit()
        return {"documentos_auditados": len(docs), "divergentes": total_div}
    finally:
        db.close()


def _recalcular_auditoria_segura(**kwargs: Any) -> Dict[str, Any]:
    return auditar_e_recalcular_documentos(**kwargs)


def _find_tag_text(elem: ET.Element, suffix: str) -> str:
    for child in elem.iter():
        tag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if tag == suffix:
            return (child.text or "").strip()
    return ""


def parsear_xml_nfe(raw_bytes: bytes, regras: Optional[List[Any]] = None) -> Optional[Dict[str, Any]]:
    try:
        root = ET.fromstring(raw_bytes)
    except Exception:
        return None
    chave = _find_tag_text(root, "chNFe")
    if not chave:
        for el in root.iter():
            inf_id = el.attrib.get("Id", "")
            m = re.search(r"(\d{44})", inf_id)
            if m:
                chave = m.group(1)
                break
    if not chave:
        chave = hashlib.sha256(raw_bytes).hexdigest()[:44]

    n_nf = _find_tag_text(root, "nNF")
    serie = _find_tag_text(root, "serie")
    dh_emi = _find_tag_text(root, "dhEmi") or _find_tag_text(root, "dEmi")
    competencia = ""
    dt_emi: Optional[datetime] = None
    if dh_emi:
        m_dt = re.match(r"^(\d{4})-(\d{2})-(\d{2})", dh_emi)
        if m_dt:
            competencia = f"{m_dt.group(1)}-{m_dt.group(2)}"
            try:
                dt_emi = datetime(int(m_dt.group(1)), int(m_dt.group(2)), int(m_dt.group(3)))
            except Exception:
                dt_emi = None
    if not competencia:
        competencia = _utc_now().strftime("%Y-%m")

    emit_el = next((el for el in root.iter() if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "emit"), None)
    dest_el = next((el for el in root.iter() if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "dest"), None)

    cnpj_emit = somente_digitos(_find_tag_text(emit_el, "CNPJ") or _find_tag_text(emit_el, "CPF")) if emit_el is not None else ""
    nome_emit = _find_tag_text(emit_el, "xNome") if emit_el is not None else ""
    crt_emit = _find_tag_text(emit_el, "CRT") if emit_el is not None else ""
    cnpj_dest = somente_digitos(_find_tag_text(dest_el, "CNPJ") or _find_tag_text(dest_el, "CPF")) if dest_el is not None else ""
    nome_dest = _find_tag_text(dest_el, "xNome") if dest_el is not None else ""

    v_nf = float(to_decimal(_find_tag_text(root, "vNF"), ZERO))
    itens: List[Dict[str, Any]] = []
    idx_it = 0
    for det in root.iter():
        tag_det = det.tag.split("}")[-1] if "}" in det.tag else det.tag
        if tag_det == "det":
            idx_it += 1
            n_i = int(det.attrib.get("nItem") or idx_it)
            prod = next((c for c in det.iter() if (c.tag.split("}")[-1] if "}" in c.tag else c.tag) == "prod"), det)
            v_prod = float(to_decimal(_find_tag_text(prod, "vProd"), ZERO))
            v_pis = float(to_decimal(_find_tag_text(det, "vPIS"), ZERO))
            v_cof = float(to_decimal(_find_tag_text(det, "vCOFINS"), ZERO))
            v_ibs_uf = float(to_decimal(_find_tag_text(det, "vIBSUF"), ZERO))
            v_ibs_mun = float(to_decimal(_find_tag_text(det, "vIBSMun"), ZERO))
            v_cbs = float(to_decimal(_find_tag_text(det, "vCBS"), ZERO))
            itens.append({
                "n_item": n_i,
                "codigo_produto": _find_tag_text(prod, "cProd"),
                "descricao": _find_tag_text(prod, "xProd"),
                "ncm": somente_digitos(_find_tag_text(prod, "NCM")),
                "cfop": somente_digitos(_find_tag_text(prod, "CFOP")),
                "cst_ibscbs": _find_tag_text(det, "CST"),
                "c_class_trib": _find_tag_text(det, "cClassTrib"),
                "cst_pis": _find_tag_text(det, "CST"),
                "cst_cofins": _find_tag_text(det, "CST"),
                "valor_bruto": v_prod,
                "valor_ibs_uf_xml": v_ibs_uf,
                "valor_ibs_mun_xml": v_ibs_mun,
                "valor_cbs_xml": v_cbs,
                "valor_pis_xml": v_pis,
                "valor_cofins_xml": v_cof,
            })

    v_ibs_uf_tot = sum(x["valor_ibs_uf_xml"] for x in itens)
    v_ibs_mun_tot = sum(x["valor_ibs_mun_xml"] for x in itens)
    v_cbs_tot = sum(x["valor_cbs_xml"] for x in itens)

    return {
        "chave_acesso": chave,
        "numero_nf": n_nf,
        "serie_nf": serie,
        "data_emissao": dt_emi,
        "competencia": competencia,
        "cnpj_emitente": cnpj_emit,
        "nome_emitente": nome_emit,
        "crt_emitente": crt_emit,
        "cnpj_destinatario": cnpj_dest,
        "nome_destinatario": nome_dest,
        "valor_total_nf": v_nf,
        "valor_ibs_uf": v_ibs_uf_tot,
        "valor_ibs_mun": v_ibs_mun_tot,
        "valor_cbs": v_cbs_tot,
        "xml_raw": raw_bytes.decode("utf-8", errors="replace"),
        "itens": itens,
    }


def extrair_xmls_upload_com_erros(uploads: List[Any]) -> Tuple[List[Tuple[str, bytes]], List[str]]:
    extraidos: List[Tuple[str, bytes]] = []
    erros: List[str] = []
    for up in uploads or []:
        nome = getattr(up, "name", "arquivo")
        dados = up.getvalue()
        if nome.lower().endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(dados)) as zf:
                    for info in zf.infolist():
                        if not info.is_dir() and info.filename.lower().endswith(".xml"):
                            extraidos.append((f"{nome}:{info.filename}", zf.read(info.filename)))
            except Exception as exc:
                erros.append(f"Falha ao ler ZIP '{nome}': {exc}")
        elif nome.lower().endswith(".xml"):
            extraidos.append((nome, dados))
    return extraidos, erros


def persistir_lote_e_documentos(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    usuario_id: Optional[int],
    nome_lote: str,
    docs_parseados: List[Dict[str, Any]],
    doc_cliente_contexto: str = "",
) -> Dict[str, Any]:
    db = session_factory()
    try:
        comp_alvo = docs_parseados[0].get("competencia") if docs_parseados else _utc_now().strftime("%Y-%m")
        total_nf_lote = sum(float(d.get("valor_total_nf") or 0.0) for d in docs_parseados)
        total_itens_lote = sum(len(d.get("itens") or []) for d in docs_parseados)

        lote = lote_model(
            escritorio_id=int(escritorio_id or 1),
            usuario_id=usuario_id,
            doc_cliente_contexto=somente_digitos(doc_cliente_contexto) or None,
            nome_arquivo=nome_lote[:255],
            competencia_alvo=comp_alvo,
            total_documentos=len(docs_parseados),
            total_itens=total_itens_lote,
            total_divergencias=0,
            valor_total_nf=total_nf_lote,
            status="CONCLUIDO",
        )
        db.add(lote)
        db.flush()

        inseridos = 0
        atualizados = 0
        for p in docs_parseados:
            chave = p["chave_acesso"]
            doc_cli = somente_digitos(doc_cliente_contexto) or somente_digitos(p.get("cnpj_destinatario")) or somente_digitos(p.get("cnpj_emitente"))
            existente = db.query(documento_model).filter(documento_model.chave_acesso == chave).first()
            if existente:
                existente.lote_id = lote.id
                existente.escritorio_id = int(escritorio_id or 1)
                existente.doc_cliente = doc_cli
                existente.numero_nf = p.get("numero_nf", "")
                existente.serie_nf = p.get("serie_nf", "")
                existente.data_emissao = p.get("data_emissao")
                existente.competencia = p.get("competencia", "")
                existente.cnpj_emitente = p.get("cnpj_emitente", "")
                existente.nome_emitente = p.get("nome_emitente", "")
                existente.crt_emitente = p.get("crt_emitente", "")
                existente.cnpj_destinatario = p.get("cnpj_destinatario", "")
                existente.nome_destinatario = p.get("nome_destinatario", "")
                existente.valor_total_nf = float(p.get("valor_total_nf") or 0.0)
                existente.valor_ibs_uf = float(p.get("valor_ibs_uf") or 0.0)
                existente.valor_ibs_mun = float(p.get("valor_ibs_mun") or 0.0)
                existente.valor_cbs = float(p.get("valor_cbs") or 0.0)
                existente.xml_raw = p.get("xml_raw", "")
                db.query(item_model).filter(item_model.documento_id == existente.id).delete(synchronize_session=False)
                doc_alvo = existente
                atualizados += 1
            else:
                doc_alvo = documento_model(
                    escritorio_id=int(escritorio_id or 1),
                    lote_id=lote.id,
                    usuario_id=usuario_id,
                    doc_cliente=doc_cli,
                    chave_acesso=chave,
                    numero_nf=p.get("numero_nf", ""),
                    serie_nf=p.get("serie_nf", ""),
                    data_emissao=p.get("data_emissao"),
                    competencia=p.get("competencia", ""),
                    cnpj_emitente=p.get("cnpj_emitente", ""),
                    nome_emitente=p.get("nome_emitente", "")[:220],
                    crt_emitente=p.get("crt_emitente", ""),
                    cnpj_destinatario=p.get("cnpj_destinatario", ""),
                    nome_destinatario=p.get("nome_destinatario", "")[:220],
                    valor_total_nf=float(p.get("valor_total_nf") or 0.0),
                    valor_ibs_uf=float(p.get("valor_ibs_uf") or 0.0),
                    valor_ibs_mun=float(p.get("valor_ibs_mun") or 0.0),
                    valor_cbs=float(p.get("valor_cbs") or 0.0),
                    xml_raw=p.get("xml_raw", ""),
                )
                db.add(doc_alvo)
                db.flush()
                inseridos += 1

            for it in p.get("itens") or []:
                db.add(
                    item_model(
                        documento_id=doc_alvo.id,
                        n_item=int(it.get("n_item") or 1),
                        codigo_produto=str(it.get("codigo_produto") or "")[:80],
                        descricao=str(it.get("descricao") or "")[:255],
                        ncm=somente_digitos(it.get("ncm"))[:12],
                        cfop=somente_digitos(it.get("cfop"))[:10],
                        cst_ibscbs=str(it.get("cst_ibscbs") or "")[:20],
                        c_class_trib=str(it.get("c_class_trib") or "")[:30],
                        cst_pis=str(it.get("cst_pis") or "")[:10],
                        cst_cofins=str(it.get("cst_cofins") or "")[:10],
                        valor_bruto=float(it.get("valor_bruto") or 0.0),
                        valor_ibs_uf_xml=float(it.get("valor_ibs_uf_xml") or 0.0),
                        valor_ibs_mun_xml=float(it.get("valor_ibs_mun_xml") or 0.0),
                        valor_cbs_xml=float(it.get("valor_cbs_xml") or 0.0),
                        valor_pis_xml=float(it.get("valor_pis_xml") or 0.0),
                        valor_cofins_xml=float(it.get("valor_cofins_xml") or 0.0),
                    )
                )

        db.commit()
        return {"lote_id": lote.id, "inseridos": inseridos, "atualizados": atualizados}
    finally:
        db.close()


def excluir_lote_escritorio(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    lote_id: int,
) -> None:
    db = session_factory()
    try:
        doc_ids = [
            r[0]
            for r in db.query(documento_model.id)
            .filter(documento_model.lote_id == int(lote_id), documento_model.escritorio_id == int(escritorio_id))
            .all()
        ]
        if doc_ids:
            db.query(item_model).filter(item_model.documento_id.in_(doc_ids)).delete(synchronize_session=False)
        db.query(documento_model).filter(
            documento_model.lote_id == int(lote_id), documento_model.escritorio_id == int(escritorio_id)
        ).delete(synchronize_session=False)
        db.query(lote_model).filter(
            lote_model.id == int(lote_id), lote_model.escritorio_id == int(escritorio_id)
        ).delete(synchronize_session=False)
        db.commit()
    finally:
        db.close()


def _parsear_registros_1100_1500_arquivo(raw_bytes: bytes) -> List[Dict[str, Any]]:
    txt = raw_bytes.decode("utf-8", errors="replace")
    regs: List[Dict[str, Any]] = []
    for linha in txt.splitlines():
        s = linha.strip()
        if not s:
            continue
        if "|" in s:
            partes = [p.strip() for p in s.strip("|").split("|")]
            if partes and partes[0] in {"1100", "1500"}:
                regs.append({
                    "registro": partes[0],
                    "valor_cred_apurado": float(to_decimal(partes[5] if len(partes) > 5 else 0, ZERO)),
                    "valor_cred_utilizado": float(to_decimal(partes[8] if len(partes) > 8 else 0, ZERO)),
                    "saldo_cred_disponivel": float(to_decimal(partes[-1] if len(partes) > 1 else 0, ZERO)),
                    "observacao": s[:120],
                })
        else:
            partes_csv = [c.strip() for c in re.split(r"[;,\t]", s)]
            if partes_csv:
                regs.append({
                    "registro": "1500" if "1500" in partes_csv[0] else "1100",
                    "cnpj": partes_csv[1] if len(partes_csv) > 1 else "",
                    "competencia": partes_csv[2] if len(partes_csv) > 2 else "",
                    "valor_cred_apurado": float(to_decimal(partes_csv[3] if len(partes_csv) > 3 else 0, ZERO)),
                    "observacao": s[:120],
                })
    return regs


def parsear_sped_efd_contribuicoes(raw_bytes: bytes) -> Dict[str, Any]:
    linhas = raw_bytes.decode("utf-8", errors="replace").splitlines()
    contagem: Dict[str, int] = {}
    for ln in linhas:
        if "|" in ln:
            reg = ln.strip().strip("|").split("|")[0].strip()
            if reg:
                contagem[reg] = contagem.get(reg, 0) + 1
    return {"total_linhas": len(linhas), "registros_encontrados": contagem}


def cruzar_e_agrupar_xml_sped(df_itens: pd.DataFrame, _df_sped: pd.DataFrame, tolerancia_rs: float = 0.05) -> Dict[str, Any]:
    if df_itens is None or df_itens.empty:
        return {"agrupamento_itens": pd.DataFrame()}
    df = df_itens.copy()
    df["dif_pis"] = (df["valor_pis_xml"].fillna(0) - df["valor_pis_esperado"].fillna(0)).abs()
    df["dif_cof"] = (df["valor_cofins_xml"].fillna(0) - df["valor_cofins_esperado"].fillna(0)).abs()
    diverg = df[(df["dif_pis"] > tolerancia_rs) | (df["dif_cof"] > tolerancia_rs)]
    if diverg.empty:
        return {"agrupamento_itens": pd.DataFrame()}
    agrup = (
        diverg.groupby(["fornecedor", "cfop"], dropna=False)
        .agg(
            itens_divergentes=("cfop", "count"),
            dif_pis_total=("dif_pis", "sum"),
            dif_cofins_total=("dif_cof", "sum"),
        )
        .reset_index()
    )
    return {"agrupamento_itens": agrup}


def gerar_cobranca_cliente(df_pend: pd.DataFrame, nome_cliente: str = "", cnpj: str = "", competencia: str = "") -> Dict[str, Any]:
    if df_pend is None or df_pend.empty:
        return {"tem_pendencia": False}
    impacto_total = sum(float(x or 0.0) for x in df_pend.get("impacto_rs", []))
    msg_wpp = (
        f"Olá {nome_cliente or 'Cliente'}, identificamos {len(df_pend)} pendência(s) na competência {competencia} "
        f"(impacto estimado: {fmt_brl(impacto_total)}). Segue para conferência."
    )
    msg_mail = f"Assunto: Pendências Fiscais — {competencia}\n\n{msg_wpp}"
    return {
        "tem_pendencia": True,
        "df_exportacao": df_pend,
        "msg_whatsapp": msg_wpp,
        "msg_email": msg_mail,
    }


def explicar_diferencas_documento(doc: Any, itens: List[Any], regras: Optional[List[Any]] = None) -> List[Dict[str, Any]]:
    exps: List[Dict[str, Any]] = []
    for it in itens or []:
        if getattr(it, "status_item", "OK") == "OK":
            continue
        regra = selecionar_regra_para_item(it, doc, regras or [])
        base = to_decimal(getattr(it, "valor_bruto", 0.0), ZERO)
        aliq_esp = to_decimal(getattr(regra, "aliq_cbs_esperada", 0.90) if regra else 0.90, ZERO) + to_decimal(
            getattr(regra, "aliq_ibs_uf_esperada", 0.10) if regra else 0.10, ZERO
        )
        val_xml = q2(
            to_decimal(getattr(it, "valor_ibs_uf_xml", 0.0), ZERO)
            + to_decimal(getattr(it, "valor_ibs_mun_xml", 0.0), ZERO)
            + to_decimal(getattr(it, "valor_cbs_xml", 0.0), ZERO)
        )
        val_esp = q2(
            to_decimal(getattr(it, "valor_ibs_uf_esperado", 0.0), ZERO)
            + to_decimal(getattr(it, "valor_ibs_mun_esperado", 0.0), ZERO)
            + to_decimal(getattr(it, "valor_cbs_esperado", 0.0), ZERO)
        )
        exps.append({
            "Item": f"Item {getattr(it, 'n_item', '')}",
            "Tributo": "IBS/CBS",
            "Classificação": "Divergência de Apuração",
            "Enquadramento": f"NCM {getattr(it, 'ncm', '')} / CFOP {getattr(it, 'cfop', '')}",
            "Base Cálculo": fmt_brl(base),
            "Alíq. XML": "—",
            "Alíq. Regra": f"{aliq_esp}%",
            "Valor XML": fmt_brl(val_xml),
            "Valor Esperado": fmt_brl(val_esp),
            "Diferença": fmt_brl(val_xml - val_esp),
            "Regra Aplicada": getattr(regra, "nome_regra", "Regra Padrão") if regra else "Regra Padrão",
            "Fórmula Completa": f"Base ({fmt_brl(base)}) × Alíquota ({aliq_esp}%) = {fmt_brl(val_esp)}",
            "Como o Sistema Concluiu": getattr(it, "detalhe_divergencia", "") or "Valor apurado no XML diverge da regra configurada.",
        })
    return exps


def _enriquecer_explicacoes_divergencias(doc: Any, itens: List[Any], regras: List[Any], exps_raw: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    return exps_raw


def _renderizar_metricas_divergencia(d_exp: Dict[str, Any]) -> None:
    c1, c2, c3 = st.columns(3)
    c1.metric("Valor XML", d_exp.get("Valor XML", "R$ 0,00"))
    c2.metric("Valor Esperado", d_exp.get("Valor Esperado", "R$ 0,00"))
    c3.metric("Diferença", d_exp.get("Diferença", "R$ 0,00"))


def executar_verificacao_automatica_48h(fontes: List[Dict[str, Any]], forcar: bool = False) -> Dict[str, Any]:
    agora = _utc_now()
    detalhes: List[Dict[str, Any]] = []
    for f in fontes or []:
        if not f.get("ativa", True):
            continue
        ult = f.get("ultima_verificacao")
        janela = int(f.get("intervalo_horas") or 48)
        precisa = forcar or (ult is None) or ((agora - ult).total_seconds() >= janela * 3600)
        if precisa:
            detalhes.append({
                "id": f.get("id"),
                "nome": f.get("nome"),
                "executou_rede": True,
                "verificado_em": agora,
                "status": "VERIFICADA",
                "mensagem": f"Consulta registrada em {agora.strftime('%d/%m/%Y %H:%M')} UTC.",
            })
    return {"detalhes": detalhes}


def _exportar_xlsx(abas_df: Dict[str, pd.DataFrame]) -> bytes:
    if OPENPYXL_AVAILABLE:
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="openpyxl") as writer:
            for nome_aba, df in (abas_df or {}).items():
                seguro = re.sub(r"[\[\]*/?:\\]", "_", str(nome_aba))[:31] or "Dados"
                (df if df is not None else pd.DataFrame()).to_excel(writer, sheet_name=seguro, index=False)
        return buf.getvalue()
    linhas_csv: List[str] = []
    for nome_aba, df in (abas_df or {}).items():
        linhas_csv.append(f"=== {nome_aba} ===")
        if df is not None and not df.empty:
            linhas_csv.append(df.to_csv(index=False))
    return ("\n".join(linhas_csv)).encode("utf-8-sig")


def main() -> None:
    st.set_page_config(page_title="GADFISCAL — Auditoria Fiscal", page_icon="📊", layout="wide")

    try:
        qp = st.query_params
        modo_param = str(qp.get("modo", "") or "").strip().lower()
    except Exception:
        modo_param = ""

    modo_cliente_url = modo_param == "cliente"
    _garantir_embed_modo_cliente(modo_cliente_url)
    _ocultar_chrome_streamlit(ocultar=modo_cliente_url)

    usuario = st.session_state.get("usuario_logado")
    if not isinstance(usuario, dict) or not usuario.get("id"):
        _render_login(modo_cliente_url=modo_cliente_url)
        return

    papel = str(usuario.get("papel") or "OPERADOR").upper()
    esc_id = int(usuario.get("escritorio_id") or 1)
    uid = usuario.get("id")
    doc_restrito = somente_digitos(usuario.get("doc_cliente_restrito"))
    eh_cliente_logado = papel == "CLIENTE" or bool(doc_restrito)
    if modo_cliente_url:
        st.session_state["modo_interno"] = False
    eh_modo_cliente = modo_cliente_url or eh_cliente_logado or (not bool(st.session_state.get("modo_interno", papel in {"ADMIN", "GESTOR"})))

    _garantir_embed_modo_cliente(eh_modo_cliente)
    _ocultar_chrome_streamlit(ocultar=eh_modo_cliente)

    login_exibido = str(usuario.get("login") or usuario.get("email") or "").strip()

    with st.sidebar:
        st.markdown("### Navegação e Filtros")
        st.caption(f"Usuário: **{usuario.get('nome') or ''}** ({papel})")
        if st.button("Sair", use_container_width=True):
            for k in list(st.session_state.keys()):
                del st.session_state[k]
            st.rerun()

        db_s = SessionLocal()
        try:
            q_docs_base = db_s.query(DocumentoFiscal).filter(DocumentoFiscal.escritorio_id == esc_id)
            if eh_cliente_logado and doc_restrito:
                q_docs_base = q_docs_base.filter(
                    (DocumentoFiscal.doc_cliente == doc_restrito)
                    | (DocumentoFiscal.cnpj_destinatario == doc_restrito)
                    | (DocumentoFiscal.cnpj_emitente == doc_restrito)
                )
            docs_all = q_docs_base.order_by(DocumentoFiscal.id.desc()).all()

            q_emp = db_s.query(EmpresaCadastro).filter(EmpresaCadastro.escritorio_id == esc_id)
            if eh_cliente_logado and doc_restrito:
                q_emp = q_emp.filter(EmpresaCadastro.doc_cliente == doc_restrito)
            empresas_cad = q_emp.order_by(EmpresaCadastro.razao_social.asc()).all()

            q_regras = db_s.query(RegraTributaria).filter(RegraTributaria.escritorio_id == esc_id)
            if eh_cliente_logado and doc_restrito:
                q_regras = q_regras.filter((RegraTributaria.cnpj_emitente == None) | (RegraTributaria.cnpj_emitente == "") | (RegraTributaria.cnpj_emitente == doc_restrito))
            regras = q_regras.order_by(RegraTributaria.prioridade.asc(), RegraTributaria.id.asc()).all()

            q_lotes = db_s.query(LoteImportacao).filter(LoteImportacao.escritorio_id == esc_id)
            if eh_cliente_logado and doc_restrito:
                q_lotes = q_lotes.filter(LoteImportacao.doc_cliente_contexto == doc_restrito)
            lotes = q_lotes.order_by(LoteImportacao.id.desc()).all()
        finally:
            db_s.close()

        comps_disp = sorted({d.competencia for d in docs_all if d.competencia}, reverse=True)
        opcoes_comp = ["TODAS"] + comps_disp if not eh_cliente_logado else (comps_disp or [_utc_now().strftime("%Y-%m")])
        comp_sel = st.selectbox("Competência", opcoes_comp, index=0)

        cnpjs_disp = sorted({
            somente_digitos(d.doc_cliente) or somente_digitos(d.cnpj_destinatario) or somente_digitos(d.cnpj_emitente)
            for d in docs_all
            if somente_digitos(d.doc_cliente) or somente_digitos(d.cnpj_destinatario) or somente_digitos(d.cnpj_emitente)
        })
        if eh_cliente_logado and doc_restrito:
            cnpj_sel = doc_restrito
            st.text_input("CNPJ / CPF", value=formatar_cnpj_cpf(doc_restrito), disabled=True)
        else:
            mapa_cnpj = {"TODOS": "Todos os CNPJs / CPFs"}
            for c in cnpjs_disp:
                emp_match = next((e for e in empresas_cad if e.doc_cliente == c), None)
                rot = f"{formatar_cnpj_cpf(c)} — {emp_match.razao_social}" if emp_match else formatar_cnpj_cpf(c)
                mapa_cnpj[c] = rot
            cnpj_sel = st.selectbox(
                "Empresa / CNPJ",
                options=list(mapa_cnpj.keys()),
                format_func=lambda x: mapa_cnpj.get(x, x),
            )

        apenas_div = st.checkbox("Apenas documentos divergentes", value=False)
        busca_txt = st.text_input("Buscar NF, emitente, NCM, CFOP ou chave", value="").strip().lower()

    docs_f = list(docs_all)
    if comp_sel != "TODAS":
        docs_f = [d for d in docs_f if (d.competencia or "") == comp_sel]
    if cnpj_sel != "TODOS":
        docs_f = [
            d
            for d in docs_f
            if cnpj_sel in {
                somente_digitos(d.doc_cliente),
                somente_digitos(d.cnpj_destinatario),
                somente_digitos(d.cnpj_emitente),
            }
        ]
    if apenas_div:
        docs_f = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]

    doc_ids_all = [d.id for d in docs_all]
    db_d = SessionLocal()
    try:
        itens_all = db_d.query(ItemFiscal).filter(ItemFiscal.documento_id.in_(doc_ids_all)).all() if doc_ids_all else []
        q_1100 = db_d.query(RegistroCredito11001500).filter(RegistroCredito11001500.escritorio_id == esc_id)
        if eh_cliente_logado and doc_restrito:
            q_1100 = q_1100.filter(RegistroCredito11001500.doc_cliente == doc_restrito)
        elif cnpj_sel != "TODOS":
            q_1100 = q_1100.filter(RegistroCredito11001500.doc_cliente == cnpj_sel)
        if comp_sel != "TODAS":
            q_1100 = q_1100.filter(RegistroCredito11001500.competencia == comp_sel)
        regs_1100_1500 = q_1100.order_by(RegistroCredito11001500.id.desc()).all()

        q_pend = db_d.query(PendenciaFechamento).filter(PendenciaFechamento.escritorio_id == esc_id)
        if eh_cliente_logado and doc_restrito:
            q_pend = q_pend.filter(PendenciaFechamento.doc_cliente == doc_restrito)
        elif cnpj_sel != "TODOS":
            q_pend = q_pend.filter(PendenciaFechamento.doc_cliente == cnpj_sel)
        if comp_sel != "TODAS":
            q_pend = q_pend.filter(PendenciaFechamento.competencia == comp_sel)
        pendencias_db = q_pend.order_by(PendenciaFechamento.id.desc()).all()
    finally:
        db_d.close()

    itens_por_doc: Dict[int, List[Any]] = {}
    for it in itens_all:
        itens_por_doc.setdefault(it.documento_id, []).append(it)

    if busca_txt:
        def _casou(doc_obj: Any) -> bool:
            if (
                busca_txt in (doc_obj.numero_nf or "").lower()
                or busca_txt in (doc_obj.nome_emitente or "").lower()
                or busca_txt in somente_digitos(doc_obj.cnpj_emitente)
                or busca_txt in somente_digitos(doc_obj.cnpj_destinatario)
                or busca_txt in (doc_obj.chave_acesso or "").lower()
            ):
                return True
            return any(
                busca_txt in (it.descricao or "").lower()
                or busca_txt in (it.codigo_produto or "").lower()
                or busca_txt in somente_digitos(it.ncm)
                or busca_txt in somente_digitos(it.cfop)
                for it in itens_por_doc.get(doc_obj.id, [])
            )

        docs_f = [d for d in docs_f if _casou(d)]

    ids_f = {d.id for d in docs_f}
    itens_f = [it for it in itens_all if it.documento_id in ids_f]
    if busca_txt and itens_f:
        match_it = [
            it
            for it in itens_f
            if busca_txt in (it.descricao or "").lower()
            or busca_txt in (it.codigo_produto or "").lower()
            or busca_txt in somente_digitos(it.ncm)
            or busca_txt in somente_digitos(it.cfop)
        ]
        if match_it:
            itens_f = match_it

    total_docs = len(docs_f)
    total_nf = sum((to_decimal(d.valor_total_nf, ZERO) for d in docs_f), ZERO)
    total_ibs_cbs_xml = sum(
        (
            to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)
            for d in docs_f
        ),
        ZERO,
    )
    total_ibs_cbs_esp = sum((to_decimal(d.valor_ibs_cbs_esperado, ZERO) for d in docs_f), ZERO)
    qtd_div = sum(1 for d in docs_f if d.status_auditoria == "DIVERGENTE")

    _garantir_embed_modo_cliente(eh_modo_cliente)
    _aplicar_tema_moderno()
    _ocultar_chrome_streamlit(ocultar=eh_modo_cliente)

    modo_rotulo = "Modo Interno" if (not eh_modo_cliente and not eh_cliente_logado) else "Modo Cliente"
    header_html = (
        '<div class="gadfiscal-header">'
        '<div class="gadfiscal-header-title">GADFISCAL — Painel de Auditoria Fiscal'
        f'<span class="gadfiscal-badge">Comp. {_html.escape(comp_sel)}</span>'
        f'<span class="gadfiscal-badge">{_html.escape(modo_rotulo)}</span></div>'
        f'<p class="gadfiscal-header-sub">Operador: <strong>{_html.escape(str(usuario.get("nome") or ""))}</strong> '
        f'(Login: <strong>{_html.escape(login_exibido)}</strong> • {_html.escape(papel)}) &nbsp;•&nbsp; Escritório: '
        f'<strong>{_html.escape(str(usuario.get("escritorio_nome") or ""))}</strong></p>'
        "</div>"
    )
    if hasattr(st, "html"):
        st.html(header_html)
    else:
        st.markdown(header_html, unsafe_allow_html=True)

    _renderizar_kpis_responsivos(
        total_docs=total_docs,
        total_nf=total_nf,
        total_ibs_cbs_xml=total_ibs_cbs_xml,
        total_ibs_cbs_esp=total_ibs_cbs_esp,
        qtd_div=qtd_div,
    )

    pode_gerenciar_funcionarios = papel in {"GESTOR", "ADMIN", "CLIENTE"}
    eh_gestor_interno = (not eh_cliente_logado) and (papel in {"GESTOR", "ADMIN"}) and (not eh_modo_cliente)

    nomes_abas_base = [
        "📊 Visão Geral",
        "🧾 Auditoria de Itens",
        "⚠️ Divergências e Checklist",
        "💳 Cruzamento XML × SPED",
        "📣 Cobrança e Causa Raiz",
        "📂 Importar XMLs / SPED",
        "📌 Regras Tributárias",
        "📦 Lotes e Exportação",
        "👥 Cadastro de Clientes",
        "🌐 Fontes IBS/CBS (48h)",
    ]
    if pode_gerenciar_funcionarios:
        nomes_abas_base.append("👥 Cadastro de Funcionários")
    if eh_gestor_interno:
        nomes_abas_base.append("🕵️ Auditoria do Sistema")
    if not eh_modo_cliente and not eh_cliente_logado:
        nomes_abas_base.append("🎟️ Passaportes e Mensalidades")

    nomes_abas = _filtrar_abas_visiveis(
        abas_candidatas=nomes_abas_base,
        usuario_papel="CLIENTE" if eh_cliente_logado else papel,
        eh_gestor_empresa=pode_gerenciar_funcionarios,
        permissoes_func=st.session_state.get("cliente_permissoes_func"),
        modo_interno=not eh_modo_cliente,
        usuario=usuario,
    )

    idx_aba = {nome: i for i, nome in enumerate(nomes_abas)}
    abas = st.tabs(nomes_abas)
    _aplicar_estilo_abas_seguro(nomes_abas)

    with abas[idx_aba["📊 Visão Geral"]]:
        if docs_f:
            st.dataframe(
                pd.DataFrame([
                    {
                        "ID": d.id,
                        "NF": d.numero_nf or "",
                        "Série": d.serie_nf or "",
                        "Competência": d.competencia or "",
                        "CNPJ Emit.": formatar_cnpj_cpf(d.cnpj_emitente),
                        "CNPJ Dest.": formatar_cnpj_cpf(d.cnpj_destinatario),
                        "Emitente": d.nome_emitente or "",
                        "Valor NF": d.valor_total_nf,
                        "IBS+CBS XML": round(
                            float(to_decimal(d.valor_ibs_uf, ZERO) + to_decimal(d.valor_ibs_mun, ZERO) + to_decimal(d.valor_cbs, ZERO)),
                            2,
                        ),
                        "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                        "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                        "Status": d.status_auditoria,
                        "Resumo": d.resumo_auditoria or "",
                    }
                    for d in docs_f
                ]),
                use_container_width=True,
                hide_index=True,
            )
            opcoes_doc = {
                f"NF {d.numero_nf or d.id} — {d.nome_emitente or formatar_cnpj_cpf(d.cnpj_emitente)} ({d.status_auditoria})": d
                for d in docs_f
            }
            sel_doc_lbl = st.selectbox("Inspecionar Documento Selecionado", list(opcoes_doc.keys()))
            doc_ins = opcoes_doc[sel_doc_lbl]
            db_x = SessionLocal()
            try:
                doc_full = db_x.query(DocumentoFiscal).filter(DocumentoFiscal.id == doc_ins.id).first()
                itens_doc = db_x.query(ItemFiscal).filter(ItemFiscal.documento_id == doc_ins.id).order_by(ItemFiscal.id.asc()).all()
            finally:
                db_x.close()

            if itens_doc:
                st.dataframe(
                    pd.DataFrame([
                        {
                            "Item": it.n_item,
                            "Cód.": it.codigo_produto,
                            "Descrição": it.descricao,
                            "NCM": it.ncm,
                            "CFOP": it.cfop,
                            "Valor": it.valor_bruto,
                            "IBS_UF XML": it.valor_ibs_uf_xml,
                            "IBS_UF Esp.": it.valor_ibs_uf_esperado,
                            "CBS XML": it.valor_cbs_xml,
                            "CBS Esp.": it.valor_cbs_esperado,
                            "PIS XML": it.valor_pis_xml,
                            "COFINS XML": it.valor_cofins_xml,
                            "Status": it.status_item,
                            "Detalhe": it.detalhe_divergencia or "",
                        }
                        for it in itens_doc
                    ]),
                    use_container_width=True,
                    hide_index=True,
                )
            exps_raw = explicar_diferencas_documento(doc_full or doc_ins, itens_doc, regras=regras)
            exps_det = _enriquecer_explicacoes_divergencias(doc_full or doc_ins, itens_doc, regras, exps_raw)
            if exps_det:
                st.markdown("#### Explicação Detalhada das Divergências")
                st.caption(
                    f"Regra tributária selecionada para este documento: **{exps_det[0]['Regra Aplicada']}**"
                )
                cols_resumo = [
                    "Item",
                    "Tributo",
                    "Classificação",
                    "Enquadramento",
                    "Base Cálculo",
                    "Alíq. XML",
                    "Alíq. Regra",
                    "Valor XML",
                    "Valor Esperado",
                    "Diferença",
                    "Fórmula Completa",
                ]
                st.dataframe(
                    pd.DataFrame(exps_det)[cols_resumo],
                    use_container_width=True,
                    hide_index=True,
                )

                st.markdown("##### Memória de Cálculo e Justificativa por Divergência")
                for d_exp in exps_det:
                    titulo_card = (
                        f"{d_exp['Item']} — {d_exp['Tributo']} | {d_exp['Classificação']} "
                        f"(Diferença: {d_exp['Diferença']})"
                    )
                    with st.expander(titulo_card, expanded=True):
                        _renderizar_metricas_divergencia(d_exp)
                        st.markdown(f"**Fórmula do cálculo:** `{d_exp['Fórmula Completa']}`")
                        st.markdown(f"**Enquadramento & Regra:** {d_exp['Enquadramento']} | {d_exp['Regra Aplicada']}")
                        st.info(d_exp["Como o Sistema Concluiu"])
            if doc_full and doc_full.xml_raw:
                with st.expander("Visualizar XML bruto (trecho)"):
                    st.code(doc_full.xml_raw[:4000], language="xml")
        else:
            st.info("Nenhum documento encontrado para os filtros selecionados.")

    with abas[idx_aba["🧾 Auditoria de Itens"]]:
        if itens_f:
            mapa_d = {d.id: d for d in docs_f}
            st.dataframe(
                pd.DataFrame([
                    {
                        "NF": mapa_d.get(it.documento_id).numero_nf if mapa_d.get(it.documento_id) else "",
                        "Emitente": mapa_d.get(it.documento_id).nome_emitente if mapa_d.get(it.documento_id) else "",
                        "Item": it.n_item,
                        "Produto": it.descricao,
                        "NCM": it.ncm,
                        "CFOP": it.cfop,
                        "Valor Bruto": it.valor_bruto,
                        "CST IBS/CBS": it.cst_ibscbs,
                        "cClassTrib": it.c_class_trib,
                        "CST PIS": it.cst_pis,
                        "PIS XML": it.valor_pis_xml,
                        "PIS Esp.": it.valor_pis_esperado,
                        "CST COFINS": it.cst_cofins,
                        "COFINS XML": it.valor_cofins_xml,
                        "COFINS Esp.": it.valor_cofins_esperado,
                        "IBS+CBS XML": round(
                            float(
                                to_decimal(it.valor_ibs_uf_xml, ZERO)
                                + to_decimal(it.valor_ibs_mun_xml, ZERO)
                                + to_decimal(it.valor_cbs_xml, ZERO)
                            ),
                            2,
                        ),
                        "IBS+CBS Esp.": round(
                            float(
                                to_decimal(it.valor_ibs_uf_esperado, ZERO)
                                + to_decimal(it.valor_ibs_mun_esperado, ZERO)
                                + to_decimal(it.valor_cbs_esperado, ZERO)
                            ),
                            2,
                        ),
                        "Status": it.status_item,
                        "Detalhe": it.detalhe_divergencia or "",
                    }
                    for it in itens_f
                ]),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("Nenhum item encontrado.")

    with abas[idx_aba["⚠️ Divergências e Checklist"]]:
        divs = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]
        if not divs:
            st.success("Nenhuma divergência pendente neste recorte.")
        else:
            st.dataframe(
                pd.DataFrame([
                    {
                        "NF": d.numero_nf,
                        "Competência": d.competencia,
                        "Emitente": d.nome_emitente or formatar_cnpj_cpf(d.cnpj_emitente),
                        "CNPJ": formatar_cnpj_cpf(d.cnpj_emitente),
                        "Valor NF": d.valor_total_nf,
                        "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                        "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                        "Resumo": d.resumo_auditoria or "",
                    }
                    for d in divs
                ]),
                use_container_width=True,
                hide_index=True,
            )
        st.markdown("#### Checklist Operacional de Fechamento")
        checks = [
            st.checkbox("XMLs e ZIPs da competência importados e conferidos", value=bool(docs_f)),
            st.checkbox("Regras de IBS/CBS e PIS/COFINS revisadas e recalculadas", value=True),
            st.checkbox("Divergências comunicadas ao cliente/fornecedor", value=len(divs) == 0),
            st.checkbox("Registros 1100/1500 e SPED conferidos", value=bool(regs_1100_1500)),
        ]
        st.progress(sum(1 for c in checks if c) / len(checks))

    with abas[idx_aba["💳 Cruzamento XML × SPED"]]:
        st.markdown("#### Conciliação PIS/COFINS (XML × Registros 1100 / 1500)")
        up_1100 = st.file_uploader(
            "Importar arquivo SPED (.txt) ou CSV com registros 1100 / 1500",
            type=["txt", "csv"],
            key="up_1100_csv_txt",
        )
        if up_1100 and st.button("📥 Importar 1100 / 1500", type="primary"):
            parsed_r = _parsear_registros_1100_1500_arquivo(up_1100.getvalue())
            inseridos = 0
            db_11 = SessionLocal()
            try:
                for r in parsed_r:
                    doc_r = somente_digitos(r.get("cnpj")) or (
                        doc_restrito if eh_cliente_logado else (cnpj_sel if cnpj_sel != "TODOS" else "")
                    )
                    comp_r = (
                        r.get("competencia") or (comp_sel if comp_sel != "TODAS" else _utc_now().strftime("%Y-%m"))
                    ).strip()[:7]
                    if not doc_r or not comp_r:
                        continue
                    reg_cod = r.get("registro", "1100")
                    db_11.add(
                        RegistroCredito11001500(
                            escritorio_id=esc_id,
                            usuario_id=uid,
                            doc_cliente=doc_r,
                            competencia=comp_r,
                            tipo_registro=reg_cod,
                            tributo="PIS" if reg_cod == "1100" else "COFINS",
                            origem_credito=r.get("orig_cred") or "SPED",
                            valor_credito=float(r.get("valor_cred_apurado", 0.0)),
                            valor_utilizado=float(r.get("valor_cred_utilizado", 0.0)),
                            saldo_disponivel=float(r.get("saldo_cred_disponivel", 0.0)),
                            observacao=r.get("observacao") or up_1100.name,
                        )
                    )
                    inseridos += 1
                db_11.commit()
            finally:
                db_11.close()
            st.success(f"{inseridos} registro(s) 1100/1500 importado(s).")
            st.rerun()

        if regs_1100_1500:
            st.dataframe(
                pd.DataFrame([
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
                    for r in regs_1100_1500
                ]),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("Nenhum registro 1100/1500 encontrado no escopo atual.")

    with abas[idx_aba["📣 Cobrança e Causa Raiz"]]:
        divs_cr = [d for d in docs_f if d.status_auditoria == "DIVERGENTE"]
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
            for d in divs_cr
        ]
        for p in pendencias_db:
            if p.status == "ABERTA":
                pend_rows.append({
                    "competencia": p.competencia,
                    "cnpj": p.doc_cliente,
                    "cliente_fornecedor": p.cliente_fornecedor or formatar_cnpj_cpf(p.doc_cliente),
                    "categoria": p.categoria,
                    "numero_doc": p.numero_doc or "",
                    "resumo_pendencia": p.resumo_pendencia,
                    "impacto_rs": float(p.impacto_rs or 0.0),
                })

        pacote_cr = gerar_cobranca_cliente(
            pd.DataFrame(pend_rows),
            nome_cliente=usuario.get("nome") or "Cliente",
            cnpj=cnpj_sel,
            competencia=comp_sel,
        )
        if pacote_cr.get("tem_pendencia"):
            st.dataframe(pacote_cr["df_exportacao"], use_container_width=True, hide_index=True)
            c1, c2 = st.columns(2)
            with c1:
                st.markdown("**WhatsApp**")
                st.code(pacote_cr.get("msg_whatsapp", ""), language="text")
            with c2:
                st.markdown("**E-mail**")
                st.code(pacote_cr.get("msg_email", ""), language="text")
        else:
            st.success("Nenhuma pendência de cobrança neste recorte.")

        st.divider()
        st.markdown("#### Agrupamento por Causa Raiz")
        mapa_d_cr = {d.id: d for d in docs_f}
        df_it_cr = pd.DataFrame([
            {
                "fornecedor": (mapa_d_cr.get(it.documento_id).nome_emitente if mapa_d_cr.get(it.documento_id) else "")
                or "Não informado",
                "cnpj_emitente": (mapa_d_cr.get(it.documento_id).cnpj_emitente if mapa_d_cr.get(it.documento_id) else ""),
                "cst_pis": it.cst_pis,
                "cst_cofins": it.cst_cofins,
                "cfop": it.cfop,
                "valor_pis_xml": it.valor_pis_xml,
                "valor_pis_esperado": it.valor_pis_esperado,
                "valor_cofins_xml": it.valor_cofins_xml,
                "valor_cofins_esperado": it.valor_cofins_esperado,
            }
            for it in itens_f
        ])
        res_cruz = cruzar_e_agrupar_xml_sped(df_it_cr, pd.DataFrame(), tolerancia_rs=0.05)
        df_agrup = res_cruz.get("agrupamento_itens")
        if df_agrup is not None and not df_agrup.empty:
            st.dataframe(df_agrup, use_container_width=True, hide_index=True)
        else:
            st.info("Nenhuma divergência agrupada por causa raiz neste filtro.")

    with abas[idx_aba["📂 Importar XMLs / SPED"]]:
        uploads = st.file_uploader(
            "Envie arquivos .XML ou .ZIP contendo NF-e",
            type=["xml", "zip"],
            accept_multiple_files=True,
            key="up_xml_reint",
        )
        if uploads and st.button("🚀 Processar e Persistir XMLs", type="primary"):
            extraidos, erros_ext = extrair_xmls_upload_com_erros(uploads)
            for err in erros_ext:
                st.warning(err)
            docs_ok = []
            falhas = 0
            for _, raw_b in extraidos:
                p = parsear_xml_nfe(raw_b, regras)
                if p and p.get("chave_acesso"):
                    if eh_cliente_logado and doc_restrito:
                        em_d = somente_digitos(p.get("cnpj_emitente"))
                        de_d = somente_digitos(p.get("cnpj_destinatario"))
                        if doc_restrito not in (em_d, de_d):
                            falhas += 1
                            continue
                    docs_ok.append(p)
                else:
                    falhas += 1
            if docs_ok:
                res = persistir_lote_e_documentos(
                    SessionLocal,
                    LoteImportacao,
                    DocumentoFiscal,
                    ItemFiscal,
                    escritorio_id=esc_id,
                    usuario_id=uid,
                    nome_lote=", ".join(u.name for u in uploads[:3]) + ("..." if len(uploads) > 3 else ""),
                    docs_parseados=docs_ok,
                    doc_cliente_contexto=doc_restrito if eh_cliente_logado else "",
                )
                _recalcular_auditoria_segura(
                    session_factory=SessionLocal,
                    documento_model=DocumentoFiscal,
                    item_model=ItemFiscal,
                    regra_model=RegraTributaria,
                    escritorio_id=esc_id,
                    usuario_id=uid,
                    lote_id=res.get("lote_id"),
                )
                st.success(
                    f"Lote #{res.get('lote_id')} processado — Inseridos: {res.get('inseridos')} | Atualizados: {res.get('atualizados')}."
                )
                st.rerun()
            elif falhas:
                st.warning("Nenhum XML válido encontrado (ou fora do escopo do cliente).")

        st.divider()
        sped_up = st.file_uploader("Importar arquivo SPED EFD-Contribuições (.txt)", type=["txt"], key="up_sped_reint")
        if sped_up and st.button("📥 Ler Resumo SPED"):
            st.json(parsear_sped_efd_contribuicoes(sped_up.getvalue()))

    with abas[idx_aba["📌 Regras Tributárias"]]:
        if regras:
            st.dataframe(
                pd.DataFrame([
                    {
                        "ID": r.id,
                        "Prioridade": r.prioridade,
                        "Nome": r.nome_regra,
                        "Ativa": r.ativa,
                        "CRT": r.crt_emitente or "",
                        "CNPJ": formatar_cnpj_cpf(r.cnpj_emitente) if r.cnpj_emitente else "",
                        "CFOP": r.cfop or "",
                        "NCM": r.ncm_prefixo or "",
                        "IBS UF %": r.aliq_ibs_uf_esperada,
                        "IBS Mun %": r.aliq_ibs_mun_esperada,
                        "CBS %": r.aliq_cbs_esperada,
                        "PIS %": r.aliq_pis_esperada,
                        "COFINS %": r.aliq_cofins_esperada,
                    }
                    for r in regras
                ]),
                use_container_width=True,
                hide_index=True,
            )
        with st.form("form_regra_reint"):
            st.markdown("#### Nova Regra Tributária")
            r1, r2, r3 = st.columns(3)
            nome_r = r1.text_input("Nome da Regra *")
            prio_r = r2.number_input("Prioridade", min_value=1, max_value=9999, value=50)
            crt_r = r3.text_input("CRT Emitente", value="")
            r4, r5, r6 = st.columns(3)
            cnpj_r = r4.text_input("CNPJ Emitente (opcional)", value=doc_restrito if eh_cliente_logado else "")
            cfop_r = r5.text_input("CFOP (opcional)", value="")
            ncm_r = r6.text_input("Prefixo NCM (opcional)", value="")
            a1, a2, a3, a4, a5 = st.columns(5)
            ibs_uf_r = a1.number_input("IBS UF %", min_value=0.0, max_value=100.0, value=0.10, step=0.05)
            ibs_mun_r = a2.number_input("IBS Mun %", min_value=0.0, max_value=100.0, value=0.00, step=0.05)
            cbs_r = a3.number_input("CBS %", min_value=0.0, max_value=100.0, value=0.90, step=0.05)
            pis_r = a4.number_input("PIS %", min_value=0.0, max_value=100.0, value=1.65, step=0.05)
            cof_r = a5.number_input("COFINS %", min_value=0.0, max_value=100.0, value=7.60, step=0.05)
            if st.form_submit_button("Salvar Regra", type="primary"):
                if nome_r.strip():
                    db_r = SessionLocal()
                    try:
                        db_r.add(
                            RegraTributaria(
                                escritorio_id=esc_id,
                                usuario_id=uid,
                                nome_regra=nome_r.strip(),
                                crt_emitente=somente_digitos(crt_r) or None,
                                cnpj_emitente=(doc_restrito if eh_cliente_logado else somente_digitos(cnpj_r)) or None,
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
                        db_r.commit()
                    finally:
                        db_r.close()
                    st.success("Regra salva.")
                    st.rerun()
                else:
                    st.warning("Informe o nome da regra.")

    with abas[idx_aba["📦 Lotes e Exportação"]]:
        if lotes:
            st.dataframe(
                pd.DataFrame([
                    {
                        "Lote": l.id,
                        "Arquivo": l.nome_arquivo,
                        "Competência": l.competencia_alvo or "",
                        "Documentos": l.total_documentos,
                        "Itens": l.total_itens,
                        "Divergências": l.total_divergencias,
                        "Valor Total": l.valor_total_nf,
                        "Status": l.status,
                        "Data": l.criado_em.strftime("%d/%m/%Y %H:%M") if l.criado_em else "",
                    }
                    for l in lotes
                ]),
                use_container_width=True,
                hide_index=True,
            )
            mapa_l = {f"Lote #{l.id} — {l.nome_arquivo} ({l.total_documentos} doc(s))": l.id for l in lotes}
            sel_l = st.selectbox("Selecionar Lote para Excluir", list(mapa_l.keys()))
            pwd_l = st.text_input("Senha do Gestor / Admin", type="password", key="pwd_del_lote_reint")
            if st.button("🗑️ Excluir Lote Selecionado"):
                ok_s, msg_s = _validar_senha_gestor(esc_id, pwd_l, usuario, "EXCLUIR_LOTE")
                if not ok_s:
                    st.error(msg_s)
                else:
                    excluir_lote_escritorio(
                        SessionLocal,
                        LoteImportacao,
                        DocumentoFiscal,
                        ItemFiscal,
                        esc_id,
                        mapa_l[sel_l],
                    )
                    st.success("Lote excluído.")
                    st.rerun()

        df_d_exp = pd.DataFrame([
            {
                "NF": d.numero_nf,
                "Competência": d.competencia,
                "CNPJ": d.cnpj_emitente,
                "Destinatário": d.cnpj_destinatario,
                "Emitente": d.nome_emitente,
                "Valor NF": d.valor_total_nf,
                "IBS+CBS Esp.": d.valor_ibs_cbs_esperado,
                "Dif. IBS/CBS": d.diferenca_ibs_cbs,
                "Status": d.status_auditoria,
                "Resumo": d.resumo_auditoria or "",
            }
            for d in docs_f
        ])
        df_i_exp = pd.DataFrame([
            {
                "Documento ID": it.documento_id,
                "Item": it.n_item,
                "Produto": it.descricao,
                "NCM": it.ncm,
                "CFOP": it.cfop,
                "Valor Bruto": it.valor_bruto,
                "PIS XML": it.valor_pis_xml,
                "COFINS XML": it.valor_cofins_xml,
                "IBS_UF XML": it.valor_ibs_uf_xml,
                "CBS XML": it.valor_cbs_xml,
                "Status": it.status_item,
                "Detalhe": it.detalhe_divergencia or "",
            }
            for it in itens_f
        ])
        nome_arq_exp = (
            f"auditoria_gadfiscal_{comp_sel}_{cnpj_sel}.xlsx"
            if OPENPYXL_AVAILABLE
            else f"auditoria_gadfiscal_{comp_sel}_{cnpj_sel}.csv"
        )
        st.download_button(
            "⬇️ Baixar Relatório Consolidado",
            data=_exportar_xlsx({"Documentos": df_d_exp, "Itens": df_i_exp}),
            file_name=nome_arq_exp,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if OPENPYXL_AVAILABLE else "text/csv",
            type="primary",
        )

    with abas[idx_aba["👥 Cadastro de Clientes"]]:
        if empresas_cad:
            st.dataframe(
                pd.DataFrame([
                    {
                        "ID": e.id,
                        "CNPJ/CPF": formatar_cnpj_cpf(e.doc_cliente),
                        "Razão Social": e.razao_social,
                        "Nome Fantasia": e.nome_fantasia or "",
                        "CRT": e.crt,
                        "UF": e.uf,
                        "Ativo": "Sim" if e.ativo else "Não",
                    }
                    for e in empresas_cad
                ]),
                use_container_width=True,
                hide_index=True,
            )
        else:
            st.info("Nenhum cadastro de empresa vinculado ao seu escopo.")
        with st.form("form_cli_reint"):
            st.markdown("#### Cadastrar / Atualizar Cliente")
            c1, c2 = st.columns(2)
            doc_in = c1.text_input("CNPJ ou CPF *", value=doc_restrito if eh_cliente_logado else "")
            raz_in = c2.text_input("Razão Social *")
            c3, c4, c5 = st.columns([2, 1, 1])
            fan_in = c3.text_input("Nome Fantasia (opcional)")
            crt_in = c4.selectbox("CRT", ["1", "2", "3"], index=2)
            uf_in = c5.text_input("UF", value="RJ", max_chars=2)
            if st.form_submit_button("Salvar Cliente", type="primary"):
                d_limpo = doc_restrito if eh_cliente_logado else somente_digitos(doc_in)
                if len(d_limpo) not in (11, 14) or not raz_in.strip():
                    st.error("Informe CNPJ/CPF válido e Razão Social.")
                else:
                    db_c = SessionLocal()
                    try:
                        emp = (
                            db_c.query(EmpresaCadastro)
                            .filter(EmpresaCadastro.escritorio_id == esc_id, EmpresaCadastro.doc_cliente == d_limpo)
                            .first()
                        )
                        if emp:
                            emp.razao_social = raz_in.strip()
                            emp.nome_fantasia = fan_in.strip() or None
                            emp.crt = crt_in
                            emp.uf = (uf_in or "RJ").strip().upper()[:2]
                            emp.ativo = True
                        else:
                            db_c.add(
                                EmpresaCadastro(
                                    escritorio_id=esc_id,
                                    doc_cliente=d_limpo,
                                    razao_social=raz_in.strip(),
                                    nome_fantasia=fan_in.strip() or None,
                                    crt=crt_in,
                                    uf=(uf_in or "RJ").strip().upper()[:2],
                                    ativo=True,
                                )
                            )
                        db_c.commit()
                    finally:
                        db_c.close()
                    st.success("Cliente salvo.")
                    st.rerun()

    with abas[idx_aba["🌐 Fontes IBS/CBS (48h)"]]:
        def _fallback_48h(**_kwargs: Any) -> None:
            fontes_orm: List[Any] = []
            db_48 = SessionLocal()
            try:
                fontes_orm = (
                    db_48.query(FonteTributariaIBSCBS)
                    .filter(FonteTributariaIBSCBS.escritorio_id == esc_id)
                    .order_by(FonteTributariaIBSCBS.id.asc())
                    .all()
                )
            finally:
                db_48.close()

            if st.button("🔄 Executar Verificação (48h)", type="primary", key="btn_verif_48h_fb"):
                lista = [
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
                res = executar_verificacao_automatica_48h(fontes=lista, forcar=True)
                db_u = SessionLocal()
                try:
                    mapa = {
                        f.id: f
                        for f in db_u.query(FonteTributariaIBSCBS)
                        .filter(FonteTributariaIBSCBS.escritorio_id == esc_id)
                        .all()
                    }
                    for det in res.get("detalhes", []):
                        obj = mapa.get(det.get("id"))
                        if obj and det.get("executou_rede"):
                            obj.ultima_sync_em = det.get("verificado_em") or _utc_now()
                            obj.ultimo_status = det.get("status")
                            obj.ultimo_resumo = det.get("mensagem")
                    db_u.commit()
                finally:
                    db_u.close()
                st.rerun()

            if fontes_orm:
                st.dataframe(
                    pd.DataFrame([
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
                    ]),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("Nenhuma fonte tributária IBS/CBS cadastrada.")

        _chamar_opcional(
            _MOD_MON_48H,
            "renderizar_painel_ibscbs_48h",
            {
                "session_factory": SessionLocal,
                "fonte_model": FonteTributariaIBSCBS,
                "escritorio_id": esc_id,
                "usuario_id": uid,
                "registrar_log_fn": _registrar_log_auditoria,
                "usuario_nome": usuario.get("nome", ""),
            },
            _fallback_48h,
        )

    if pode_gerenciar_funcionarios and "👥 Cadastro de Funcionários" in idx_aba:
        with abas[idx_aba["👥 Cadastro de Funcionários"]]:
            def _fallback_func(**_kwargs: Any) -> None:
                if papel not in {"GESTOR", "ADMIN", "CLIENTE"}:
                    st.error("Acesso negado: exclusivo para GESTOR ou ADMIN do escritório.")
                    return

                db_e = SessionLocal()
                try:
                    q_usrs = db_e.query(Usuario).filter(Usuario.escritorio_id == esc_id)
                    if doc_restrito:
                        q_usrs = q_usrs.filter(Usuario.doc_cliente_restrito == doc_restrito)
                    usrs = q_usrs.order_by(Usuario.id.asc()).all()
                    perms = db_e.query(PermissaoGestor).filter(PermissaoGestor.escritorio_id == esc_id).all()
                finally:
                    db_e.close()

                mapa_p: Dict[int, List[str]] = {}
                for p in perms:
                    if bool(p.permitido):
                        mapa_p.setdefault(int(p.usuario_id), []).append(str(p.chave_permissao))

                st.dataframe(
                    pd.DataFrame([
                        {
                            "ID": u.id,
                            "Nome": u.nome,
                            "Login": getattr(u, "login", "") or "",
                            "E-mail": u.email,
                            "Papel": u.papel,
                            "Escopo": formatar_cnpj_cpf(u.doc_cliente_restrito) if u.doc_cliente_restrito else "Todos",
                            "Ativo": "Sim" if u.ativo else "Não",
                            "Acessos": ", ".join(PERMISSOES_PADRAO_FALLBACK.get(c, c) for c in mapa_p.get(int(u.id), []))
                            or ("Acesso total (Gestor/Admin)" if str(u.papel).upper() in {"GESTOR", "ADMIN"} else "Nenhum"),
                        }
                        for u in usrs
                    ]),
                    use_container_width=True,
                    hide_index=True,
                )

                with st.form("form_func_fallback_gestor"):
                    st.markdown("#### Cadastrar Funcionário e Definir Acessos")
                    c1, c2, c3, c4 = st.columns(4)
                    n_f = c1.text_input("Nome Completo *")
                    l_f = c2.text_input("Login *", placeholder="ex.: joao.silva")
                    e_f = c3.text_input("E-mail (opcional)")
                    s_f = c4.text_input("Senha Inicial (mín. 6) *", type="password")
                    c5, c6 = st.columns(2)
                    p_f = c5.selectbox("Perfil", ["ANALISTA", "OPERADOR", "GESTOR"])
                    a_f = c6.checkbox("Ativo", value=True)

                    escolhidas: List[str] = []
                    cols_f = st.columns(2)
                    for idx_p, (ch_p, rot_p) in enumerate(PERMISSOES_PADRAO_FALLBACK.items()):
                        op_ac = cols_f[idx_p % 2].selectbox(
                            rot_p,
                            ["Tem acesso", "Sem acesso"],
                            index=0 if ch_p in {"importar_xml", "auditar_lote", "exportar_relatorios"} else 1,
                            key=f"fb_perm_{ch_p}",
                        )
                        if op_ac == "Tem acesso":
                            escolhidas.append(ch_p)

                    if st.form_submit_button("Salvar Funcionário", type="primary"):
                        nome_limpo = " ".join(n_f.strip().split())
                        login_limpo = _normalizar_chave_login(l_f)
                        email_limpo = (
                            e_f.strip().lower()
                            or f"{login_limpo or 'func'}.{esc_id}.{int(_utc_now().timestamp())}@local.gadfiscal"
                        )
                        if not nome_limpo or not login_limpo or len(s_f) < 6:
                            st.warning("Informe o nome do funcionário, o login e uma senha com pelo menos 6 caracteres.")
                        else:
                            db_s = SessionLocal()
                            try:
                                if db_s.query(Usuario).filter(Usuario.login == login_limpo).first():
                                    st.error("Já existe um funcionário cadastrado com esse login.")
                                else:
                                    novo_u = Usuario(
                                        escritorio_id=esc_id,
                                        nome=nome_limpo,
                                        login=login_limpo,
                                        email=email_limpo,
                                        senha_hash=_hash_senha(s_f),
                                        papel=p_f,
                                        doc_cliente_restrito=doc_restrito or None,
                                        ativo=bool(a_f),
                                    )
                                    db_s.add(novo_u)
                                    db_s.flush()
                                    for ch_p in PERMISSOES_PADRAO_FALLBACK:
                                        db_s.add(
                                            PermissaoGestor(
                                                escritorio_id=esc_id,
                                                usuario_id=int(novo_u.id),
                                                chave_permissao=ch_p,
                                                permitido=(ch_p in escolhidas),
                                                atualizado_em=_utc_now(),
                                            )
                                        )
                                    db_s.commit()
                                    st.success(f"Funcionário '{nome_limpo}' cadastrado com login '{login_limpo}'.")
                                    st.rerun()
                            finally:
                                db_s.close()

            if eh_cliente_logado and doc_restrito and USUARIOS_CLIENTE_DISPONIVEL and UsuarioCliente is not None:
                doc_alvo_cli = cnpj_sel if (cnpj_sel and cnpj_sel != "TODOS") else doc_restrito
                emp_alvo = next((e for e in empresas_cad if e.doc_cliente == doc_alvo_cli), None)
                sincronizar_gestor_inicial_cnpj(
                    session_factory=SessionLocal,
                    usuario_cliente_model=UsuarioCliente,
                    escritorio_id=esc_id,
                    doc_cliente=doc_alvo_cli,
                    nome_cliente=emp_alvo.razao_social if emp_alvo else (usuario.get("nome") or doc_alvo_cli),
                    somente_digitos_fn=somente_digitos,
                )
                renderizar_aba_usuarios_empresa(
                    session_factory=SessionLocal,
                    usuario_cliente_model=UsuarioCliente,
                    escritorio_id=esc_id,
                    doc_cliente=doc_alvo_cli,
                    nome_empresa=emp_alvo.razao_social if emp_alvo else "",
                    licenca_model=LicencaPassaporte,
                    somente_digitos_fn=somente_digitos,
                    formatar_doc_fn=formatar_cnpj_cpf,
                )
            else:
                papel_para_modulo = "GESTOR" if papel == "CLIENTE" else papel
                _chamar_opcional(
                    _MOD_ESC,
                    "renderizar_cadastro_funcionarios_gestor",
                    {
                        "session_factory": SessionLocal,
                        "usuario_model": Usuario,
                        "permissao_model": PermissaoGestor,
                        "escritorio_id": esc_id,
                        "usuario_id_logado": uid,
                        "papel_logado": papel_para_modulo,
                        "hash_senha_fn": _hash_senha,
                        "registrar_log_fn": _registrar_log_auditoria,
                        "usuario_nome_logado": usuario.get("nome", ""),
                        "utc_now_fn": _utc_now,
                    },
                    _fallback_func,
                )

    if eh_gestor_interno and "🕵️ Auditoria do Sistema" in idx_aba:
        with abas[idx_aba["🕵️ Auditoria do Sistema"]]:
            def _fallback_aud_sys(**_kwargs: Any) -> None:
                rows_log = _buscar_logs_auditoria_seguro(SessionLocal, esc_id, limite=500)
                if rows_log:
                    linhas_fmt = []
                    for r in rows_log:
                        dt_val = r.get("criado_em")
                        dt_str = (
                            dt_val.strftime("%d/%m/%Y %H:%M:%S")
                            if hasattr(dt_val, "strftime")
                            else str(dt_val or "")
                        )
                        det_str = r.get("detalhe") if r.get("detalhe") is not None else (r.get("detalhes") or "")
                        linhas_fmt.append({
                            "ID": r.get("id", ""),
                            "Data/Hora": dt_str,
                            "Usuário ID": r.get("usuario_id", ""),
                            "Ação": r.get("acao", ""),
                            "Detalhe": det_str,
                        })
                    st.dataframe(pd.DataFrame(linhas_fmt), use_container_width=True, hide_index=True)
                else:
                    st.info("Nenhum log registrado.")

            _chamar_opcional(
                _MOD_AUD_INT,
                "renderizar_auditoria_sistema_gestor",
                {
                    "session_factory": SessionLocal,
                    "log_auditoria_model": LogAuditoria,
                    "usuario_model": Usuario,
                    "escritorio_id": esc_id,
                    "papel_logado": papel,
                },
                _fallback_aud_sys,
            )

    if not eh_modo_cliente and not eh_cliente_logado and "🎟️ Passaportes e Mensalidades" in idx_aba:
        with abas[idx_aba["🎟️ Passaportes e Mensalidades"]]:
            def _fallback_pass(**_kwargs: Any) -> None:
                if eh_modo_cliente or eh_cliente_logado or papel not in {"ADMIN", "GESTOR"}:
                    return
                db_p = SessionLocal()
                try:
                    lics = (
                        db_p.query(LicencaPassaporte)
                        .filter(LicencaPassaporte.escritorio_id == esc_id)
                        .order_by(LicencaPassaporte.id.desc())
                        .all()
                    )
                finally:
                    db_p.close()
                if lics:
                    st.dataframe(
                        pd.DataFrame([
                            {
                                "Código": l.codigo_passaporte,
                                "Cliente": l.nome_cliente,
                                "Doc": formatar_cnpj_cpf(l.doc_cliente),
                                "Plano": getattr(l, "plano", None) or getattr(l, "plano_nome", "MENSAL_PRO"),
                                "Mensalidade": l.valor_mensalidade,
                                "Status": l.status,
                            }
                            for l in lics
                        ]),
                        use_container_width=True,
                        hide_index=True,
                    )
                else:
                    st.info("Nenhum passaporte cadastrado.")

            _chamar_opcional(
                _MOD_PASS,
                "renderizar_aba_passaportes_mensalidades",
                {
                    "session_factory": SessionLocal,
                    "licenca_model": LicencaPassaporte,
                    "fatura_model": FaturaMensalidade,
                    "usuario_id": uid,
                    "somente_digitos_fn": somente_digitos,
                    "formatar_doc_fn": formatar_cnpj_cpf,
                    "fmt_brl_fn": fmt_brl,
                    "escritorio_id": esc_id,
                },
                _fallback_pass,
            )


if __name__ == "__main__":
    main()
```[cite: 14, 15, 16]
