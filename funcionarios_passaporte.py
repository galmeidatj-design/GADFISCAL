import hashlib
import hmac
import json
import os
import re
import unicodedata
from datetime import datetime, timezone
from typing import Any, Callable, Dict, List, Optional

import pandas as pd
import streamlit as st
from sqlalchemy import Boolean, Column, DateTime, Integer, String, UniqueConstraint, inspect, text
from sqlalchemy.exc import IntegrityError


def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _so_digitos(val: Any) -> str:
    return re.sub(r"\D", "", str(val or ""))


def _fmt_doc(doc: Any) -> str:
    d = _so_digitos(doc)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return str(doc or "").strip()


def _normalizar_chave(val: Any) -> str:
    txt = " ".join(str(val or "").strip().lower().split())
    txt = "".join(ch for ch in unicodedata.normalize("NFD", txt) if unicodedata.category(ch) != "Mn")
    txt = re.sub(r"[^a-z0-9._@-]+", ".", txt)
    return re.sub(r"\.+", ".", txt).strip(".")


FUNCOES_ACESSO_FUNCIONARIO: Dict[str, str] = {
    "importar_xml": "Importar XMLs / SPED",
    "auditar_lote": "Recalcular / Auditar Lotes",
    "gerenciar_regras": "Criar / Editar Regras Tributárias",
    "gerenciar_clientes": "Cadastrar / Editar Clientes",
    "gerenciar_1100_1500": "Conciliar Registros 1100 / 1500",
    "gerenciar_pendencias": "Gerenciar Pendências e Cobrança",
    "exportar_relatorios": "Exportar Relatórios",
    "excluir_lote": "Excluir Lotes Importados",
}


def hash_senha_funcionario(senha: str) -> str:
    raw = str(senha or "").strip()
    if not raw:
        return ""
    salt = os.getenv("GADFISCAL_CLIENTE_SALT", os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_salt_v5_5")).strip()
    return hashlib.sha256(f"{salt}:func_passaporte:{raw}".encode("utf-8")).hexdigest()


def _verificar_senha_func(informada: str, armazenada: Optional[str]) -> bool:
    alvo = str(armazenada or "").strip()
    raw = str(informada or "").strip()
    if not alvo or not raw:
        return False
    if hmac.compare_digest(hash_senha_funcionario(raw), alvo):
        return True
    for salt in (
        os.getenv("GADFISCAL_CLIENTE_SALT", "gadfiscal_salt_v5_5").strip(),
        os.getenv("GADFISCAL_AUTH_SALT", "gadfiscal_passaporte_salt_v2").strip(),
        "gadfiscal_salt_v5_5",
        "gadfiscal_passaporte_salt_v2",
    ):
        for prefix in (f"{salt}:cliente:{raw}", f"{salt}:{raw}"):
            if hmac.compare_digest(hashlib.sha256(prefix.encode("utf-8")).hexdigest(), alvo):
                return True
    return False


def criar_modelo_funcionario_passaporte(base_declarative: Any):
    if base_declarative is not None and hasattr(base_declarative, "metadata") and "funcionarios_passaporte" in base_declarative.metadata.tables:
        for mapper in base_declarative.registry.mappers:
            if getattr(mapper.class_, "__tablename__", None) == "funcionarios_passaporte":
                return mapper.class_

    class FuncionarioPassaporte(base_declarative):
        __tablename__ = "funcionarios_passaporte"
        __table_args__ = (
            UniqueConstraint("codigo_passaporte", "login", name="uq_func_pass_cod_login"),
            {"extend_existing": True},
        )

        id = Column(Integer, primary_key=True, index=True)
        escritorio_id = Column(Integer, default=1, nullable=False, index=True)
        codigo_passaporte = Column(String(64), nullable=False, index=True)
        doc_cliente = Column(String(20), nullable=False, index=True)
        nome_empresa = Column(String(220), default="", nullable=False)
        nome_funcionario = Column(String(140), nullable=False)
        login = Column(String(120), nullable=False, index=True)
        email = Column(String(180), default="", nullable=False)
        cargo = Column(String(80), default="", nullable=False)
        perfil = Column(String(30), default="ANALISTA", nullable=False)
        acessos_json = Column(String(1000), default="{}", nullable=False)
        senha_hash = Column(String(256), nullable=False)
        ativo = Column(Boolean, default=True, nullable=False)
        criado_em = Column(DateTime, default=_utc_now)

    return FuncionarioPassaporte


def garantir_tabela_funcionarios_passaporte(engine: Any, base_declarative: Any) -> Any:
    modelo = criar_modelo_funcionario_passaporte(base_declarative)
    if engine is None:
        return modelo
    try:
        insp = inspect(engine)
        if not insp.has_table("funcionarios_passaporte"):
            modelo.__table__.create(bind=engine, checkfirst=True)
        else:
            cols = {c["name"] for c in insp.get_columns("funcionarios_passaporte")}
            with engine.begin() as conn:
                if "cargo" not in cols:
                    conn.execute(text("ALTER TABLE funcionarios_passaporte ADD COLUMN cargo VARCHAR(80) DEFAULT ''"))
                if "perfil" not in cols:
                    conn.execute(text("ALTER TABLE funcionarios_passaporte ADD COLUMN perfil VARCHAR(30) DEFAULT 'ANALISTA'"))
                if "acessos_json" not in cols:
                    conn.execute(text("ALTER TABLE funcionarios_passaporte ADD COLUMN acessos_json VARCHAR(1000) DEFAULT '{}'"))
                if "nome_empresa" not in cols:
                    conn.execute(text("ALTER TABLE funcionarios_passaporte ADD COLUMN nome_empresa VARCHAR(220) DEFAULT ''"))
                if "email" not in cols:
                    conn.execute(text("ALTER TABLE funcionarios_passaporte ADD COLUMN email VARCHAR(180) DEFAULT ''"))
                dialect_name = getattr(getattr(engine, "dialect", None), "name", "")
                if dialect_name == "postgresql":
                    for col_opt, default_sql in (
                        ("cargo", "''"),
                        ("nome", "''"),
                        ("email", "''"),
                        ("nome_empresa", "''"),
                        ("perfil", "'ANALISTA'"),
                        ("acessos_json", "'{}'"),
                        ("doc_cliente", "''"),
                        ("codigo_passaporte", "''"),
                    ):
                        if col_opt in cols or col_opt in {"cargo", "perfil", "acessos_json", "nome_empresa", "email"}:
                            try:
                                conn.execute(text(f"ALTER TABLE funcionarios_passaporte ALTER COLUMN {col_opt} SET DEFAULT {default_sql}"))
                            except Exception:
                                pass
                            try:
                                conn.execute(text(f"ALTER TABLE funcionarios_passaporte ALTER COLUMN {col_opt} DROP NOT NULL"))
                            except Exception:
                                pass
    except Exception:
        pass
    return modelo


def autenticar_funcionario_passaporte(
    session_factory: Callable[[], Any],
    funcionario_model: Any,
    licenca_model: Any,
    fatura_model: Any,
    identificador: str,
    senha: str,
    verificar_passaporte_fn: Optional[Callable[..., Dict[str, Any]]] = None,
    somente_digitos_fn: Callable[[Any], str] = _so_digitos,
    formatar_doc_fn: Callable[[Any], str] = _fmt_doc,
) -> Optional[Dict[str, Any]]:
    ident_raw = " ".join(str(identificador or "").strip().split())
    senha_raw = str(senha or "").strip()
    if not ident_raw or not senha_raw or funcionario_model is None:
        return None

    ident_norm = _normalizar_chave(ident_raw)
    db = session_factory()
    try:
        ativos = db.query(funcionario_model).filter(funcionario_model.ativo == True).order_by(funcionario_model.id.asc()).all()
        encontrado = None
        for f in ativos:
            login_f_raw = str(getattr(f, "login", "") or "").strip().lower()
            ident_raw_low = ident_raw.strip().lower()
            if (
                (login_f_raw and ident_raw_low == login_f_raw)
                or ident_norm in {
                    _normalizar_chave(login_f_raw),
                    _normalizar_chave(getattr(f, "email", "")),
                    _normalizar_chave(getattr(f, "nome_funcionario", "")),
                }
            ) and _verificar_senha_func(senha_raw, getattr(f, "senha_hash", "")):
                encontrado = f
                break
        if encontrado is None:
            return None

        esc_id = int(getattr(encontrado, "escritorio_id", 1) or 1)
        doc_cli = somente_digitos_fn(getattr(encontrado, "doc_cliente", ""))
        cod_pass = str(getattr(encontrado, "codigo_passaporte", "") or "").strip().upper()

        if callable(verificar_passaporte_fn) and doc_cli and licenca_model is not None and fatura_model is not None:
            chk = verificar_passaporte_fn(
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
            if isinstance(chk, dict) and chk.get("tem_passaporte") and not chk.get("permitido_operar", True):
                return {
                    "bloqueado": True,
                    "motivo": chk.get("motivo") or "Acesso bloqueado: o passaporte da empresa está bloqueado.",
                }

        return {
            "bloqueado": False,
            "id": f"fpass:{encontrado.id}",
            "escritorio_id": esc_id,
            "nome": getattr(encontrado, "nome_funcionario", "") or getattr(encontrado, "login", "Funcionário"),
            "login": getattr(encontrado, "login", "") or ident_raw,
            "email": getattr(encontrado, "email", "") or "",
            "papel": "CLIENTE",
            "doc_cliente_restrito": doc_cli or None,
            "codigo_passaporte": cod_pass,
        }
    finally:
        db.close()


def sincronizar_funcionarios_existentes_passaporte(
    session_factory: Callable[[], Any],
    funcionario_model: Any,
    licenca_model: Any,
    usuario_model: Any = None,
    usuario_cliente_model: Any = None,
    escritorio_id: int = 1,
    doc_cliente_alvo: str = "",
) -> None:
    if funcionario_model is None or licenca_model is None:
        return
    esc_num = int(escritorio_id or 1)
    doc_alvo = _so_digitos(doc_cliente_alvo)
    db = session_factory()
    try:
        passaportes = db.query(licenca_model).order_by(licenca_model.id.asc()).all()
        mapa_pass_doc: Dict[str, Any] = {}
        for p in passaportes:
            p_esc = int(getattr(p, "escritorio_id", 1) or 1)
            d_p = _so_digitos(getattr(p, "doc_cliente", ""))
            if not d_p:
                continue
            if doc_alvo and d_p != doc_alvo:
                continue
            if not doc_alvo and p_esc != esc_num:
                continue
            if d_p not in mapa_pass_doc:
                mapa_pass_doc[d_p] = p

        if not mapa_pass_doc:
            return

        existentes_fp = db.query(funcionario_model).all()
        chaves_existentes = {
            (str(getattr(f, "codigo_passaporte", "") or "").strip().upper(), _normalizar_chave(getattr(f, "login", "")))
            for f in existentes_fp
        }
        docs_com_func = {
            _so_digitos(getattr(f, "doc_cliente", ""))
            for f in existentes_fp
            if _so_digitos(getattr(f, "doc_cliente", ""))
        }
        adicionou = False

        if usuario_cliente_model is not None:
            for uc in db.query(usuario_cliente_model).all():
                d_uc = _so_digitos(getattr(uc, "doc_cliente", ""))
                p_match = mapa_pass_doc.get(d_uc)
                if not p_match:
                    continue
                cod_p = str(getattr(p_match, "codigo_passaporte", "") or "").strip().upper()
                login_c = _normalizar_chave(getattr(uc, "login", "") or getattr(uc, "nome", ""))
                if not login_c or (cod_p, login_c) in chaves_existentes:
                    continue
                db.add(
                    funcionario_model(
                        escritorio_id=int(getattr(p_match, "escritorio_id", esc_num) or esc_num),
                        codigo_passaporte=cod_p,
                        doc_cliente=d_uc,
                        nome_empresa=str(getattr(p_match, "nome_cliente", "") or "")[:220],
                        nome_funcionario=str(getattr(uc, "nome", "") or login_c)[:140],
                        login=login_c[:120],
                        email=str(getattr(uc, "email", "") or "")[:180],
                        cargo="GESTOR" if str(getattr(uc, "papel_empresa", "") or "").upper() == "GESTOR" else "OPERADOR",
                        perfil="GESTOR" if str(getattr(uc, "papel_empresa", "") or "").upper() == "GESTOR" else "OPERADOR",
                        senha_hash=str(getattr(uc, "senha_hash", "") or ""),
                        ativo=bool(getattr(uc, "ativo", True)),
                    )
                )
                chaves_existentes.add((cod_p, login_c))
                docs_com_func.add(d_uc)
                adicionou = True

        if usuario_model is not None:
            for u in db.query(usuario_model).all():
                d_u = _so_digitos(getattr(u, "doc_cliente_restrito", ""))
                p_match = mapa_pass_doc.get(d_u)
                if not p_match:
                    continue
                cod_p = str(getattr(p_match, "codigo_passaporte", "") or "").strip().upper()
                login_u = _normalizar_chave(getattr(u, "login", "") or getattr(u, "email", "") or getattr(u, "nome", ""))
                if not login_u or (cod_p, login_u) in chaves_existentes:
                    continue
                db.add(
                    funcionario_model(
                        escritorio_id=int(getattr(p_match, "escritorio_id", esc_num) or esc_num),
                        codigo_passaporte=cod_p,
                        doc_cliente=d_u,
                        nome_empresa=str(getattr(p_match, "nome_cliente", "") or "")[:220],
                        nome_funcionario=str(getattr(u, "nome", "") or login_u)[:140],
                        login=login_u[:120],
                        email=str(getattr(u, "email", "") or "")[:180],
                        cargo=str(getattr(u, "papel", "") or "ANALISTA")[:30].upper(),
                        perfil=str(getattr(u, "papel", "") or "ANALISTA")[:30].upper(),
                        senha_hash=str(getattr(u, "senha_hash", "") or ""),
                        ativo=bool(getattr(u, "ativo", True)),
                    )
                )
                chaves_existentes.add((cod_p, login_u))
                docs_com_func.add(d_u)
                adicionou = True

        for d_p, p_match in mapa_pass_doc.items():
            if d_p in docs_com_func:
                continue
            cod_p = str(getattr(p_match, "codigo_passaporte", "") or "").strip().upper()
            login_ini = f"gestor.{d_p[-6:]}" if len(d_p) >= 6 else f"gestor.{d_p}"
            if (cod_p, login_ini) in chaves_existentes:
                continue
            nome_cli_p = str(getattr(p_match, "nome_cliente", "") or f"Gestor {d_p}").strip()
            hash_ini = (
                str(getattr(p_match, "senha_usuario_hash", "") or "").strip()
                or str(getattr(p_match, "senha_passaporte_hash", "") or "").strip()
                or hash_senha_funcionario(f"Cli@{d_p[-4:]}" if len(d_p) >= 4 else "Cli@1234")
            )
            db.add(
                funcionario_model(
                    escritorio_id=int(getattr(p_match, "escritorio_id", esc_num) or esc_num),
                    codigo_passaporte=cod_p,
                    doc_cliente=d_p,
                    nome_empresa=nome_cli_p[:220],
                    nome_funcionario=nome_cli_p[:140],
                    login=login_ini[:120],
                    email="",
                    cargo="ANALISTA",
                    perfil="ANALISTA",
                    acessos_json="{}",
                    senha_hash=hash_ini,
                    ativo=True,
                )
            )
            chaves_existentes.add((cod_p, login_ini))
            docs_com_func.add(d_p)
            adicionou = True

        if adicionou:
            db.commit()
    except IntegrityError:
        db.rollback()
    except Exception:
        db.rollback()
    finally:
        db.close()


def _parse_acessos_func(val_json: Any) -> Dict[str, bool]:
    base = {k: False for k in FUNCOES_ACESSO_FUNCIONARIO}
    try:
        data = json.loads(str(val_json or "{}"))
        if isinstance(data, dict):
            for k in base:
                if k in data:
                    base[k] = bool(data[k])
    except Exception:
        pass
    return base


def obter_acessos_efetivos_funcionario(
    session_factory: Callable[[], Any],
    funcionario_model: Any,
    login_ou_email: str,
    doc_cliente: str = "",
) -> Optional[Dict[str, bool]]:
    """Retorna o mapa de acessos granulares do funcionário se ele estiver cadastrado em funcionarios_passaporte."""
    if funcionario_model is None or not str(login_ou_email or "").strip():
        return None
    ident_key = _normalizar_chave(login_ou_email)
    doc_key = _so_digitos(doc_cliente)
    db = session_factory()
    try:
        ativos = db.query(funcionario_model).filter(funcionario_model.ativo == True).order_by(funcionario_model.id.asc()).all()
        for fn in ativos:
            if doc_key and _so_digitos(getattr(fn, "doc_cliente", "")) != doc_key:
                continue
            login_f = str(getattr(fn, "login", "") or "").strip().lower()
            email_f = str(getattr(fn, "email", "") or "").strip().lower()
            if (
                (login_f and str(login_ou_email or "").strip().lower() == login_f)
                or ident_key in {_normalizar_chave(login_f), _normalizar_chave(email_f)}
            ):
                perfil_f = str(getattr(fn, "perfil", "") or "ANALISTA").upper()
                if perfil_f in {"ADMIN", "GESTOR"}:
                    return {k: True for k in FUNCOES_ACESSO_FUNCIONARIO}
                return _parse_acessos_func(getattr(fn, "acessos_json", "{}"))
        return None
    finally:
        db.close()


def _resumo_acessos_func(perfil: str, acessos_dict: Dict[str, bool]) -> str:
    p_up = str(perfil or "").upper()
    if p_up in {"ADMIN", "GESTOR"}:
        return "Todas as funções (Gestor/Admin)"
    liberadas = [rot for ch, rot in FUNCOES_ACESSO_FUNCIONARIO.items() if acessos_dict.get(ch)]
    return ", ".join(liberadas) if liberadas else "Nenhum acesso liberado"


def renderizar_aba_funcionarios_passaporte(
    session_factory: Callable[[], Any],
    funcionario_model: Any,
    licenca_model: Any,
    escritorio_id: int = 1,
    doc_cliente_restrito: str = "",
    registrar_log_fn: Optional[Callable[..., Any]] = None,
    usuario_id_logado: Optional[int] = None,
    somente_digitos_fn: Callable[[Any], str] = _so_digitos,
    formatar_doc_fn: Callable[[Any], str] = _fmt_doc,
    usuario_model: Any = None,
    usuario_cliente_model: Any = None,
) -> None:
    st.markdown("### 👤 Cadastro de Funcionários e Controle de Acessos")
    st.caption("Defina exatamente a que cada funcionário terá ou não terá acesso.")

    if funcionario_model is None:
        st.warning("Modelo de funcionários indisponível.")
        return

    esc_num = int(escritorio_id or 1)
    doc_rest = somente_digitos_fn(doc_cliente_restrito)
    if licenca_model is not None:
        sincronizar_funcionarios_existentes_passaporte(
            session_factory=session_factory,
            funcionario_model=funcionario_model,
            licenca_model=licenca_model,
            usuario_model=usuario_model,
            usuario_cliente_model=usuario_cliente_model,
            escritorio_id=esc_num,
            doc_cliente_alvo=doc_rest,
        )

    db = session_factory()
    try:
        passaportes = []
        if licenca_model is not None:
            if doc_rest:
                todos_pass = db.query(licenca_model).order_by(licenca_model.id.desc()).all()
                passaportes = [
                    p for p in todos_pass if somente_digitos_fn(getattr(p, "doc_cliente", "")) == doc_rest
                ]
            else:
                passaportes = (
                    db.query(licenca_model)
                    .filter(licenca_model.escritorio_id == esc_num)
                    .order_by(licenca_model.id.desc())
                    .all()
                )

        cods_doc_rest = {
            str(getattr(p, "codigo_passaporte", "") or "").strip().upper()
            for p in passaportes
            if str(getattr(p, "codigo_passaporte", "") or "").strip()
        }

        if doc_rest:
            todos_func_base = db.query(funcionario_model).order_by(funcionario_model.id.asc()).all()
            funcionarios = [
                fn
                for fn in todos_func_base
                if somente_digitos_fn(getattr(fn, "doc_cliente", "")) == doc_rest
            ]
        else:
            funcionarios = (
                db.query(funcionario_model)
                .filter(funcionario_model.escritorio_id == esc_num)
                .order_by(funcionario_model.id.asc())
                .all()
            )
    finally:
        db.close()

    if funcionarios:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "ID": f.id,
                        "Nome": f.nome_funcionario,
                        "Login": f.login,
                        "E-mail": f.email or f"{f.login}@passaporte.local",
                        "Perfil": getattr(f, "perfil", None) or "ANALISTA",
                        "Escopo": formatar_doc_fn(f.doc_cliente) if getattr(f, "doc_cliente", "") else "Todos",
                        "Ativo": "Sim" if f.ativo else "Não",
                        "Tem Acesso": _resumo_acessos_func(
                            getattr(f, "perfil", None) or "ANALISTA",
                            _parse_acessos_func(getattr(f, "acessos_json", "{}")),
                        ),
                    }
                    for f in funcionarios
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("Nenhum funcionário cadastrado até o momento.")

    mapa_pass_doc: Dict[str, Any] = {}
    for p in passaportes:
        d_p = somente_digitos_fn(getattr(p, "doc_cliente", ""))
        if d_p and d_p not in mapa_pass_doc:
            mapa_pass_doc[d_p] = p

    st.divider()
    st.markdown("#### Cadastrar Novo Funcionário")
    with st.form("form_cadastrar_novo_funcionario_pass", clear_on_submit=True):
        c1, c2 = st.columns(2)
        nome_novo = c1.text_input("Nome Completo *")
        login_novo = c2.text_input("Nome de Login *", placeholder="Ex.: joao.silva")

        c3, c4 = st.columns(2)
        email_novo = c3.text_input("E-mail *")
        senha_novo = c4.text_input("Senha Inicial (mín. 6 caracteres) *", type="password")

        c5, c6, c7 = st.columns([1.2, 1.4, 1.4])
        perfil_novo = c5.selectbox("Perfil", ["ANALISTA", "OPERADOR", "GESTOR"])
        escopo_novo = c6.text_input(
            "CNPJ/CPF Restrito (opcional)",
            value=formatar_doc_fn(doc_rest) if doc_rest else "",
            placeholder="Vazio = todos os clientes",
        )
        ativo_novo = c7.checkbox("Usuário ativo", value=True)

        st.markdown("**Selecione o que o funcionário terá ou não terá acesso:**")
        acessos_novo: Dict[str, bool] = {}
        cols_new = st.columns(2)
        for idx_a, (ch_a, rot_a) in enumerate(FUNCOES_ACESSO_FUNCIONARIO.items()):
            sel_v = cols_new[idx_a % 2].selectbox(
                rot_a,
                ["Tem acesso", "Sem acesso"],
                index=0 if ch_a in {"importar_xml", "auditar_lote"} else 1,
                key=f"novo_func_perm_{ch_a}",
            )
            acessos_novo[ch_a] = sel_v == "Tem acesso"

        if st.form_submit_button("Salvar Funcionário", type="primary"):
            nome_limpo = " ".join((nome_novo or "").strip().split())
            login_limpo = _normalizar_chave(login_novo)
            email_limpo = (email_novo or "").strip().lower()
            doc_esc_limpo = doc_rest or somente_digitos_fn(escopo_novo)
            if not nome_limpo or not login_limpo or not email_limpo or len(senha_novo or "") < 6:
                st.warning("Informe Nome Completo, Nome de Login, E-mail e Senha Inicial com pelo menos 6 caracteres.")
            else:
                p_vinc = mapa_pass_doc.get(doc_esc_limpo) or (passaportes[0] if passaportes else None)
                cod_vinc = (
                    str(getattr(p_vinc, "codigo_passaporte", "") or "").strip().upper()
                    if p_vinc is not None
                    else f"GADF-ESC{esc_num}-AUTO"
                )
                doc_vinc = (
                    doc_esc_limpo
                    or (somente_digitos_fn(getattr(p_vinc, "doc_cliente", "")) if p_vinc is not None else "")
                    or f"ESC{esc_num}"
                )
                nome_emp_vinc = (
                    str(getattr(p_vinc, "nome_cliente", "") or "").strip()
                    if p_vinc is not None
                    else ""
                )
                login_final = login_limpo[:120]
                db_s = session_factory()
                try:
                    logins_mesmo_pass = {
                        _normalizar_chave(getattr(x, "login", ""))
                        for x in db_s.query(funcionario_model)
                        .filter(funcionario_model.codigo_passaporte == cod_vinc)
                        .all()
                    }
                    if login_final in logins_mesmo_pass:
                        st.error("Já existe um funcionário cadastrado com esse Nome de Login.")
                        st.stop()

                    db_s.add(
                        funcionario_model(
                            escritorio_id=esc_num,
                            codigo_passaporte=cod_vinc,
                            doc_cliente=doc_vinc,
                            nome_empresa=nome_emp_vinc[:220],
                            nome_funcionario=nome_limpo[:140],
                            login=login_final[:120],
                            email=email_limpo[:180],
                            cargo=perfil_novo,
                            perfil=perfil_novo,
                            acessos_json=json.dumps(acessos_novo),
                            senha_hash=hash_senha_funcionario(senha_novo),
                            ativo=bool(ativo_novo),
                        )
                    )
                    db_s.commit()
                    if callable(registrar_log_fn):
                        try:
                            registrar_log_fn(
                                session_factory,
                                esc_num,
                                usuario_id_logado if isinstance(usuario_id_logado, int) else None,
                                "CADASTRAR_FUNCIONARIO_PASSAPORTE",
                                f"Funcionário '{nome_limpo}' ({email_limpo}) vinculado ao passaporte {cod_vinc}.",
                            )
                        except Exception:
                            pass
                    st.success(f"Funcionário '{nome_limpo}' salvo com sucesso.")
                    st.rerun()
                except IntegrityError as exc_int:
                    db_s.rollback()
                    st.error(f"Não foi possível salvar o funcionário no banco de dados: {exc_int}")
                finally:
                    db_s.close()

    st.divider()
    st.markdown("#### Alterar Acessos, Perfil e Status de Funcionário Existente")
    if funcionarios:
        mapa_f_ed = {
            f"#{f.id} — {f.nome_funcionario} ({f.email or f.login}) [{getattr(f, 'perfil', 'ANALISTA')}]": f
            for f in funcionarios
        }
        f_ed_lbl = st.selectbox("Selecionar Funcionário", list(mapa_f_ed.keys()), key="sel_func_existente_ed")
        f_ed = mapa_f_ed[f_ed_lbl]
        acessos_atuais = _parse_acessos_func(getattr(f_ed, "acessos_json", "{}"))

        with st.form(f"form_editar_func_existente_{f_ed.id}"):
            e1, e2, e3, e4 = st.columns(4)
            nome_ed = e1.text_input("Nome", value=str(getattr(f_ed, "nome_funcionario", "") or ""))
            login_ed = e2.text_input("Nome de Login *", value=str(getattr(f_ed, "login", "") or ""))
            perfis_lista = ["ANALISTA", "OPERADOR", "GESTOR", "ADMIN"]
            p_atual = str(getattr(f_ed, "perfil", "ANALISTA") or "ANALISTA").upper()
            p_idx = perfis_lista.index(p_atual) if p_atual in perfis_lista else 0
            perfil_ed = e3.selectbox("Perfil", perfis_lista, index=p_idx)
            escopo_ed = e4.text_input(
                "CNPJ/CPF Restrito",
                value=formatar_doc_fn(doc_rest or getattr(f_ed, "doc_cliente", "")) if (doc_rest or getattr(f_ed, "doc_cliente", "")) else "",
            )

            s1, s2 = st.columns(2)
            nova_senha_ed = s1.text_input(
                "Nova Senha (opcional — mín. 6 caracteres)",
                type="password",
                placeholder="Deixe em branco para manter a atual",
            )
            conf_senha_ed = s2.text_input(
                "Confirmar Nova Senha",
                type="password",
                placeholder="Repita a nova senha",
            )

            ativo_ed = st.checkbox("Usuário ativo", value=bool(getattr(f_ed, "ativo", True)))

            st.markdown("**Defina o acesso de cada função para este funcionário:**")
            acessos_ed: Dict[str, bool] = {}
            cols_ed = st.columns(2)
            for idx_e, (ch_e, rot_e) in enumerate(FUNCOES_ACESSO_FUNCIONARIO.items()):
                sel_e = cols_ed[idx_e % 2].selectbox(
                    rot_e,
                    ["Tem acesso", "Sem acesso"],
                    index=0 if acessos_atuais.get(ch_e) else 1,
                    key=f"ed_func_{f_ed.id}_{ch_e}",
                )
                acessos_ed[ch_e] = sel_e == "Tem acesso"

            if st.form_submit_button("Salvar Alterações do Funcionário", type="primary"):
                senha_ed_limpa = str(nova_senha_ed or "").strip()
                conf_ed_limpa = str(conf_senha_ed or "").strip()
                if senha_ed_limpa or conf_ed_limpa:
                    if len(senha_ed_limpa) < 6:
                        st.warning("A nova senha deve ter pelo menos 6 caracteres.")
                        st.stop()
                    if senha_ed_limpa != conf_ed_limpa:
                        st.warning("A nova senha e a confirmação não coincidem.")
                        st.stop()

                db_u = session_factory()
                try:
                    obj_u = db_u.query(funcionario_model).filter(funcionario_model.id == int(f_ed.id)).first()
                    if obj_u:
                        novo_doc = doc_rest or somente_digitos_fn(escopo_ed)
                        if novo_doc:
                            obj_u.doc_cliente = novo_doc
                            if novo_doc in mapa_pass_doc:
                                p_m = mapa_pass_doc[novo_doc]
                                obj_u.codigo_passaporte = str(getattr(p_m, "codigo_passaporte", "") or obj_u.codigo_passaporte).upper()
                                obj_u.nome_empresa = str(getattr(p_m, "nome_cliente", "") or obj_u.nome_empresa)[:220]
                        login_ed_limpo = _normalizar_chave(login_ed)
                        if not login_ed_limpo:
                            st.warning("Informe um Nome de Login válido.")
                            st.stop()
                        obj_u.login = login_ed_limpo[:120]
                        obj_u.nome_funcionario = " ".join((nome_ed or "").strip().split())[:140] or obj_u.nome_funcionario
                        if hasattr(obj_u, "cargo"):
                            obj_u.cargo = perfil_ed
                        obj_u.perfil = perfil_ed
                        obj_u.acessos_json = json.dumps(acessos_ed)
                        obj_u.ativo = bool(ativo_ed)
                        if senha_ed_limpa:
                            obj_u.senha_hash = hash_senha_funcionario(senha_ed_limpa)
                        db_u.commit()
                        if callable(registrar_log_fn):
                            try:
                                det_log = f"Funcionário #{obj_u.id} ({obj_u.nome_funcionario}) atualizado"
                                if senha_ed_limpa:
                                    det_log += " (senha redefinida)."
                                registrar_log_fn(
                                    session_factory,
                                    esc_num,
                                    usuario_id_logado if isinstance(usuario_id_logado, int) else None,
                                    "EDITAR_FUNCIONARIO_PASSAPORTE",
                                    det_log,
                                )
                            except Exception:
                                pass
                        st.success("Alterações do funcionário salvas com sucesso.")
                        st.rerun()
                except IntegrityError as exc_int_u:
                    db_u.rollback()
                    st.error(f"Não foi possível salvar as alterações no banco de dados: {exc_int_u}")
                finally:
                    db_u.close()
    else:
        st.selectbox("Selecionar Funcionário", ["Nenhum funcionário cadastrado ainda"], disabled=True, key="sel_func_existente_vazio")
        with st.form("form_editar_func_existente_vazio"):
            e1, e2, e3, e4 = st.columns(4)
            e1.text_input("Nome", value="", disabled=True)
            e2.text_input("Nome de Login *", value="", disabled=True)
            e3.selectbox("Perfil", ["ANALISTA", "OPERADOR", "GESTOR", "ADMIN"], disabled=True)
            e4.text_input("CNPJ/CPF Restrito", value=formatar_doc_fn(doc_rest) if doc_rest else "", disabled=True)
            s1, s2 = st.columns(2)
            s1.text_input("Nova Senha (opcional — mín. 6 caracteres)", type="password", disabled=True)
            s2.text_input("Confirmar Nova Senha", type="password", disabled=True)
            st.checkbox("Usuário ativo", value=True, disabled=True)
            st.markdown("**Defina o acesso de cada função para este funcionário:**")
            cols_ed_v = st.columns(2)
            for idx_e, (ch_e, rot_e) in enumerate(FUNCOES_ACESSO_FUNCIONARIO.items()):
                cols_ed_v[idx_e % 2].selectbox(
                    rot_e,
                    ["Tem acesso", "Sem acesso"],
                    index=1,
                    disabled=True,
                    key=f"ed_func_vazio_{ch_e}",
                )
            st.form_submit_button("Salvar Alterações do Funcionário", type="primary", disabled=True)
