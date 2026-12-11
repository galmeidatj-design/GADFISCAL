import hashlib
import hmac
import os
import re
import unicodedata
from datetime import datetime, timezone
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st
from sqlalchemy import Boolean, Column, DateTime, Integer, String, UniqueConstraint, inspect, text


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
        cargo = Column(String(80), default="OPERADOR", nullable=False)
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
    except Exception:
        pass
    return modelo


def listar_funcionarios_por_passaporte(
    session_factory: Callable[[], Any],
    funcionario_model: Any,
    escritorio_id: int = 1,
    codigo_passaporte: str = "",
    doc_cliente: str = "",
) -> List[Any]:
    if funcionario_model is None:
        return []
    db = session_factory()
    try:
        q = db.query(funcionario_model).filter(funcionario_model.escritorio_id == int(escritorio_id or 1))
        cod = str(codigo_passaporte or "").strip().upper()
        doc = _so_digitos(doc_cliente)
        if cod:
            q = q.filter(funcionario_model.codigo_passaporte == cod)
        elif doc:
            q = q.filter(funcionario_model.doc_cliente == doc)
        return q.order_by(funcionario_model.codigo_passaporte.asc(), funcionario_model.id.asc()).all()
    finally:
        db.close()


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
            if ident_norm in {
                _normalizar_chave(getattr(f, "login", "")),
                _normalizar_chave(getattr(f, "email", "")),
                _normalizar_chave(getattr(f, "nome_funcionario", "")),
            } and _verificar_senha_func(senha_raw, getattr(f, "senha_hash", "")):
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
            "cargo": getattr(encontrado, "cargo", "OPERADOR"),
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
) -> None:
    if funcionario_model is None or licenca_model is None:
        return
    esc_num = int(escritorio_id or 1)
    db = session_factory()
    try:
        passaportes = (
            db.query(licenca_model)
            .filter(licenca_model.escritorio_id == esc_num)
            .order_by(licenca_model.id.asc())
            .all()
        )
        mapa_pass_doc: Dict[str, Any] = {}
        for p in passaportes:
            d_p = _so_digitos(getattr(p, "doc_cliente", ""))
            if d_p and d_p not in mapa_pass_doc:
                mapa_pass_doc[d_p] = p

        if not mapa_pass_doc:
            return

        existentes_fp = (
            db.query(funcionario_model)
            .filter(funcionario_model.escritorio_id == esc_num)
            .all()
        )
        chaves_existentes = {
            (str(getattr(f, "codigo_passaporte", "") or "").strip().upper(), _normalizar_chave(getattr(f, "login", "")))
            for f in existentes_fp
        }
        adicionou = False

        if usuario_cliente_model is not None:
            for uc in db.query(usuario_cliente_model).filter(usuario_cliente_model.escritorio_id == esc_num).all():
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
                        escritorio_id=esc_num,
                        codigo_passaporte=cod_p,
                        doc_cliente=d_uc,
                        nome_empresa=str(getattr(p_match, "nome_cliente", "") or "")[:220],
                        nome_funcionario=str(getattr(uc, "nome", "") or login_c)[:140],
                        login=login_c[:120],
                        email=str(getattr(uc, "email", "") or "")[:180],
                        cargo=str(getattr(uc, "papel_empresa", "") or "OPERADOR")[:80],
                        senha_hash=str(getattr(uc, "senha_hash", "") or ""),
                        ativo=bool(getattr(uc, "ativo", True)),
                    )
                )
                chaves_existentes.add((cod_p, login_c))
                adicionou = True

        if usuario_model is not None:
            for u in db.query(usuario_model).filter(usuario_model.escritorio_id == esc_num).all():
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
                        escritorio_id=esc_num,
                        codigo_passaporte=cod_p,
                        doc_cliente=d_u,
                        nome_empresa=str(getattr(p_match, "nome_cliente", "") or "")[:220],
                        nome_funcionario=str(getattr(u, "nome", "") or login_u)[:140],
                        login=login_u[:120],
                        email=str(getattr(u, "email", "") or "")[:180],
                        cargo=str(getattr(u, "papel", "") or "OPERADOR")[:80],
                        senha_hash=str(getattr(u, "senha_hash", "") or ""),
                        ativo=bool(getattr(u, "ativo", True)),
                    )
                )
                chaves_existentes.add((cod_p, login_u))
                adicionou = True

        if adicionou:
            db.commit()
    except Exception:
        db.rollback()
    finally:
        db.close()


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
    st.markdown("#### 👥 Funcionários Vinculados por Passaporte / Empresa")
    st.caption(
        "Cada funcionário fica separado e vinculado diretamente ao passaporte e ao CNPJ/CPF da empresa."
    )

    if funcionario_model is None or licenca_model is None:
        st.warning("Modelo de funcionários ou passaportes indisponível.")
        return

    esc_num = int(escritorio_id or 1)
    doc_rest = somente_digitos_fn(doc_cliente_restrito)
    sincronizar_funcionarios_existentes_passaporte(
        session_factory=session_factory,
        funcionario_model=funcionario_model,
        licenca_model=licenca_model,
        usuario_model=usuario_model,
        usuario_cliente_model=usuario_cliente_model,
        escritorio_id=esc_num,
    )

    db = session_factory()
    try:
        q_pass = db.query(licenca_model).filter(licenca_model.escritorio_id == esc_num)
        if doc_rest:
            q_pass = q_pass.filter(licenca_model.doc_cliente == doc_rest)
        passaportes = q_pass.order_by(licenca_model.id.desc()).all()

        q_func = db.query(funcionario_model).filter(funcionario_model.escritorio_id == esc_num)
        if doc_rest:
            q_func = q_func.filter(funcionario_model.doc_cliente == doc_rest)
        funcionarios = q_func.order_by(funcionario_model.codigo_passaporte.asc(), funcionario_model.id.asc()).all()
    finally:
        db.close()

    if not passaportes:
        st.info("Nenhum passaporte cadastrado para vincular funcionários.")
        return

    mapa_pass: Dict[str, Any] = {}
    for p in passaportes:
        cod_p = str(getattr(p, "codigo_passaporte", "") or "").strip().upper()
        doc_p = somente_digitos_fn(getattr(p, "doc_cliente", ""))
        nome_p = str(getattr(p, "nome_cliente", "") or "").strip()
        rotulo = f"{cod_p} — {nome_p} ({formatar_doc_fn(doc_p)}) [{getattr(p, 'status', 'ATIVA')}]"
        mapa_pass[rotulo] = p

    filtro_opcoes = ["TODOS OS PASSAPORTES"] + list(mapa_pass.keys())
    filtro_sel = st.selectbox("Filtrar Funcionários por Passaporte", filtro_opcoes, key="filtro_func_por_passaporte")

    funcs_exibidos = list(funcionarios)
    if filtro_sel != "TODOS OS PASSAPORTES":
        p_filt = mapa_pass[filtro_sel]
        cod_filt = str(getattr(p_filt, "codigo_passaporte", "") or "").strip().upper()
        funcs_exibidos = [
            f for f in funcs_exibidos if str(getattr(f, "codigo_passaporte", "") or "").strip().upper() == cod_filt
        ]

    if funcs_exibidos:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "ID": f.id,
                        "Passaporte": f.codigo_passaporte,
                        "CNPJ / CPF Empresa": formatar_doc_fn(f.doc_cliente),
                        "Empresa": f.nome_empresa or "",
                        "Funcionário": f.nome_funcionario,
                        "Login": f.login,
                        "Cargo": f.cargo,
                        "Ativo": "Sim" if f.ativo else "Não",
                    }
                    for f in funcs_exibidos
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("Nenhum funcionário vinculado ao passaporte selecionado.")

    st.divider()
    st.markdown("##### Vincular Novo Funcionário ao Passaporte")
    pass_alvo_lbl = st.selectbox("Passaporte da Empresa *", list(mapa_pass.keys()), key="sel_pass_vinc_func")
    pass_alvo = mapa_pass[pass_alvo_lbl]
    cod_alvo = str(getattr(pass_alvo, "codigo_passaporte", "") or "").strip().upper()
    doc_alvo = somente_digitos_fn(getattr(pass_alvo, "doc_cliente", ""))
    nome_emp_alvo = str(getattr(pass_alvo, "nome_cliente", "") or "").strip()

    with st.form("form_vincular_func_passaporte", clear_on_submit=True):
        st.caption(f"Vínculo: Passaporte **{cod_alvo}** | Empresa: **{nome_emp_alvo}** ({formatar_doc_fn(doc_alvo)})")
        c1, c2, c3 = st.columns(3)
        nome_f = c1.text_input("Nome do Funcionário *")
        login_f = c2.text_input("Login de Acesso *", placeholder="ex.: maria.empresa")
        cargo_f = c3.selectbox("Cargo / Perfil", ["OPERADOR", "ANALISTA", "GESTOR"])

        c4, c5, c6 = st.columns(3)
        email_f = c4.text_input("E-mail (opcional)")
        senha_f = c5.text_input("Senha *", type="password")
        ativo_f = c6.checkbox("Funcionário ativo", value=True)

        if st.form_submit_button("Salvar Funcionário no Passaporte", type="primary"):
            nome_limpo = " ".join((nome_f or "").strip().split())
            login_limpo = _normalizar_chave(login_f)
            email_limpo = (email_f or "").strip().lower()
            if not nome_limpo or not login_limpo or len(senha_f or "") < 6:
                st.warning("Informe o nome do funcionário, o login e uma senha com pelo menos 6 caracteres.")
            else:
                db_s = session_factory()
                try:
                    duplicado = (
                        db_s.query(funcionario_model)
                        .filter(
                            funcionario_model.codigo_passaporte == cod_alvo,
                            funcionario_model.login == login_limpo,
                        )
                        .first()
                    )
                    if duplicado:
                        st.error("Já existe um funcionário com esse login vinculado a este passaporte.")
                    else:
                        db_s.add(
                            funcionario_model(
                                escritorio_id=esc_num,
                                codigo_passaporte=cod_alvo,
                                doc_cliente=doc_alvo,
                                nome_empresa=nome_emp_alvo[:220],
                                nome_funcionario=nome_limpo[:140],
                                login=login_limpo[:120],
                                email=email_limpo[:180],
                                cargo=cargo_f,
                                senha_hash=hash_senha_funcionario(senha_f),
                                ativo=bool(ativo_f),
                            )
                        )
                        db_s.commit()
                        if callable(registrar_log_fn):
                            try:
                                registrar_log_fn(
                                    session_factory,
                                    esc_num,
                                    usuario_id_logado if isinstance(usuario_id_logado, int) else None,
                                    "VINCULAR_FUNCIONARIO_PASSAPORTE",
                                    f"Funcionário '{nome_limpo}' ({login_limpo}) vinculado ao passaporte {cod_alvo} ({formatar_doc_fn(doc_alvo)}).",
                                )
                            except Exception:
                                pass
                        st.success(f"Funcionário '{nome_limpo}' vinculado ao passaporte {cod_alvo}.")
                        st.rerun()
                finally:
                    db_s.close()

    if funcionarios:
        st.divider()
        st.markdown("##### Gerenciar Funcionário Vinculado ao Passaporte")
        mapa_f_sel = {
            f"#{f.id} [{f.codigo_passaporte}] — {f.nome_funcionario} ({f.login})": f for f in funcionarios
        }
        f_sel_lbl = st.selectbox("Selecionar Funcionário", list(mapa_f_sel.keys()), key="sel_func_pass_gerir")
        f_sel = mapa_f_sel[f_sel_lbl]

        g1, g2 = st.columns(2)
        if g1.button("Ativar / Desativar Funcionário", key=f"btn_toggle_fp_{f_sel.id}", use_container_width=True):
            db_t = session_factory()
            try:
                obj_t = db_t.query(funcionario_model).filter(funcionario_model.id == int(f_sel.id)).first()
                if obj_t:
                    obj_t.ativo = not bool(obj_t.ativo)
                    db_t.commit()
            finally:
                db_t.close()
            st.success("Status do funcionário atualizado.")
            st.rerun()

        if g2.button("🗑️ Excluir Funcionário", key=f"btn_del_fp_{f_sel.id}", use_container_width=True):
            db_d = session_factory()
            try:
                db_d.query(funcionario_model).filter(funcionario_model.id == int(f_sel.id)).delete(synchronize_session=False)
                db_d.commit()
            finally:
                db_d.close()
            st.success("Funcionário removido do passaporte.")
            st.rerun()
