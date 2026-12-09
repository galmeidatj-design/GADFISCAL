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
    return False


def _is_modo_cliente() -> bool:
    """Retorna True quando o contexto ativo é modo cliente (ou não está em modo interno)."""
    return not _is_modo_interno_ativo()


def garantir_embed_modo_cliente(deve_redirecionar: Optional[bool] = None) -> None:
    """Garante embed=true na URL via JS redirecionamento apenas quando não está em modo interno."""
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
            js_redirect = (
                "<script>"
                "(function(){"
                "try{"
                "const u=new URL(window.location.href);"
                "if(u.searchParams.get('modo')==='interno')return;"
                "if(u.searchParams.get('embed')!=='true'){"
                "u.searchParams.set('embed','true');"
                "window.location.replace(u.toString());"
                "}"
                "}catch(_e){}"
                "})();"
                "</script>"
            )
            if hasattr(st, "html"):
                st.html(js_redirect)
            else:
                st.markdown(js_redirect, unsafe_allow_html=True)
    except Exception:
        pass


def ocultar_chrome_streamlit(forcar_ocultar: Optional[bool] = None) -> None:
    """Oculta e bloqueia o botão Fullscreen e elementos do host do Streamlit via CSS + JS no modo cliente."""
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
    js_chrome = (
        "<script>"
        "(function(){"
        "var sels=['[data-testid=\"stToolbar\"]','[data-testid=\"stHeaderActionElements\"]',"
        "'[data-testid=\"stDecoration\"]','[data-testid=\"stStatusWidget\"]',"
        "'[data-testid=\"stAppDeployButton\"]','[data-testid=\"manage-app-button\"]',"
        "'[data-testid=\"stFullScreenFrame\"]','[data-testid=\"stIframeResizerAnchor\"]',"
        "'[data-testid=\"StyledFullScreenButton\"]','button[title*=\"fullscreen\" i]',"
        "'button[aria-label*=\"fullscreen\" i]','.stDeployButton','[class*=\"viewerBadge\"]',"
        "'[class*=\"profileContainer\"]','[class*=\"profilePreview\"]',"
        "'a[href*=\"github.com\"]','a[href*=\"streamlit.io\"]','a[href*=\"share.streamlit.io\"]',"
        "'#MainMenu','footer'];"
        "function bloquearFullscreenEmDoc(doc){"
        "if(!doc||doc.__gadfFullscreenBlocked)return;"
        "doc.__gadfFullscreenBlocked=true;"
        "function interceptar(e){"
        "var alvo=e.target;"
        "if(!alvo||!alvo.closest)return;"
        "var containerFs=alvo.closest('[data-testid=\"stFullScreenFrame\"], [data-testid=\"StyledFullScreenButton\"], [title*=\"fullscreen\" i], [aria-label*=\"fullscreen\" i]');"
        "var txt=((alvo.innerText||alvo.textContent||alvo.getAttribute('aria-label')||alvo.getAttribute('title')||'')+'').trim().toLowerCase();"
        "if(containerFs||txt.indexOf('fullscreen')!==-1){"
        "e.preventDefault();"
        "e.stopPropagation();"
        "if(typeof e.stopImmediatePropagation==='function'){e.stopImmediatePropagation();}"
        "return false;"
        "}"
        "}"
        "['click','mousedown','pointerdown','dblclick','touchstart'].forEach(function(ev){"
        "doc.addEventListener(ev,interceptar,true);"
        "});"
        "try{"
        "var win=doc.defaultView;"
        "if(win&&win.Element&&win.Element.prototype&&!win.Element.prototype.__gadfOrigRequestFullscreen){"
        "win.Element.prototype.__gadfOrigRequestFullscreen=win.Element.prototype.requestFullscreen;"
        "win.Element.prototype.requestFullscreen=function(){return Promise.resolve();};"
        "}"
        "if(win&&win.HTMLElement&&win.HTMLElement.prototype&&!win.HTMLElement.prototype.__gadfOrigRequestFullscreen){"
        "win.HTMLElement.prototype.__gadfOrigRequestFullscreen=win.HTMLElement.prototype.requestFullscreen;"
        "win.HTMLElement.prototype.requestFullscreen=function(){return Promise.resolve();};"
        "}"
        "if(win&&win.document&&!win.document.__gadfOrigExitFullscreen){"
        "win.document.__gadfOrigExitFullscreen=win.document.exitFullscreen;"
        "win.document.exitFullscreen=function(){return Promise.resolve();};"
        "}"
        "}catch(_e){}"
        "}"
        "function hideInDoc(doc){"
        "if(!doc)return;"
        "try{"
        "bloquearFullscreenEmDoc(doc);"
        "sels.forEach(function(s){"
        "doc.querySelectorAll(s).forEach(function(el){"
        "el.style.setProperty('display','none','important');"
        "el.style.setProperty('visibility','hidden','important');"
        "el.style.setProperty('opacity','0','important');"
        "el.style.setProperty('pointer-events','none','important');"
        "});"
        "});"
        "doc.querySelectorAll('header a, header button, a, button, div, span').forEach(function(el){"
        "if(!el||el.id==='root')return;"
        "var t=((el.innerText||el.textContent||el.getAttribute('aria-label')||el.getAttribute('title')||'')+'').trim().toLowerCase();"
        "var h=(el.getAttribute('href')||'').toLowerCase();"
        "if(t==='fullscreen'||t==='built with streamlit'||t.indexOf('fullscreen')!==-1||t.indexOf('built with streamlit')!==-1||"
        "h.indexOf('github.com')!==-1||h.indexOf('streamlit.io')!==-1||"
        "t.indexOf('fork')!==-1||t.indexOf('github')!==-1||t.indexOf('deploy')!==-1||t.indexOf('manage')!==-1){"
        "var alvo=(el.tagName==='A'||el.tagName==='BUTTON')&&el.parentElement&&el.parentElement.childElementCount<=2?el.parentElement:el;"
        "alvo.style.setProperty('display','none','important');"
        "alvo.style.setProperty('visibility','hidden','important');"
        "alvo.style.setProperty('opacity','0','important');"
        "alvo.style.setProperty('pointer-events','none','important');"
        "}"
        "});"
        "doc.querySelectorAll('body > div, body > span, body > a').forEach(function(el){"
        "if(el.id==='root')return;"
        "var cs=window.getComputedStyle(el);"
        "var b=parseInt(cs.bottom||'999',10);"
        "var r=parseInt(cs.right||'999',10);"
        "var l=parseInt(cs.left||'999',10);"
        "if((cs.position==='fixed'||cs.position==='sticky')&&b<=110&&(r<=260||l<=260)){"
        "el.style.setProperty('display','none','important');"
        "}"
        "});"
        "}catch(_e){}"
        "}"
        "function hideChrome(){"
        "hideInDoc(document);"
        "try{"
        "if(window.parent&&window.parent!==window&&window.parent.document){"
        "hideInDoc(window.parent.document);"
        "}"
        "}catch(_e){}"
        "try{"
        "if(window.top&&window.top!==window&&window.top.document){"
        "hideInDoc(window.top.document);"
        "}"
        "}catch(_e){}"
        "}"
        "hideChrome();"
        "if(document.documentElement&&typeof MutationObserver!=='undefined'){"
        "new MutationObserver(hideChrome).observe(document.documentElement,{childList:true,subtree:true});"
        "}"
        "try{"
        "if(window.parent&&window.parent!==window&&window.parent.document&&window.parent.document.documentElement&&typeof MutationObserver!=='undefined'){"
        "new MutationObserver(hideChrome).observe(window.parent.document.documentElement,{childList:true,subtree:true});"
        "}"
        "}catch(_e){}"
        "})();"
        "</script>"
    )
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
    """Cria ou reaproveita o modelo ORM de usuários vinculados a cada CNPJ/CPF cliente."""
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
    """Resolve o limite máximo de usuários para o CNPJ com base na licença/passaporte ou padrão."""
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
    """Garante ao menos um usuário GESTOR vinculado ao CNPJ quando o cliente entra pelo passaporte."""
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
    """Renderiza a gestão de usuários/funcionários isolada por CNPJ no modo interno."""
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
    """Autentica um usuário/funcionário ativo exclusivamente pelo nome do funcionário e senha."""
    nome_norm = _normalizar_nome(nome_funcionario)
    if not nome_norm or not senha:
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
            if _normalizar_nome(getattr(u, "nome", "")) == nome_norm
            and _verificar_senha_cliente_hash(senha, getattr(u, "senha_hash", ""))
        ]
        if len(validos) == 1:
            return validos[0]
        return None
    finally:
        db.close()
