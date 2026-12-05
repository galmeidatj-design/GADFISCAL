from typing import Any, Callable, Dict, List, Optional, Tuple
import hashlib
import hmac
import inspect
import streamlit as st


def _somente_digitos(valor: Any) -> str:
    return "".join(ch for ch in str(valor or "") if ch.isdigit())


def _extrair_campo(obj: Any, *nomes: str) -> Any:
    if obj is None:
        return None
    for nome in nomes:
        if isinstance(obj, dict) and nome in obj:
            return obj[nome]
        if hasattr(obj, nome):
            return getattr(obj, nome)
    return None


def _conferir_segredo(senha_informada: str, esperado: Any, usr: Any = None) -> bool:
    """
    Compara a senha informada com o segredo armazenado no usuário gestor:
    - Suporta senha em texto puro
    - Suporta SHA-256 simples (64 hex chars)
    - Suporta formato salt$hash / pbkdf2 / werkzeug / bcrypt quando aplicável
    - Suporta método próprio no objeto (ex.: usr.verificar_senha(senha) / usr.check_password(senha))
    """
    senha = (senha_informada or "").strip()
    if not senha:
        return False

    if usr is not None:
        for method_name in ("verificar_senha", "check_password", "validar_senha", "verify_password"):
            fn = getattr(usr, method_name, None)
            if callable(fn):
                try:
                    if fn(senha):
                        return True
                except Exception:
                    pass

    if not esperado:
        return False

    esp = str(esperado).strip()

    # PBKDF2 / Werkzeug / Django / Passlib
    if esp.startswith(("pbkdf2:", "pbkdf2_sha256$", "scrypt:")):
        try:
            from werkzeug.security import check_password_hash
            if check_password_hash(esp, senha):
                return True
        except Exception:
            pass

    if esp.startswith(("$2a$", "$2b$", "$2y$")):
        try:
            import bcrypt
            if bcrypt.checkpw(senha.encode("utf-8"), esp.encode("utf-8")):
                return True
        except Exception:
            pass

    # Formato salt:sha256 ou salt$sha256
    for sep in ("$", ":"):
        if sep in esp:
            partes = esp.split(sep)
            if len(partes) == 2:
                salt, h_armazenado = partes[0].strip(), partes[1].strip()
                if len(h_armazenado) == 64 and all(c in "0123456789abcdefABCDEF" for c in h_armazenado):
                    d1 = hashlib.sha256(f"{salt}{senha}".encode("utf-8")).hexdigest()
                    d2 = hashlib.sha256(f"{senha}{salt}".encode("utf-8")).hexdigest()
                    d3 = hashlib.sha256(f"{salt}:{senha}".encode("utf-8")).hexdigest()
                    if any(
                        hmac.compare_digest(d, h_armazenado.lower())
                        for d in (d1, d2, d3)
                    ):
                        return True

    # SHA-256 hexadecimal direto (64 chars)
    if len(esp) == 64 and all(c in "0123456789abcdefABCDEF" for c in esp):
        digest = hashlib.sha256(senha.encode("utf-8")).hexdigest()
        if hmac.compare_digest(digest, esp.lower()):
            return True

    return hmac.compare_digest(senha, esp)


def _resolver_cnpj_empresa(
    session_factory: Optional[Callable[[], Any]] = None,
    escritorio_model: Any = None,
    escritorio_id: Optional[int] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    doc_gestor_alvo: Optional[str] = None,
    lote_model: Any = None,
    lote_id: Optional[int] = None,
    documento_model: Any = None,
    doc_cliente_alvo: Optional[str] = None,
) -> str:
    """Resolve o CNPJ/CPF/documento da empresa alvo."""
    for candidato in (cnpj_empresa_alvo, doc_gestor_alvo, doc_cliente_alvo):
        if candidato and str(candidato).strip().upper() != "TODOS":
            digs = _somente_digitos(candidato)
            if digs:
                return digs

    try:
        ss = getattr(st, "session_state", None)
        if ss is not None:
            for k in (
                "cliente_doc_autenticado",
                "cnpj_empresa_ativa",
                "cnpj_ativo",
                "empresa_cnpj",
                "cnpj_selecionado",
                "cpf_cnpj_ativo",
                "cliente_cnpj",
                "doc_empresa_ativa",
            ):
                val = _somente_digitos(ss.get(k))
                if val:
                    return val
    except Exception:
        pass

    if session_factory is not None:
        db = session_factory()
        try:
            if lote_model is not None and lote_id is not None:
                lote = db.query(lote_model).filter(lote_model.id == int(lote_id)).first()
                if lote is not None:
                    for attr in ("cnpj_empresa", "cnpj_emitente", "cnpj", "cpf_cnpj", "documento", "doc_cliente"):
                        val = _somente_digitos(_extrair_campo(lote, attr))
                        if val:
                            return val

            if documento_model is not None and lote_id is not None and hasattr(documento_model, "lote_id"):
                doc_row = (
                    db.query(documento_model)
                    .filter(documento_model.lote_id == int(lote_id))
                    .first()
                )
                if doc_row is not None:
                    val = _somente_digitos(_extrair_campo(doc_row, "cnpj_emitente", "cnpj_empresa", "cnpj", "doc_cliente"))
                    if val:
                        return val

            if escritorio_model is not None and escritorio_id is not None:
                esc = db.query(escritorio_model).filter(escritorio_model.id == int(escritorio_id)).first()
                if esc is not None:
                    for attr in ("cnpj", "cpf_cnpj", "cnpj_cpf", "documento", "cpf", "passaporte_doc", "doc_cliente"):
                        val = _somente_digitos(_extrair_campo(esc, attr))
                        if val:
                            return val
        except Exception:
            pass
        finally:
            db.close()

    return ""


def _descobrir_modelos_usuario(session_factory: Optional[Callable[[], Any]] = None, usuario_model: Any = None) -> List[Any]:
    """Localiza modelos SQLAlchemy de usuários da empresa (incluindo classes criadas via factory)."""
    modelos: List[Any] = []
    if usuario_model is not None:
        modelos.append(usuario_model)

    try:
        import sys
        for mod_name in ("usuarios_cliente", "__main__"):
            mod = sys.modules.get(mod_name)
            if mod is not None:
                for attr_name in dir(mod):
                    obj = getattr(mod, attr_name, None)
                    if inspect.isclass(obj) and hasattr(obj, "__tablename__") and obj not in modelos:
                        tname = str(getattr(obj, "__tablename__", "")).lower()
                        if any(k in tname for k in ("usuario_cliente", "usuarios_cliente", "usuario", "user")):
                            modelos.append(obj)
    except Exception:
        pass

    if session_factory is not None:
        try:
            db = session_factory()
            try:
                bind = db.get_bind()
                if bind is not None and hasattr(bind, "registry"):
                    for mapper in bind.registry.mappers:
                        cls_ = mapper.class_
                        tname = str(getattr(cls_, "__tablename__", "")).lower()
                        if any(k in tname for k in ("usuario_cliente", "usuarios_cliente", "usuario", "user")) and cls_ not in modelos:
                            modelos.append(cls_)
            finally:
                db.close()
        except Exception:
            pass

    return modelos


def _carregar_usuarios_empresa_automatico(
    session_factory: Optional[Callable[[], Any]] = None,
    usuario_model: Any = None,
    escritorio_id: Optional[int] = None,
    cnpj_empresa_alvo: Optional[str] = None,
) -> List[Any]:
    """
    Descobre os usuários da empresa mesmo quando o app.py não passa `usuario_model`
    ou `usuarios_empresa` explicitamente.
    """
    candidatos: List[Any] = []
    modelos_para_tentar = _descobrir_modelos_usuario(session_factory=session_factory, usuario_model=usuario_model)

    if session_factory is not None and modelos_para_tentar:
        db = session_factory()
        try:
            for mod in modelos_para_tentar:
                q = db.query(mod)
                if escritorio_id is not None and hasattr(mod, "escritorio_id"):
                    q = q.filter(mod.escritorio_id == int(escritorio_id))
                rows = q.all()
                if rows:
                    candidatos.extend(rows)
        except Exception:
            pass
        finally:
            db.close()

    if not candidatos:
        try:
            ss = getattr(st, "session_state", None)
            if ss is not None:
                for k in (
                    "usuarios_empresa",
                    "lista_usuarios_empresa",
                    "usuarios_cliente",
                    "usuarios_cadastrados",
                ):
                    val = ss.get(k)
                    if isinstance(val, list) and val:
                        candidatos.extend(val)
                        break
        except Exception:
            pass

    return candidatos


def _usuario_eh_gestor_da_empresa(
    usr: Any,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
    escritorio_id: Optional[int] = None,
) -> bool:
    """Identifica o usuário habilitado com perfil GESTOR para o CNPJ/CPF/documento da empresa."""
    papel = str(
        _extrair_campo(usr, "papel_empresa", "papel", "perfil", "perfil_empresa", "tipo", "role") or ""
    ).strip().upper()
    if papel != "GESTOR":
        return False

    ativo = _extrair_campo(usr, "ativo", "is_active", "habilitado")
    if ativo is False:
        return False

    if escritorio_id is not None:
        usr_esc_id = _extrair_campo(usr, "escritorio_id", "empresa_id", "tenant_id")
        if usr_esc_id is not None and int(usr_esc_id) != int(escritorio_id):
            return False

    login_usr = str(_extrair_campo(usr, "login", "usuario", "username", "email") or "").strip().lower()
    if login_gestor_alvo and login_usr == str(login_gestor_alvo).strip().lower():
        return True

    cnpj_alvo_dig = _somente_digitos(cnpj_empresa_alvo)
    doc_usr = _somente_digitos(
        _extrair_campo(
            usr,
            "doc_cliente",
            "cnpj_empresa",
            "cnpj",
            "cpf_cnpj",
            "cpf",
            "documento",
            "doc_usuario",
            "cnpj_cpf",
        )
    )

    if cnpj_alvo_dig:
        if doc_usr and doc_usr == cnpj_alvo_dig:
            return True
        if login_usr.startswith("gestor."):
            sufixo = _somente_digitos(login_usr.split(".", 1)[1])
            if sufixo and cnpj_alvo_dig.endswith(sufixo):
                return True
        if not doc_usr and escritorio_id is not None:
            return True
        return False

    return True


def _validar_via_usuarios_cliente_fn(
    senha_informada: str,
    session_factory: Optional[Callable[[], Any]] = None,
    usuario_model: Any = None,
    escritorio_id: Optional[int] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
) -> Tuple[bool, Optional[str]]:
    """
    Usa a função de autenticação do `usuarios_cliente.py` (incluindo `autenticar_usuario_vinculado`)
    para validar a senha contra os logins/usuários GESTOR da empresa.
    """
    try:
        import usuarios_cliente as uc  # type: ignore
    except Exception:
        return False, None

    logins_possiveis: List[str] = []
    if login_gestor_alvo:
        logins_possiveis.append(str(login_gestor_alvo).strip())

    cnpj_dig = _somente_digitos(cnpj_empresa_alvo)
    if len(cnpj_dig) >= 6:
        for cand_login in (f"gestor.{cnpj_dig[-6:]}", f"gestor.{cnpj_dig}"):
            if cand_login not in logins_possiveis:
                logins_possiveis.append(cand_login)

    candidatos = _carregar_usuarios_empresa_automatico(
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=escritorio_id,
        cnpj_empresa_alvo=cnpj_dig,
    )
    for usr in candidatos:
        if _usuario_eh_gestor_da_empresa(
            usr=usr,
            cnpj_empresa_alvo=cnpj_dig,
            login_gestor_alvo=login_gestor_alvo,
            escritorio_id=escritorio_id,
        ):
            for campo in ("login", "usuario", "username", "email", "nome"):
                lg = str(_extrair_campo(usr, campo) or "").strip()
                if lg and lg not in logins_possiveis:
                    logins_possiveis.append(lg)

    modelos_uc = _descobrir_modelos_usuario(session_factory=session_factory, usuario_model=usuario_model)

    auth_fns = [
        getattr(uc, name, None)
        for name in (
            "autenticar_usuario_vinculado",
            "autenticar_usuario_cliente",
            "validar_login_cliente",
            "autenticar_usuario",
            "verificar_login_usuario",
        )
        if callable(getattr(uc, name, None))
    ]

    if not auth_fns or not logins_possiveis:
        return False, None

    for fn in auth_fns:
        sig = inspect.signature(fn)
        params = list(sig.parameters.keys())
        for lg in logins_possiveis:
            for mod_cand in (modelos_uc or [None]):
                try:
                    kwargs: Dict[str, Any] = {}
                    if "session_factory" in params and session_factory is not None:
                        kwargs["session_factory"] = session_factory
                    if mod_cand is not None:
                        for p_mod in ("usuario_cliente_model", "usuario_model", "model"):
                            if p_mod in params:
                                kwargs[p_mod] = mod_cand
                    if "escritorio_id" in params and escritorio_id is not None:
                        kwargs["escritorio_id"] = int(escritorio_id)
                    for p_cnpj in ("cnpj_empresa", "cnpj", "cpf_cnpj", "documento", "doc_cliente"):
                        if p_cnpj in params and cnpj_dig:
                            kwargs[p_cnpj] = cnpj_dig
                    for p_login in ("login_ou_email", "login", "usuario", "username", "email"):
                        if p_login in params:
                            kwargs[p_login] = lg
                    for p_senha in ("senha", "password"):
                        if p_senha in params:
                            kwargs[p_senha] = senha_informada

                    res = fn(**kwargs) if kwargs else fn(lg, senha_informada)
                    if isinstance(res, tuple) and len(res) >= 1 and res[0]:
                        usr_obj = res[1] if len(res) > 1 else None
                        papel = str(
                            _extrair_campo(usr_obj, "papel_empresa", "papel", "perfil") or "GESTOR"
                        ).upper()
                        if papel == "GESTOR":
                            return True, lg
                    elif isinstance(res, dict) and res:
                        papel = str(
                            _extrair_campo(res, "papel_empresa", "papel", "perfil") or "GESTOR"
                        ).upper()
                        if papel == "GESTOR":
                            return True, lg
                    elif res is True:
                        return True, lg
                    elif res and not isinstance(res, (bool, tuple, dict, str)):
                        papel = str(
                            _extrair_campo(res, "papel_empresa", "papel", "perfil") or "GESTOR"
                        ).upper()
                        if papel == "GESTOR":
                            return True, lg
                except Exception:
                    continue

    return False, None


def verificar_senha_gestor_usuario(
    senha_informada: str,
    session_factory: Optional[Callable[[], Any]] = None,
    usuario_model: Any = None,
    escritorio_id: Optional[int] = None,
    usuarios_empresa: Optional[List[Any]] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
    escritorio_model: Any = None,
    lote_model: Any = None,
    lote_id: Optional[int] = None,
    documento_model: Any = None,
    doc_cliente_alvo: Optional[str] = None,
) -> Tuple[bool, Optional[str]]:
    """
    Valida a senha especificamente contra o usuário habilitado com perfil GESTOR
    vinculado ao CNPJ/CPF/documento da empresa.
    """
    senha = (senha_informada or "").strip()
    if not senha:
        return False, None

    alvo_cnpj = _resolver_cnpj_empresa(
        session_factory=session_factory,
        escritorio_model=escritorio_model,
        escritorio_id=escritorio_id,
        cnpj_empresa_alvo=cnpj_empresa_alvo,
        doc_gestor_alvo=doc_gestor_alvo,
        lote_model=lote_model,
        lote_id=lote_id,
        documento_model=documento_model,
        doc_cliente_alvo=doc_cliente_alvo,
    )

    candidatos: List[Any] = list(usuarios_empresa or gestores_cadastrados or [])
    if not candidatos:
        candidatos = _carregar_usuarios_empresa_automatico(
            session_factory=session_factory,
            usuario_model=usuario_model,
            escritorio_id=escritorio_id,
            cnpj_empresa_alvo=alvo_cnpj,
        )

    gestores_habilitados = [
        usr
        for usr in candidatos
        if _usuario_eh_gestor_da_empresa(
            usr=usr,
            cnpj_empresa_alvo=alvo_cnpj,
            login_gestor_alvo=login_gestor_alvo,
            escritorio_id=escritorio_id,
        )
    ]

    for usr in gestores_habilitados:
        segredo_usr = _extrair_campo(
            usr,
            "senha_hash",
            "password_hash",
            "hash_senha",
            "senha",
            "password",
        )
        if _conferir_segredo(senha, segredo_usr, usr=usr):
            ident = (
                str(_extrair_campo(usr, "login", "usuario", "username", "nome", "nome_funcionario") or "").strip()
                or _somente_digitos(_extrair_campo(usr, "cpf", "cnpj", "cpf_cnpj", "documento", "doc_cliente"))
                or "GESTOR"
            )
            return True, ident

    ok_uc, ident_uc = _validar_via_usuarios_cliente_fn(
        senha_informada=senha,
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=escritorio_id,
        cnpj_empresa_alvo=alvo_cnpj,
        login_gestor_alvo=login_gestor_alvo,
    )
    if ok_uc:
        return True, ident_uc

    if not gestores_habilitados and not candidatos:
        if hash_gestor_esperado and _conferir_segredo(senha, hash_gestor_esperado):
            return True, login_gestor_alvo or alvo_cnpj or "GESTOR"
        if senha_gestor_esperada and _conferir_segredo(senha, senha_gestor_esperada):
            return True, login_gestor_alvo or alvo_cnpj or "GESTOR"

    return False, None


def verificar_senha_gestor(
    senha_informada: str,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
    session_factory: Optional[Callable[[], Any]] = None,
    usuario_model: Any = None,
    escritorio_id: Optional[int] = None,
    usuarios_empresa: Optional[List[Any]] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
    doc_gestor_alvo: Optional[str] = None,
    escritorio_model: Any = None,
    lote_model: Any = None,
    lote_id: Optional[int] = None,
    documento_model: Any = None,
    doc_cliente_alvo: Optional[str] = None,
) -> bool:
    """Compatibilidade: retorna True apenas se a senha pertencer ao usuário GESTOR habilitado da empresa."""
    ok, _ = verificar_senha_gestor_usuario(
        senha_informada=senha_informada,
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=escritorio_id,
        usuarios_empresa=usuarios_empresa,
        gestores_cadastrados=gestores_cadastrados,
        cnpj_empresa_alvo=cnpj_empresa_alvo,
        login_gestor_alvo=login_gestor_alvo,
        doc_gestor_alvo=doc_gestor_alvo,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
        escritorio_model=escritorio_model,
        lote_model=lote_model,
        lote_id=lote_id,
        documento_model=documento_model,
        doc_cliente_alvo=doc_cliente_alvo,
    )
    return ok


def _autorizacao_gestor_valida(
    exigir_senha_gestor: bool,
    senha_gestor: str,
    session_factory: Optional[Callable[[], Any]] = None,
    usuario_model: Any = None,
    escritorio_id: Optional[int] = None,
    usuarios_empresa: Optional[List[Any]] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
    escritorio_model: Any = None,
    lote_model: Any = None,
    lote_id: Optional[int] = None,
    documento_model: Any = None,
    doc_cliente_alvo: Optional[str] = None,
) -> Tuple[bool, str, Optional[str]]:
    """Valida a senha do usuário com perfil GESTOR habilitado para o CNPJ/CPF/documento da empresa."""
    if not exigir_senha_gestor:
        return True, "", None

    if not (senha_gestor or "").strip():
        return False, "Informe a senha do usuário GESTOR habilitado para esta empresa.", None

    ok, gestor_id = verificar_senha_gestor_usuario(
        senha_informada=senha_gestor,
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=escritorio_id,
        usuarios_empresa=usuarios_empresa,
        gestores_cadastrados=gestores_cadastrados,
        cnpj_empresa_alvo=cnpj_empresa_alvo,
        login_gestor_alvo=login_gestor_alvo,
        doc_gestor_alvo=doc_gestor_alvo,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
        escritorio_model=escritorio_model,
        lote_model=lote_model,
        lote_id=lote_id,
        documento_model=documento_model,
        doc_cliente_alvo=doc_cliente_alvo,
    )
    if not ok:
        return (
            False,
            "Senha inválida ou não pertence ao usuário GESTOR habilitado deste CNPJ/CPF. Exclusão bloqueada.",
            None,
        )

    return True, "", gestor_id


def excluir_lotes_escritorio(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    lote_ids: List[int],
    confirmado: bool,
    usuario_papel: str = "OPERADOR",
    exigir_senha_gestor: bool = True,
    senha_gestor: str = "",
    usuario_model: Any = None,
    escritorio_model: Any = None,
    usuarios_empresa: Optional[List[Any]] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, str, int, int]:
    """Exclui um ou múltiplos lotes de importação e seus documentos/itens vinculados dentro do escritório."""
    if not confirmado:
        return False, "Marque a confirmação explícita antes de excluir os lotes.", 0, 0

    lids = list(dict.fromkeys(int(x) for x in (lote_ids or []) if x is not None))
    if not lids:
        return False, "Selecione ao menos um lote para excluir.", 0, 0

    esc_id = int(escritorio_id)
    primeiro_lote_id = lids[0]

    autorizado, motivo_auth, gestor_id = _autorizacao_gestor_valida(
        exigir_senha_gestor=exigir_senha_gestor,
        senha_gestor=senha_gestor,
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=esc_id,
        usuarios_empresa=usuarios_empresa,
        gestores_cadastrados=gestores_cadastrados,
        cnpj_empresa_alvo=cnpj_empresa_alvo,
        login_gestor_alvo=login_gestor_alvo,
        doc_gestor_alvo=doc_gestor_alvo,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
        escritorio_model=escritorio_model,
        lote_model=lote_model,
        lote_id=primeiro_lote_id,
        documento_model=documento_model,
    )
    if exigir_senha_gestor and not autorizado:
        return False, motivo_auth, 0, 0

    db = session_factory()
    try:
        lotes_encontrados = (
            db.query(lote_model)
            .filter(lote_model.id.in_(lids), lote_model.escritorio_id == esc_id)
            .all()
        )
        if not lotes_encontrados:
            return False, "Nenhum dos lotes selecionados foi encontrado para este escritório.", 0, 0

        ids_validos = [int(l.id) for l in lotes_encontrados]

        doc_ids = [
            row[0]
            for row in db.query(documento_model.id)
            .filter(
                documento_model.escritorio_id == esc_id,
                documento_model.lote_id.in_(ids_validos),
            )
            .all()
        ]
        if doc_ids:
            db.query(item_model).filter(
                item_model.escritorio_id == esc_id,
                item_model.documento_id.in_(doc_ids),
            ).delete(synchronize_session=False)

        db.query(documento_model).filter(
            documento_model.escritorio_id == esc_id,
            documento_model.lote_id.in_(ids_validos),
        ).delete(synchronize_session=False)

        db.query(lote_model).filter(
            lote_model.id.in_(ids_validos),
            lote_model.escritorio_id == esc_id,
        ).delete(synchronize_session=False)

        db.commit()
        extra_auth = f" (autorizado por {gestor_id})" if gestor_id else ""
        lotes_fmt = ", ".join(f"#{i}" for i in ids_validos)
        return (
            True,
            f"{len(ids_validos)} lote(s) ({lotes_fmt}) e {len(doc_ids)} documento(s) vinculado(s) removidos com segurança{extra_auth}.",
            len(ids_validos),
            len(doc_ids),
        )
    except Exception as exc:
        db.rollback()
        return False, f"Erro ao excluir lotes: {exc}", 0, 0
    finally:
        db.close()


def excluir_lote_escritorio(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    lote_id: int,
    confirmado: bool,
    usuario_papel: str = "OPERADOR",
    exigir_senha_gestor: bool = True,
    senha_gestor: str = "",
    usuario_model: Any = None,
    escritorio_model: Any = None,
    usuarios_empresa: Optional[List[Any]] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, str]:
    """Exclui um lote de importação e seus documentos/itens vinculados dentro do escritório."""
    ok, msg, _, _ = excluir_lotes_escritorio(
        session_factory=session_factory,
        lote_model=lote_model,
        documento_model=documento_model,
        item_model=item_model,
        escritorio_id=escritorio_id,
        lote_ids=[int(lote_id)],
        confirmado=confirmado,
        usuario_papel=usuario_papel,
        exigir_senha_gestor=exigir_senha_gestor,
        senha_gestor=senha_gestor,
        usuario_model=usuario_model,
        escritorio_model=escritorio_model,
        usuarios_empresa=usuarios_empresa,
        gestores_cadastrados=gestores_cadastrados,
        cnpj_empresa_alvo=cnpj_empresa_alvo,
        login_gestor_alvo=login_gestor_alvo,
        doc_gestor_alvo=doc_gestor_alvo,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
    )
    return ok, msg


def limpar_dados_escritorio(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    doc_cliente_alvo: Optional[str] = None,
    somente_digitos_fn: Optional[Callable[[Any], str]] = None,
    usuario_papel: str = "OPERADOR",
    confirmado: bool = False,
    palavra_confirmacao: str = "",
    exigir_senha_gestor: bool = True,
    senha_gestor: str = "",
    usuario_model: Any = None,
    escritorio_model: Any = None,
    usuarios_empresa: Optional[List[Any]] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, str, int]:
    """Remove documentos e lotes de um cliente específico ou de todo o escritório com travas."""
    if not confirmado:
        return False, "Marque a caixa de confirmação para executar a limpeza.", 0

    digitos_fn = somente_digitos_fn or _somente_digitos
    esc_id = int(escritorio_id)
    alvo_raw = (doc_cliente_alvo or "TODOS").strip()
    cnpj_limpo = digitos_fn(alvo_raw) if alvo_raw and alvo_raw != "TODOS" else ""

    autorizado, motivo_auth, _ = _autorizacao_gestor_valida(
        exigir_senha_gestor=exigir_senha_gestor,
        senha_gestor=senha_gestor,
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=esc_id,
        usuarios_empresa=usuarios_empresa,
        gestores_cadastrados=gestores_cadastrados,
        cnpj_empresa_alvo=cnpj_empresa_alvo,
        login_gestor_alvo=login_gestor_alvo,
        doc_gestor_alvo=doc_gestor_alvo,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
        escritorio_model=escritorio_model,
        documento_model=documento_model,
        doc_cliente_alvo=cnpj_limpo or None,
    )
    if exigir_senha_gestor and not autorizado:
        return False, motivo_auth, 0

    if not cnpj_limpo:
        if (palavra_confirmacao or "").strip().upper() != "CONFIRMAR":
            return False, "Digite CONFIRMAR para liberar a limpeza completa do escritório.", 0

    db = session_factory()
    try:
        if cnpj_limpo:
            docs_alvo = (
                db.query(documento_model)
                .filter(
                    documento_model.escritorio_id == esc_id,
                    documento_model.cnpj_emitente == cnpj_limpo,
                )
                .all()
            )
            doc_ids = [d.id for d in docs_alvo]
            lote_ids = {d.lote_id for d in docs_alvo if d.lote_id}

            if doc_ids:
                db.query(item_model).filter(
                    item_model.escritorio_id == esc_id,
                    item_model.documento_id.in_(doc_ids),
                ).delete(synchronize_session=False)
                db.query(documento_model).filter(
                    documento_model.escritorio_id == esc_id,
                    documento_model.id.in_(doc_ids),
                ).delete(synchronize_session=False)

            for lid in lote_ids:
                restantes = (
                    db.query(documento_model)
                    .filter(
                        documento_model.escritorio_id == esc_id,
                        documento_model.lote_id == lid,
                    )
                    .count()
                )
                if restantes == 0:
                    db.query(lote_model).filter(
                        lote_model.escritorio_id == esc_id,
                        lote_model.id == lid,
                    ).delete(synchronize_session=False)

            db.commit()
            return True, f"Removidos {len(doc_ids)} documento(s) do cliente selecionado.", len(doc_ids)

        qtd_total = (
            db.query(documento_model)
            .filter(documento_model.escritorio_id == esc_id)
            .count()
        )
        db.query(item_model).filter(item_model.escritorio_id == esc_id).delete(synchronize_session=False)
        db.query(documento_model).filter(documento_model.escritorio_id == esc_id).delete(synchronize_session=False)
        db.query(lote_model).filter(lote_model.escritorio_id == esc_id).delete(synchronize_session=False)
        db.commit()
        return True, f"Documentos e lotes do escritório removidos ({qtd_total} doc(s)).", qtd_total
    except Exception as exc:
        db.rollback()
        return False, f"Erro ao limpar dados: {exc}", 0
    finally:
        db.close()


def renderizar_manutencao_sidebar(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    cnpjs_carteira: List[str],
    usuario_papel: str,
    somente_digitos_fn: Callable[[Any], str],
    formatar_doc_fn: Callable[[Any], str],
    exigir_senha_gestor: bool = True,
    usuario_model: Any = None,
    escritorio_model: Any = None,
    usuarios_empresa: Optional[List[Any]] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> None:
    """Renderiza o bloco seguro de manutenção de dados na barra lateral."""
    with st.expander("🧹 Manutenção de Dados"):
        st.caption("Exporte seus relatórios antes de remover registros. Operações são definitivas.")
        alvo_limpeza = st.selectbox(
            "Escopo da Limpeza",
            ["TODOS"] + list(cnpjs_carteira),
            format_func=lambda x: "Todo o Escritório" if x == "TODOS" else f"Apenas {formatar_doc_fn(x)}",
            key="escopo_limpeza_cpf_cnpj",
        )

        limpeza_geral = alvo_limpeza == "TODOS"
        confirmar_chk = st.checkbox(
            "Confirmo que desejo excluir permanentemente os dados do escopo escolhido.",
            key="chk_confirmar_manutencao_sidebar",
        )

        palavra_txt = ""
        palavra_ok = True
        if limpeza_geral:
            palavra_txt = st.text_input(
                "Digite CONFIRMAR para limpar todo o escritório",
                value="",
                key="txt_confirmar_limpeza_geral",
            )
            palavra_ok = palavra_txt.strip().upper() == "CONFIRMAR"

        senha_gestor_txt = ""
        if exigir_senha_gestor:
            senha_gestor_txt = st.text_input(
                "Senha do usuário GESTOR",
                type="password",
                value="",
                key="pwd_gestor_manutencao_sidebar",
            )

        bloqueado = (not confirmar_chk) or (not palavra_ok)

        cnpj_selecionado = None if limpeza_geral else somente_digitos_fn(alvo_limpeza)

        if st.button("Limpar Docs e Lotes", use_container_width=True, disabled=bloqueado):
            ok, msg, _ = limpar_dados_escritorio(
                session_factory=session_factory,
                lote_model=lote_model,
                documento_model=documento_model,
                item_model=item_model,
                escritorio_id=escritorio_id,
                doc_cliente_alvo=alvo_limpeza,
                somente_digitos_fn=somente_digitos_fn,
                usuario_papel=usuario_papel,
                confirmado=confirmar_chk,
                palavra_confirmacao=palavra_txt,
                exigir_senha_gestor=exigir_senha_gestor,
                senha_gestor=senha_gestor_txt,
                usuario_model=usuario_model,
                escritorio_model=escritorio_model,
                usuarios_empresa=usuarios_empresa,
                gestores_cadastrados=gestores_cadastrados,
                cnpj_empresa_alvo=cnpj_selecionado or cnpj_empresa_alvo,
                login_gestor_alvo=login_gestor_alvo,
                doc_gestor_alvo=cnpj_selecionado or doc_gestor_alvo,
                senha_gestor_esperada=senha_gestor_esperada,
                hash_gestor_esperado=hash_gestor_esperado,
            )
            if ok:
                st.success(msg)
                st.rerun()
            else:
                st.error(msg)


def renderizar_exclusao_lote(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    lotes: List[Any],
    usuario_papel: str = "OPERADOR",
    exigir_senha_gestor: bool = True,
    usuario_model: Any = None,
    escritorio_model: Any = None,
    usuarios_empresa: Optional[List[Any]] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    cnpj_empresa_alvo: Optional[str] = None,
    login_gestor_alvo: Optional[str] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> None:
    """Renderiza a seleção múltipla (e individual) e exclusão segura de lotes importados."""
    if not lotes:
        return

    lote_map: Dict[str, int] = {}
    for l in lotes:
        dt_str = l.criado_em.strftime("%d/%m %H:%M") if getattr(l, "criado_em", None) else ""
        suporte = f" • {dt_str}" if dt_str else ""
        lbl = f"Lote #{l.id} — {l.nome_arquivo}{suporte}"
        lote_map[lbl] = int(l.id)

    opcoes_labels = list(lote_map.keys())
    st.markdown("**Selecionar Lotes para Excluir**")

    c_sel_all, c_clear_all = st.columns([1, 1])
    ms_key = "ms_lotes_excluir_seguro"
    if st.session_state.pop("limpar_ms_lotes_excluir", False):
        st.session_state[ms_key] = []
    if ms_key not in st.session_state:
        st.session_state[ms_key] = [opcoes_labels[0]] if opcoes_labels else []
    else:
        st.session_state[ms_key] = [x for x in st.session_state[ms_key] if x in lote_map]

    msg_sucesso_previa = st.session_state.pop("msg_exclusao_lote_sucesso", None)
    if msg_sucesso_previa:
        st.success(msg_sucesso_previa)

    with c_sel_all:
        if st.button("Selecionar Todos os Lotes", key="btn_sel_todos_lotes", use_container_width=True):
            st.session_state[ms_key] = list(opcoes_labels)
            st.rerun()
    with c_clear_all:
        if st.button("Limpar Seleção", key="btn_limpar_sel_lotes", use_container_width=True):
            st.session_state[ms_key] = []
            st.rerun()

    lotes_del_lbls = st.multiselect(
        "Escolha um ou mais lotes",
        options=opcoes_labels,
        key=ms_key,
        placeholder="Selecione um ou mais lotes...",
    )
    lote_ids_escolhidos = [lote_map[lbl] for lbl in lotes_del_lbls if lbl in lote_map]
    qtd_escolhidos = len(lote_ids_escolhidos)

    st.caption(
        f"{qtd_escolhidos} lote(s) selecionado(s) para exclusão."
        if qtd_escolhidos > 0
        else "Nenhum lote selecionado no momento."
    )

    confirmar_lote = st.checkbox(
        "Confirmo a exclusão definitiva do(s) lote(s) selecionado(s) e de seus documentos/itens associados.",
        key="chk_confirmar_exclusao_lote",
    )

    senha_gestor_txt = ""
    if exigir_senha_gestor:
        senha_gestor_txt = st.text_input(
            "Senha do usuário GESTOR",
            type="password",
            value="",
            key="pwd_gestor_exclusao_lote",
        )

    btn_label = (
        f"🗑️ Excluir {qtd_escolhidos} Lote(s) Selecionado(s)"
        if qtd_escolhidos > 1
        else "🗑️ Excluir Lote Selecionado"
    )
    pode_excluir = bool(confirmar_lote and qtd_escolhidos > 0)

    if st.button(btn_label, disabled=not pode_excluir, key="btn_excluir_lote_seguro"):
        ok, msg, _, _ = excluir_lotes_escritorio(
            session_factory=session_factory,
            lote_model=lote_model,
            documento_model=documento_model,
            item_model=item_model,
            escritorio_id=escritorio_id,
            lote_ids=lote_ids_escolhidos,
            confirmado=confirmar_lote,
            usuario_papel=usuario_papel,
            exigir_senha_gestor=exigir_senha_gestor,
            senha_gestor=senha_gestor_txt,
            usuario_model=usuario_model,
            escritorio_model=escritorio_model,
            usuarios_empresa=usuarios_empresa,
            gestores_cadastrados=gestores_cadastrados,
            cnpj_empresa_alvo=cnpj_empresa_alvo,
            login_gestor_alvo=login_gestor_alvo,
            doc_gestor_alvo=doc_gestor_alvo,
            senha_gestor_esperada=senha_gestor_esperada,
            hash_gestor_esperado=hash_gestor_esperado,
        )
        if ok:
            st.session_state["limpar_ms_lotes_excluir"] = True
            st.session_state["msg_exclusao_lote_sucesso"] = msg
            st.rerun()
        else:
            st.error(msg)
