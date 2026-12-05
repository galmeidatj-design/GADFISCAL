from typing import Any, Callable, Dict, List, Optional, Tuple
import hashlib
import hmac
import streamlit as st


def _somente_digitos(valor: Any) -> str:
    return "".join(ch for ch in str(valor or "") if ch.isdigit())


def _extrair_campo(obj: Any, *nomes: str) -> Any:
    for nome in nomes:
        if isinstance(obj, dict) and nome in obj:
            return obj[nome]
        if hasattr(obj, nome):
            return getattr(obj, nome)
    return None


def _conferir_segredo(senha_informada: str, esperado: Any) -> bool:
    """Compara senha em texto puro ou hash SHA-256 usando hmac.compare_digest."""
    senha = (senha_informada or "").strip()
    if not senha or not esperado:
        return False

    esp = str(esperado).strip()
    # Se parecer um hash SHA-256 hexadecimal (64 chars), testa digest e também texto puro por segurança
    if len(esp) == 64 and all(c in "0123456789abcdefABCDEF" for c in esp):
        digest = hashlib.sha256(senha.encode("utf-8")).hexdigest()
        if hmac.compare_digest(digest, esp.lower()):
            return True

    return hmac.compare_digest(senha, esp)


def verificar_senha_gestor_usuario(
    senha_informada: str,
    session_factory: Optional[Callable[[], Any]] = None,
    usuario_model: Any = None,
    escritorio_id: Optional[int] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, Optional[str]]:
    """
    Valida a senha do gestor contra o(s) usuário(s) cadastrado(s) como GESTOR (ou ADMIN)
    vinculado(s) ao CNPJ/CPF do escritório/usuário.
    Retorna (True, documento_gestor_validado) ou (False, None).
    """
    senha = (senha_informada or "").strip()
    if not senha:
        return False, None

    alvo_digitos = _somente_digitos(doc_gestor_alvo)
    candidatos: List[Any] = list(gestores_cadastrados or [])

    if not candidatos and session_factory is not None and usuario_model is not None:
        db = session_factory()
        try:
            query = db.query(usuario_model)
            if escritorio_id is not None and hasattr(usuario_model, "escritorio_id"):
                query = query.filter(usuario_model.escritorio_id == int(escritorio_id))
            if hasattr(usuario_model, "papel"):
                query = query.filter(usuario_model.papel.in_(["GESTOR", "gestor", "ADMIN", "admin"]))
            elif hasattr(usuario_model, "perfil"):
                query = query.filter(usuario_model.perfil.in_(["GESTOR", "gestor", "ADMIN", "admin"]))
            elif hasattr(usuario_model, "tipo"):
                query = query.filter(usuario_model.tipo.in_(["GESTOR", "gestor", "ADMIN", "admin"]))
            candidatos = query.all()
        except Exception:
            candidatos = []
        finally:
            db.close()

    for usr in candidatos:
        papel = str(
            _extrair_campo(usr, "papel", "perfil", "tipo", "role") or ""
        ).strip().upper()
        ativo = _extrair_campo(usr, "ativo", "is_active", "habilitado")
        if ativo is False:
            continue

        doc_usr = _somente_digitos(
            _extrair_campo(
                usr,
                "cpf",
                "cnpj",
                "cpf_cnpj",
                "documento",
                "doc_gestor",
                "cnpj_cpf",
                "usuario_doc",
            )
        )
        if alvo_digitos and doc_usr != alvo_digitos:
            continue

        if papel and papel not in {"GESTOR", "ADMIN"} and not alvo_digitos:
            continue

        segredo_usr = _extrair_campo(
            usr,
            "senha_hash",
            "password_hash",
            "hash_senha",
            "senha",
            "password",
        )
        if _conferir_segredo(senha, segredo_usr):
            return True, doc_usr or None

    # Fallback explícito apenas quando não há lista/modelo de usuários ou quando informado diretamente
    if not candidatos:
        if hash_gestor_esperado and _conferir_segredo(senha, hash_gestor_esperado):
            return True, alvo_digitos or None
        if senha_gestor_esperada and _conferir_segredo(senha, senha_gestor_esperada):
            return True, alvo_digitos or None

    return False, None


def verificar_senha_gestor(
    senha_informada: str,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
    session_factory: Optional[Callable[[], Any]] = None,
    usuario_model: Any = None,
    escritorio_id: Optional[int] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    doc_gestor_alvo: Optional[str] = None,
) -> bool:
    """Compatibilidade: retorna True se a senha pertencer a um usuário gestor válido."""
    ok, _ = verificar_senha_gestor_usuario(
        senha_informada=senha_informada,
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=escritorio_id,
        gestores_cadastrados=gestores_cadastrados,
        doc_gestor_alvo=doc_gestor_alvo,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
    )
    return ok


def _autorizacao_gestor_valida(
    exigir_senha_gestor: bool,
    senha_gestor: str,
    session_factory: Optional[Callable[[], Any]] = None,
    usuario_model: Any = None,
    escritorio_id: Optional[int] = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, str, Optional[str]]:
    """Valida a senha ligada ao CPF/CNPJ cadastrado como usuário gestor."""
    if not exigir_senha_gestor:
        return True, "", None

    if not (senha_gestor or "").strip():
        return False, "Informe a senha do usuário gestor (CPF/CNPJ) para autorizar a exclusão.", None

    ok, doc_validado = verificar_senha_gestor_usuario(
        senha_informada=senha_gestor,
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=escritorio_id,
        gestores_cadastrados=gestores_cadastrados,
        doc_gestor_alvo=doc_gestor_alvo,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
    )
    if not ok:
        return (
            False,
            "Senha inválida para o usuário gestor vinculado ao CPF/CNPJ. Exclusão bloqueada.",
            None,
        )

    return True, "", doc_validado


def excluir_lote_escritorio(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    lote_id: int,
    confirmado: bool,
    usuario_papel: str = "AUDITOR",
    exigir_senha_gestor: bool = True,
    senha_gestor: str = "",
    usuario_model: Any = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, str]:
    """Exclui um lote de importação e seus documentos/itens vinculados dentro do escritório."""
    if not confirmado:
        return False, "Marque a confirmação explícita antes de excluir o lote."

    esc_id = int(escritorio_id)
    lid = int(lote_id)

    autorizado, motivo_auth, _ = _autorizacao_gestor_valida(
        exigir_senha_gestor=exigir_senha_gestor,
        senha_gestor=senha_gestor,
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=esc_id,
        gestores_cadastrados=gestores_cadastrados,
        doc_gestor_alvo=doc_gestor_alvo,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
    )
    if exigir_senha_gestor and not autorizado:
        return False, motivo_auth

    papel_norm = (usuario_papel or "").strip().upper()
    if papel_norm and papel_norm not in {"ADMIN", "GESTOR", "AUDITOR", "OPERADOR", "FUNCIONARIO", "USUARIO", "USER"} and not autorizado:
        return False, f"Permissão insuficiente para excluir lotes (perfil atual: {papel_norm})."

    db = session_factory()
    try:
        lote = (
            db.query(lote_model)
            .filter(lote_model.id == lid, lote_model.escritorio_id == esc_id)
            .first()
        )
        if not lote:
            return False, "Lote não encontrado para este escritório."

        doc_ids = [
            row[0]
            for row in db.query(documento_model.id)
            .filter(
                documento_model.escritorio_id == esc_id,
                documento_model.lote_id == lid,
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
            documento_model.lote_id == lid,
        ).delete(synchronize_session=False)

        db.query(lote_model).filter(
            lote_model.id == lid,
            lote_model.escritorio_id == esc_id,
        ).delete(synchronize_session=False)

        db.commit()
        return True, f"Lote #{lid} e {len(doc_ids)} documento(s) vinculado(s) removidos com segurança."
    except Exception as exc:
        db.rollback()
        return False, f"Erro ao excluir lote: {exc}"
    finally:
        db.close()


def limpar_dados_escritorio(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    doc_cliente_alvo: Optional[str] = None,
    somente_digitos_fn: Optional[Callable[[Any], str]] = None,
    usuario_papel: str = "AUDITOR",
    confirmado: bool = False,
    palavra_confirmacao: str = "",
    exigir_senha_gestor: bool = True,
    senha_gestor: str = "",
    usuario_model: Any = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, str, int]:
    """Remove documentos e lotes de um cliente específico ou de todo o escritório com travas."""
    if not confirmado:
        return False, "Marque a caixa de confirmação para executar a limpeza.", 0

    digitos_fn = somente_digitos_fn or _somente_digitos
    esc_id = int(escritorio_id)
    papel_norm = (usuario_papel or "").strip().upper()
    alvo_raw = (doc_cliente_alvo or "TODOS").strip()
    cnpj_limpo = digitos_fn(alvo_raw) if alvo_raw and alvo_raw != "TODOS" else ""

    autorizado, motivo_auth, _ = _autorizacao_gestor_valida(
        exigir_senha_gestor=exigir_senha_gestor,
        senha_gestor=senha_gestor,
        session_factory=session_factory,
        usuario_model=usuario_model,
        escritorio_id=esc_id,
        gestores_cadastrados=gestores_cadastrados,
        doc_gestor_alvo=doc_gestor_alvo or (cnpj_limpo or None),
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
    )
    if exigir_senha_gestor and not autorizado:
        return False, motivo_auth, 0

    if not cnpj_limpo:
        if papel_norm not in {"ADMIN", "GESTOR"} and not autorizado:
            return False, "Apenas usuários com perfil ADMIN/GESTOR (ou senha válida de gestor) podem limpar todo o escritório.", 0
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
    gestores_cadastrados: Optional[List[Any]] = None,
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
        papel_ok = (usuario_papel or "").strip().upper() == "ADMIN"

        if limpeza_geral and not papel_ok:
            st.warning("A limpeza de todo o escritório é restrita ao perfil ADMIN.")
            return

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
                "Senha do gestor (CPF/CNPJ cadastrado)",
                type="password",
                value="",
                key="pwd_gestor_manutencao_sidebar",
            )

        bloqueado = (not confirmar_chk) or (not palavra_ok)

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
                gestores_cadastrados=gestores_cadastrados,
                doc_gestor_alvo=doc_gestor_alvo,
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
    usuario_papel: str = "AUDITOR",
    exigir_senha_gestor: bool = True,
    usuario_model: Any = None,
    gestores_cadastrados: Optional[List[Any]] = None,
    doc_gestor_alvo: Optional[str] = None,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> None:
    """Renderiza a seleção e exclusão segura de um lote importado."""
    if not lotes:
        return

    lote_map = {f"Lote #{l.id} — {l.nome_arquivo}": l.id for l in lotes}
    lote_del_lbl = st.selectbox("Selecionar Lote para Excluir", list(lote_map.keys()), key="sel_lote_excluir_seguro")
    confirmar_lote = st.checkbox(
        "Confirmo a exclusão definitiva deste lote e de seus documentos/itens associados.",
        key="chk_confirmar_exclusao_lote",
    )

    senha_gestor_txt = ""
    if exigir_senha_gestor:
        senha_gestor_txt = st.text_input(
            "Senha do gestor (CPF/CNPJ cadastrado)",
            type="password",
            value="",
            key="pwd_gestor_exclusao_lote",
        )

    if st.button("🗑️ Excluir Lote Selecionado", disabled=not confirmar_lote, key="btn_excluir_lote_seguro"):
        ok, msg = excluir_lote_escritorio(
            session_factory=session_factory,
            lote_model=lote_model,
            documento_model=documento_model,
            item_model=item_model,
            escritorio_id=escritorio_id,
            lote_id=lote_map[lote_del_lbl],
            confirmado=confirmar_lote,
            usuario_papel=usuario_papel,
            exigir_senha_gestor=exigir_senha_gestor,
            senha_gestor=senha_gestor_txt,
            usuario_model=usuario_model,
            gestores_cadastrados=gestores_cadastrados,
            doc_gestor_alvo=doc_gestor_alvo,
            senha_gestor_esperada=senha_gestor_esperada,
            hash_gestor_esperado=hash_gestor_esperado,
        )
        if ok:
            st.success(msg)
            st.rerun()
        else:
            st.error(msg)
