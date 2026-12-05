from typing import Any, Callable, Dict, List, Optional, Tuple
import hashlib
import hmac
import streamlit as st


def verificar_senha_gestor(
    senha_informada: str,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> bool:
    """Valida a senha do gestor (texto/segredo via secrets/env ou hash SHA-256)."""
    senha = (senha_informada or "").strip()
    if not senha:
        return False

    if hash_gestor_esperado:
        digest = hashlib.sha256(senha.encode("utf-8")).hexdigest()
        return hmac.compare_digest(digest, hash_gestor_esperado.strip().lower())

    if senha_gestor_esperada:
        return hmac.compare_digest(senha, senha_gestor_esperada.strip())

    return False


def _resolver_senha_gestor_padrao(
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[Optional[str], Optional[str]]:
    """Busca senha ou hash do gestor nos parâmetros ou em st.secrets quando disponível."""
    senha_cfg = senha_gestor_esperada
    hash_cfg = hash_gestor_esperado

    if not senha_cfg and not hash_cfg:
        try:
            secrets_obj = getattr(st, "secrets", None)
            if secrets_obj is not None:
                hash_cfg = secrets_obj.get("GESTOR_SENHA_HASH") or secrets_obj.get("gestor_senha_hash")
                senha_cfg = secrets_obj.get("GESTOR_SENHA") or secrets_obj.get("gestor_senha")
        except Exception:
            pass

    return senha_cfg, hash_cfg


def _autorizacao_gestor_valida(
    exigir_senha_gestor: bool,
    senha_gestor: str,
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, str]:
    """Valida a exigência de senha do gestor antes de operações destrutivas."""
    if not exigir_senha_gestor:
        return True, ""

    senha_cfg, hash_cfg = _resolver_senha_gestor_padrao(
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
    )

    if not senha_cfg and not hash_cfg:
        return (
            False,
            "Senha do gestor não configurada no sistema (configure GESTOR_SENHA ou GESTOR_SENHA_HASH).",
        )

    if not (senha_gestor or "").strip():
        return False, "Informe a senha do gestor para autorizar a exclusão."

    if not verificar_senha_gestor(
        senha_informada=senha_gestor,
        senha_gestor_esperada=senha_cfg,
        hash_gestor_esperado=hash_cfg,
    ):
        return False, "Senha do gestor inválida. Exclusão bloqueada."

    return True, ""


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
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, str]:
    """Exclui um lote de importação e seus documentos/itens vinculados dentro do escritório."""
    if not confirmado:
        return False, "Marque a confirmação explícita antes de excluir o lote."

    if (usuario_papel or "").strip().upper() not in {"ADMIN", "AUDITOR", "OPERADOR"}:
        return False, "Permissão insuficiente para excluir lotes."

    autorizado, motivo_auth = _autorizacao_gestor_valida(
        exigir_senha_gestor=exigir_senha_gestor,
        senha_gestor=senha_gestor,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
    )
    if not autorizado:
        return False, motivo_auth

    esc_id = int(escritorio_id)
    lid = int(lote_id)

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
    senha_gestor_esperada: Optional[str] = None,
    hash_gestor_esperado: Optional[str] = None,
) -> Tuple[bool, str, int]:
    """Remove documentos e lotes de um cliente específico ou de todo o escritório com travas."""
    if not confirmado:
        return False, "Marque a caixa de confirmação para executar a limpeza.", 0

    digitos_fn = somente_digitos_fn or (lambda v: "".join(ch for ch in str(v or "") if ch.isdigit()))
    esc_id = int(escritorio_id)
    papel_norm = (usuario_papel or "").strip().upper()
    alvo_raw = (doc_cliente_alvo or "TODOS").strip()
    cnpj_limpo = digitos_fn(alvo_raw) if alvo_raw and alvo_raw != "TODOS" else ""

    if not cnpj_limpo:
        if papel_norm != "ADMIN":
            return False, "Apenas usuários com perfil ADMIN podem limpar todo o escritório.", 0
        if (palavra_confirmacao or "").strip().upper() != "CONFIRMAR":
            return False, "Digite CONFIRMAR para liberar a limpeza completa do escritório.", 0

    autorizado, motivo_auth = _autorizacao_gestor_valida(
        exigir_senha_gestor=exigir_senha_gestor,
        senha_gestor=senha_gestor,
        senha_gestor_esperada=senha_gestor_esperada,
        hash_gestor_esperado=hash_gestor_esperado,
    )
    if not autorizado:
        return False, motivo_auth, 0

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
                "Senha do gestor",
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
            "Senha do gestor",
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
            senha_gestor_esperada=senha_gestor_esperada,
            hash_gestor_esperado=hash_gestor_esperado,
        )
        if ok:
            st.success(msg)
            st.rerun()
        else:
            st.error(msg)
