from datetime import datetime, timezone
from typing import Any, Callable, Dict, List, Optional

import pandas as pd
import streamlit as st


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _normalizar_doc(valor: Any, somente_digitos_fn: Callable[[Any], str]) -> str:
    return somente_digitos_fn(valor)


def _resolver_campo_doc(model: Any, candidatos: List[str]) -> Optional[Any]:
    if model is None:
        return None
    for nome_campo in candidatos:
        if hasattr(model, nome_campo):
            return getattr(model, nome_campo)
    return None


def _resolver_todos_campos_doc(model: Any, candidatos: List[str]) -> List[Any]:
    if model is None:
        return []
    return [getattr(model, c) for c in candidatos if hasattr(model, c)]


def _contar_e_excluir_vinculos_model(
    db: Any,
    model: Any,
    escritorio_id: int,
    doc_limpo: str,
    empresa_id: Any,
    somente_digitos_fn: Callable[[Any], str],
    excluir: bool = False,
) -> int:
    """
    Conta ou exclui registros vinculados a um cliente dentro de um escritório.
    Suporta modelos filtrados por escritorio_id + documento (CNPJ/CPF, emitente ou destinatário) ou empresa_id.
    """
    if model is None:
        return 0

    query = db.query(model)
    if hasattr(model, "escritorio_id"):
        query = query.filter(model.escritorio_id == escritorio_id)

    campos_doc = _resolver_todos_campos_doc(
        model,
        [
            "cnpj",
            "cpf",
            "doc_cliente",
            "documento_cliente",
            "cnpj_cliente",
            "cpf_cliente",
            "documento",
            "cnpj_emitente",
            "cnpj_destinatario",
        ],
    )
    campo_emp_id = getattr(model, "empresa_id", None)

    filtros_or = []
    if campos_doc and doc_limpo:
        for c_doc in campos_doc:
            filtros_or.append(c_doc == doc_limpo)
    if campo_emp_id is not None and empresa_id is not None:
        filtros_or.append(campo_emp_id == empresa_id)

    if not filtros_or:
        return 0

    from sqlalchemy import or_

    query_filtrada = query.filter(or_(*filtros_or))
    if not excluir:
        return query_filtrada.count()

    total = query_filtrada.delete(synchronize_session=False)
    return int(total or 0)


def carregar_mapa_cadastros_escritorio(
    session_factory: Callable[[], Any],
    empresa_model: Any,
    escritorio_id: int,
    somente_digitos_fn: Callable[[Any], str],
) -> Dict[str, Any]:
    """Carrega uma única vez o mapa {cnpj_limpo: empresa_orm} para validação em lote."""
    db = session_factory()
    try:
        cadastros = (
            db.query(empresa_model)
            .filter(empresa_model.escritorio_id == escritorio_id)
            .all()
        )
        mapa: Dict[str, Any] = {}
        for emp in cadastros or []:
            c_emp = somente_digitos_fn(getattr(emp, "cnpj", ""))
            if c_emp:
                mapa[c_emp] = emp
        return mapa
    finally:
        db.close()


def resumo_vinculos_cliente(
    session_factory: Callable[[], Any],
    escritorio_id: int,
    doc_cliente: str,
    somente_digitos_fn: Callable[[Any], str],
    empresa_model: Any = None,
    lote_model: Any = None,
    documento_model: Any = None,
) -> Dict[str, int]:
    """
    Retorna a quantidade de lotes e documentos vinculados ao cliente antes da exclusão.
    """
    doc_limpo = somente_digitos_fn(doc_cliente)
    db = session_factory()
    try:
        emp_obj = None
        empresa_id = None
        if empresa_model is not None and doc_limpo:
            q_emp = db.query(empresa_model).filter(empresa_model.cnpj == doc_limpo)
            if hasattr(empresa_model, "escritorio_id"):
                q_emp = q_emp.filter(empresa_model.escritorio_id == escritorio_id)
            emp_obj = q_emp.first()
            if emp_obj is not None:
                empresa_id = getattr(emp_obj, "id", None)

        qtd_lotes = _contar_e_excluir_vinculos_model(
            db=db,
            model=lote_model,
            escritorio_id=escritorio_id,
            doc_limpo=doc_limpo,
            empresa_id=empresa_id,
            somente_digitos_fn=somente_digitos_fn,
            excluir=False,
        )
        qtd_docs = _contar_e_excluir_vinculos_model(
            db=db,
            model=documento_model,
            escritorio_id=escritorio_id,
            doc_limpo=doc_limpo,
            empresa_id=empresa_id,
            somente_digitos_fn=somente_digitos_fn,
            excluir=False,
        )
        return {
            "cliente_encontrado": 1 if emp_obj is not None else 0,
            "lotes": qtd_lotes,
            "documentos": qtd_docs,
        }
    finally:
        db.close()


def excluir_cliente_e_vinculos(
    session_factory: Callable[[], Any],
    empresa_model: Any,
    escritorio_id: int,
    doc_cliente: str,
    somente_digitos_fn: Callable[[Any], str],
    lote_model: Any = None,
    documento_model: Any = None,
    registrar_log_fn: Optional[Callable[..., Any]] = None,
    usuario_id: Optional[int] = None,
    usuario_nome: str = "",
) -> Dict[str, Any]:
    """
    Exclui o cliente (CNPJ/CPF) vinculado ao escritorio_id juntamente com
    os lotes e documentos/XMLs vinculados, em uma única transação atômica.
    """
    doc_limpo = somente_digitos_fn(doc_cliente)
    if len(doc_limpo) not in (11, 14):
        return {
            "ok": False,
            "erro": "CNPJ/CPF inválido para exclusão.",
            "lotes_excluidos": 0,
            "documentos_excluidos": 0,
            "cliente_excluido": False,
        }

    db = session_factory()
    try:
        q_emp = db.query(empresa_model).filter(empresa_model.cnpj == doc_limpo)
        if hasattr(empresa_model, "escritorio_id"):
            q_emp = q_emp.filter(empresa_model.escritorio_id == escritorio_id)
        emp_obj = q_emp.first()

        if emp_obj is None:
            return {
                "ok": False,
                "erro": "Cliente não encontrado para a contabilidade informada.",
                "lotes_excluidos": 0,
                "documentos_excluidos": 0,
                "cliente_excluido": False,
            }

        empresa_id = getattr(emp_obj, "id", None)
        razao_social = str(getattr(emp_obj, "razao_social", "") or doc_limpo)

        # 1. Remove documentos/XMLs vinculados antes dos lotes (evita FK pendente)
        documentos_excluidos = _contar_e_excluir_vinculos_model(
            db=db,
            model=documento_model,
            escritorio_id=escritorio_id,
            doc_limpo=doc_limpo,
            empresa_id=empresa_id,
            somente_digitos_fn=somente_digitos_fn,
            excluir=True,
        )

        # 2. Remove lotes vinculados
        lotes_excluidos = _contar_e_excluir_vinculos_model(
            db=db,
            model=lote_model,
            escritorio_id=escritorio_id,
            doc_limpo=doc_limpo,
            empresa_id=empresa_id,
            somente_digitos_fn=somente_digitos_fn,
            excluir=True,
        )

        # 3. Remove o cadastro do cliente
        db.delete(emp_obj)
        db.commit()

        if callable(registrar_log_fn):
            try:
                registrar_log_fn(
                    escritorio_id,
                    usuario_id,
                    usuario_nome,
                    "EXCLUIR_CLIENTE_E_VINCULOS",
                    (
                        f"Excluído cliente {razao_social} ({doc_limpo}) da contabilidade #{escritorio_id} "
                        f"| Lotes removidos: {lotes_excluidos} | Documentos removidos: {documentos_excluidos}"
                    ),
                    doc_cliente=doc_limpo,
                )
            except Exception:
                pass

        return {
            "ok": True,
            "erro": "",
            "razao_social": razao_social,
            "doc_cliente": doc_limpo,
            "lotes_excluidos": lotes_excluidos,
            "documentos_excluidos": documentos_excluidos,
            "cliente_excluido": True,
        }
    except Exception as exc:
        db.rollback()
        return {
            "ok": False,
            "erro": f"Falha ao excluir cliente e vínculos: {exc}",
            "lotes_excluidos": 0,
            "documentos_excluidos": 0,
            "cliente_excluido": False,
        }
    finally:
        db.close()


def identificar_e_validar_xml_por_cadastro(
    doc_parseado: Dict[str, Any],
    session_factory: Callable[[], Any],
    empresa_model: Any,
    licenca_model: Any,
    fatura_model: Any,
    escritorio_id: int,
    somente_digitos_fn: Callable[[Any], str],
    formatar_doc_fn: Callable[[Any], str],
    verificar_passaporte_fn: Callable[..., Dict[str, Any]],
    exigir_cadastro_cliente: bool = False,
    doc_cliente_restrito: str = "",
    mapa_cadastros_precarregado: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Identifica o cliente vinculado à empresa de contabilidade (escritorio_id)
    por CNPJ/CPF do emitente ou destinatário. Aceita mapa_cadastros_precarregado
    para evitar consultas repetidas ao banco durante importação em lote.
    """
    emit_doc = somente_digitos_fn(doc_parseado.get("cnpj_emitente"))
    dest_doc = somente_digitos_fn(doc_parseado.get("cnpj_destinatario"))
    doc_restrito = somente_digitos_fn(doc_cliente_restrito)

    if mapa_cadastros_precarregado is not None:
        mapa_cad = mapa_cadastros_precarregado
    else:
        mapa_cad = carregar_mapa_cadastros_escritorio(
            session_factory=session_factory,
            empresa_model=empresa_model,
            escritorio_id=escritorio_id,
            somente_digitos_fn=somente_digitos_fn,
        )

    docs_xml = [d for d in (emit_doc, dest_doc) if d]
    if not docs_xml:
        return {
            "permitido": False,
            "motivo": "XML sem CNPJ/CPF de emitente ou destinatário válido.",
            "doc_identificado": "",
            "nome_cliente": "",
            "cadastrado": False,
            "codigo_passaporte": "",
        }

    if doc_restrito and doc_restrito not in docs_xml:
        return {
            "permitido": False,
            "motivo": f"Documento fora do CNPJ/CPF autenticado ({formatar_doc_fn(doc_restrito)}).",
            "doc_identificado": emit_doc or dest_doc,
            "nome_cliente": str(doc_parseado.get("nome_emitente") or ""),
            "cadastrado": False,
            "codigo_passaporte": "",
        }

    doc_cadastrado_match = next((d for d in docs_xml if d in mapa_cad), "")
    if doc_cadastrado_match:
        emp_match = mapa_cad[doc_cadastrado_match]
        nome_match = str(
            getattr(emp_match, "razao_social", None)
            or doc_parseado.get("nome_emitente")
            or formatar_doc_fn(doc_cadastrado_match)
        )
        return {
            "permitido": True,
            "motivo": "Empresa emitente/destinatária cadastrada no sistema.",
            "doc_identificado": doc_cadastrado_match,
            "nome_cliente": nome_match,
            "cadastrado": True,
            "codigo_passaporte": "",
        }

    if doc_restrito and doc_restrito in docs_xml:
        return {
            "permitido": True,
            "motivo": "OK",
            "doc_identificado": doc_restrito,
            "nome_cliente": str(doc_parseado.get("nome_emitente") or formatar_doc_fn(doc_restrito)),
            "cadastrado": False,
            "codigo_passaporte": "",
        }

    if exigir_cadastro_cliente:
        doc_escolhido = emit_doc or dest_doc
        return {
            "permitido": False,
            "motivo": f"CNPJ/CPF {formatar_doc_fn(doc_escolhido)} não está cadastrado no sistema.",
            "doc_identificado": doc_escolhido,
            "nome_cliente": str(doc_parseado.get("nome_emitente") or formatar_doc_fn(doc_escolhido)),
            "cadastrado": False,
            "codigo_passaporte": "",
        }

    doc_escolhido = emit_doc or dest_doc
    return {
        "permitido": True,
        "motivo": "OK",
        "doc_identificado": doc_escolhido,
        "nome_cliente": str(doc_parseado.get("nome_emitente") or formatar_doc_fn(doc_escolhido)),
        "cadastrado": False,
        "codigo_passaporte": "",
    }


def _eh_equipe_contabilidade(kwargs: Dict[str, Any]) -> bool:
    papel_arg = str(
        kwargs.get("usuario_papel")
        or kwargs.get("papel")
        or st.session_state.get("usuario_papel")
        or ""
    ).strip().upper()
    papel_emp = str(
        kwargs.get("papel_empresa")
        or st.session_state.get("cliente_papel_empresa")
        or ""
    ).strip().upper()

    if papel_arg in {
        "ADMIN",
        "SUPERADMIN",
        "GESTOR",
        "AUDITOR",
        "FUNCIONARIO",
        "OPERADOR",
        "EQUIPE",
        "CONTABILIDADE",
    }:
        return True

    if papel_emp in {"GESTOR", "FUNCIONARIO", "OPERADOR", "ADMIN"}:
        return True

    return False


def renderizar_cadastro_clientes_e_passaporte(
    session_factory: Callable[[], Any],
    empresa_model: Any,
    licenca_model: Any,
    fatura_model: Any,
    escritorio_id: int,
    usuario_id: int,
    somente_digitos_fn: Callable[[Any], str],
    formatar_doc_fn: Callable[[Any], str],
    fmt_brl_fn: Callable[[Any], str],
    verificar_passaporte_fn: Callable[..., Dict[str, Any]],
    hash_credencial_fn: Optional[Callable[[str], str]] = None,
    **kwargs: Any,
) -> None:
    """
    Tela para cadastrar, gerenciar e excluir clientes (CNPJ/CPF) vinculados
    à empresa de contabilidade (escritorio_id), incluindo exclusão em cascata
    de documentos e lotes vinculados.
    """
    registrar_log_fn = kwargs.get("registrar_log_fn")
    lote_model = kwargs.get("lote_model")
    documento_model = kwargs.get("documento_model")
    permitir_exclusao = bool(kwargs.get("permitir_exclusao_cliente", True))
    usuario_nome = str(kwargs.get("usuario_nome") or st.session_state.get("usuario_nome") or "")
    doc_restrito_raw = somente_digitos_fn(
        kwargs.get("cliente_doc_restrito") or st.session_state.get("cliente_doc_autenticado")
    )
    cliente_doc_restrito = "" if _eh_equipe_contabilidade(kwargs) else doc_restrito_raw

    st.markdown("#### Cadastro de Clientes (CNPJ / CPF) da Contabilidade")
    st.caption(
        "Cadastre os clientes informando o CNPJ/CPF e dados da empresa. "
        "O vínculo é feito diretamente com a empresa de contabilidade (o cliente não precisa de passaporte)."
    )

    db = session_factory()
    try:
        q_cli = db.query(empresa_model).filter(empresa_model.escritorio_id == escritorio_id)
        if cliente_doc_restrito:
            q_cli = q_cli.filter(empresa_model.cnpj == cliente_doc_restrito)
        clientes = q_cli.order_by(empresa_model.id.desc()).all()
    finally:
        db.close()

    mapa_clientes_opcoes: Dict[str, str] = {}
    if clientes:
        linhas_view: List[Dict[str, Any]] = []
        for cli in clientes:
            doc_c = somente_digitos_fn(getattr(cli, "cnpj", ""))
            razao_c = str(getattr(cli, "razao_social", "") or "")
            doc_fmt = formatar_doc_fn(doc_c)
            if doc_c:
                mapa_clientes_opcoes[f"{doc_fmt} — {razao_c or 'Sem razão social'}"] = doc_c
            linhas_view.append(
                {
                    "ID": getattr(cli, "id", ""),
                    "CNPJ / CPF": doc_fmt,
                    "Razão Social / Nome": razao_c,
                    "Regime": str(getattr(cli, "regime", "") or ""),
                    "Vínculo": f"Contabilidade #{escritorio_id}",
                    "Observação": str(getattr(cli, "observacao", "") or ""),
                }
            )
        st.dataframe(pd.DataFrame(linhas_view), use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum cliente cadastrado ainda. Utilize o formulário abaixo para cadastrar o primeiro CNPJ/CPF.")

    st.markdown("##### Cadastrar / Atualizar Cliente Vinculado à Contabilidade")
    with st.form("form_cadastro_cliente_contabilidade"):
        f1, f2, f3 = st.columns(3)
        doc_in = f1.text_input("CNPJ ou CPF do Cliente *", placeholder="00.000.000/0001-00 ou 000.000.000-00")
        razao_in = f2.text_input("Razão Social / Nome do Cliente *", placeholder="Ex.: Empresa Cliente Ltda")
        regime_in = f3.selectbox("Regime Tributário", ["Lucro Real", "Lucro Presumido", "Simples Nacional", "MEI", "Outro"])

        obs_in = st.text_input("Observação / Referência", placeholder="Ex.: Cliente ativo na contabilidade")

        if st.form_submit_button("Salvar Cliente", type="primary"):
            doc_limpo = somente_digitos_fn(doc_in)
            if len(doc_limpo) not in (11, 14):
                st.error("Informe um CNPJ (14 dígitos) ou CPF (11 dígitos) válido.")
            elif cliente_doc_restrito and doc_limpo != cliente_doc_restrito:
                st.error(f"Seu acesso está restrito ao documento {formatar_doc_fn(cliente_doc_restrito)}.")
            elif not razao_in.strip():
                st.error("Informe a Razão Social ou Nome do cliente.")
            else:
                db_s = session_factory()
                try:
                    emp_obj = (
                        db_s.query(empresa_model)
                        .filter(empresa_model.escritorio_id == escritorio_id, empresa_model.cnpj == doc_limpo)
                        .first()
                    )
                    if emp_obj:
                        emp_obj.razao_social = razao_in.strip()
                        emp_obj.regime = regime_in
                        emp_obj.observacao = obs_in.strip()
                    else:
                        emp_obj = empresa_model(
                            escritorio_id=escritorio_id,
                            usuario_id=usuario_id,
                            cnpj=doc_limpo,
                            razao_social=razao_in.strip(),
                            regime=regime_in,
                            observacao=obs_in.strip(),
                        )
                        db_s.add(emp_obj)
                    db_s.commit()
                finally:
                    db_s.close()

                if callable(registrar_log_fn):
                    try:
                        registrar_log_fn(
                            escritorio_id,
                            usuario_id,
                            usuario_nome,
                            "SALVAR_CLIENTE_CONTABILIDADE",
                            f"Cliente {formatar_doc_fn(doc_limpo)} vinculado à contabilidade #{escritorio_id}",
                            doc_cliente=doc_limpo,
                        )
                    except Exception:
                        pass

                st.success(f"Cliente {formatar_doc_fn(doc_limpo)} salvo e vinculado à contabilidade com sucesso!")
                st.rerun()

    if permitir_exclusao and mapa_clientes_opcoes:
        st.divider()
        st.markdown("##### Excluir Cliente e Documentos / Lotes Vinculados")
        st.warning(
            "Atenção: excluir um cliente remove também todos os lotes e documentos/XMLs vinculados "
            "a ele nesta contabilidade. Esta ação não pode ser desfeita."
        )

        rotulo_escolhido = st.selectbox(
            "Selecione o cliente para excluir",
            options=list(mapa_clientes_opcoes.keys()),
            key="select_excluir_cliente_vinculos",
        )
        doc_alvo = mapa_clientes_opcoes[rotulo_escolhido]

        vinculos = resumo_vinculos_cliente(
            session_factory=session_factory,
            escritorio_id=escritorio_id,
            doc_cliente=doc_alvo,
            somente_digitos_fn=somente_digitos_fn,
            empresa_model=empresa_model,
            lote_model=lote_model,
            documento_model=documento_model,
        )

        c_m1, c_m2 = st.columns(2)
        c_m1.metric("Lotes vinculados que serão apagados", vinculos["lotes"])
        c_m2.metric("Documentos/XMLs vinculados que serão apagados", vinculos["documentos"])

        confirmar_exclusao = st.checkbox(
            f"Confirmo que desejo excluir permanentemente {rotulo_escolhido}, "
            f"juntamente com {vinculos['lotes']} lote(s) e {vinculos['documentos']} documento(s).",
            key="checkbox_confirmar_exclusao_cliente",
        )

        if st.button("Excluir Cliente e Vínculos", type="secondary", disabled=not confirmar_exclusao):
            resultado = excluir_cliente_e_vinculos(
                session_factory=session_factory,
                empresa_model=empresa_model,
                escritorio_id=escritorio_id,
                doc_cliente=doc_alvo,
                somente_digitos_fn=somente_digitos_fn,
                lote_model=lote_model,
                documento_model=documento_model,
                registrar_log_fn=registrar_log_fn,
                usuario_id=usuario_id,
                usuario_nome=usuario_nome,
            )
            if resultado["ok"]:
                st.success(
                    f"Cliente {formatar_doc_fn(doc_alvo)} excluído com sucesso! "
                    f"Lotes removidos: {resultado['lotes_excluidos']} | "
                    f"Documentos removidos: {resultado['documentos_excluidos']}."
                )
                st.rerun()
            else:
                st.error(resultado["erro"])
