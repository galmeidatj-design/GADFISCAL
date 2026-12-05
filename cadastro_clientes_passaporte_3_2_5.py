from datetime import datetime, timezone
from typing import Any, Callable, Dict, List, Optional
import pandas as pd
import streamlit as st


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def identificar_e_validar_xml_por_cadastro(
    doc_parseado: Dict[str, Any],
    session_factory: Callable[[], Any],
    empresa_model: Any,
    licenca_model: Any,
    fatura_model: Any,
    escritorio_id: int,
    somente_digitos_fn: Callable[[Any], str],
    formatar_doc_fn: Callable[[Any], str],
    verificar_passaporte_fn: Optional[Callable[..., Dict[str, Any]]] = None,
    exigir_cadastro_cliente: bool = True,
    doc_cliente_restrito: str = "",
) -> Dict[str, Any]:
    """
    Identifica o cliente cadastrado (por CNPJ/CPF do emitente ou destinatário).
    O passaporte pertence apenas à empresa contratante (escritório/Matriz) que
    comprou o sistema e acessa a plataforma.
    """
    emit_doc = somente_digitos_fn(doc_parseado.get("cnpj_emitente"))
    dest_doc = somente_digitos_fn(doc_parseado.get("cnpj_destinatario"))
    doc_restrito = somente_digitos_fn(doc_cliente_restrito)

    db = session_factory()
    try:
        cadastros = (
            db.query(empresa_model)
            .filter(empresa_model.escritorio_id == escritorio_id)
            .all()
        )
    finally:
        db.close()

    mapa_cad: Dict[str, Any] = {}
    for emp in cadastros:
        c_emp = somente_digitos_fn(getattr(emp, "cnpj", ""))
        if c_emp:
            mapa_cad[c_emp] = emp

    candidatos: List[str] = []
    if doc_restrito:
        if doc_restrito in {emit_doc, dest_doc}:
            candidatos.append(doc_restrito)
        else:
            return {
                "permitido": False,
                "motivo": f"Documento fora do CNPJ/CPF autenticado ({formatar_doc_fn(doc_restrito)}).",
                "doc_identificado": emit_doc or dest_doc,
                "nome_cliente": doc_parseado.get("nome_emitente") or "",
                "cadastrado": False,
                "codigo_passaporte": "",
            }
    else:
        for c in (emit_doc, dest_doc):
            if c and c not in candidatos:
                candidatos.append(c)

    if not candidatos:
        return {
            "permitido": False,
            "motivo": "XML sem CNPJ/CPF de emitente ou destinatário válido.",
            "doc_identificado": "",
            "nome_cliente": "",
            "cadastrado": False,
            "codigo_passaporte": "",
        }

    doc_escolhido = candidatos[0]
    for c in candidatos:
        if c in mapa_cad:
            doc_escolhido = c
            break

    emp_match = mapa_cad.get(doc_escolhido)
    nome_match = (
        getattr(emp_match, "razao_social", None)
        or (doc_parseado.get("nome_emitente") if doc_escolhido == emit_doc else "")
        or formatar_doc_fn(doc_escolhido)
    )

    if exigir_cadastro_cliente and not emp_match:
        return {
            "permitido": False,
            "motivo": (
                f"CNPJ/CPF {formatar_doc_fn(doc_escolhido)} ({nome_match}) não está cadastrado "
                f"na carteira de clientes da empresa/escritório."
            ),
            "doc_identificado": doc_escolhido,
            "nome_cliente": nome_match,
            "cadastrado": False,
            "codigo_passaporte": "",
        }

    return {
        "permitido": True,
        "motivo": "Cliente identificado no cadastro.",
        "doc_identificado": doc_escolhido,
        "nome_cliente": nome_match,
        "cadastrado": bool(emp_match),
        "codigo_passaporte": "",
    }


def renderizar_cadastro_clientes(
    session_factory: Callable[[], Any],
    empresa_model: Any,
    escritorio_id: int,
    usuario_id: int,
    somente_digitos_fn: Callable[[Any], str],
    formatar_doc_fn: Callable[[Any], str],
    key_prefix: str = "",
    permitir_exclusao: bool = True,
) -> None:
    """
    Cadastro exclusivo de clientes (CNPJ/CPF) atendidos pela empresa contratante/escritório.
    O passaporte pertence apenas à empresa que comprou o sistema e acessa a plataforma.
    """
    st.markdown("#### Cadastro de Clientes (CNPJ / CPF)")
    st.caption(
        "Cadastre as empresas/clientes atendidos (CNPJ/CPF, Razão Social e Regime Tributário). "
        "O passaporte de uso fica vinculado exclusivamente à empresa/escritório que adquiriu o sistema."
    )

    filtro_key = f"filtro_cli_{key_prefix}" if key_prefix else "filtro_cli_padrao"
    busca_cli = st.text_input(
        "Filtrar clientes por CPF/CNPJ, Razão Social ou Regime",
        value="",
        key=filtro_key,
    ).strip().lower()

    db = session_factory()
    try:
        clientes = (
            db.query(empresa_model)
            .filter(empresa_model.escritorio_id == escritorio_id)
            .order_by(empresa_model.id.desc())
            .all()
        )
    finally:
        db.close()

    if busca_cli:
        clientes_filtrados = [
            c for c in clientes
            if busca_cli in (getattr(c, "cnpj", "") or "").lower()
            or busca_cli in formatar_doc_fn(getattr(c, "cnpj", "")).lower()
            or busca_cli in (getattr(c, "razao_social", "") or "").lower()
            or busca_cli in (getattr(c, "regime", "") or "").lower()
            or busca_cli in (getattr(c, "observacao", "") or "").lower()
        ]
    else:
        clientes_filtrados = clientes

    if clientes_filtrados:
        linhas_view: List[Dict[str, Any]] = []
        for cli in clientes_filtrados:
            doc_c = somente_digitos_fn(getattr(cli, "cnpj", ""))
            criado = getattr(cli, "criado_em", None)
            linhas_view.append(
                {
                    "ID": getattr(cli, "id", ""),
                    "CNPJ / CPF": formatar_doc_fn(doc_c),
                    "Razão Social / Nome": getattr(cli, "razao_social", ""),
                    "Regime Tributário": getattr(cli, "regime", ""),
                    "Observação": getattr(cli, "observacao", ""),
                    "Cadastrado em": criado.strftime("%d/%m/%Y %H:%M") if criado else "",
                }
            )
        st.dataframe(pd.DataFrame(linhas_view), use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum cliente encontrado para o filtro atual.")

    st.markdown("##### Novo Cliente / Atualizar Cadastro")
    form_key = f"form_cadastro_cliente_{key_prefix}" if key_prefix else "form_cadastro_cliente"
    with st.form(form_key):
        f1, f2, f3 = st.columns(3)
        doc_in = f1.text_input("CNPJ ou CPF do Cliente *", placeholder="00.000.000/0001-00 ou 000.000.000-00")
        razao_in = f2.text_input("Razão Social / Nome do Cliente *", placeholder="Ex.: Empresa Cliente Ltda")
        regime_in = f3.selectbox("Regime Tributário", ["Lucro Real", "Lucro Presumido", "Simples Nacional", "MEI / PF", "Outro"])
        obs_in = st.text_input("Observação / Contato / Responsável", placeholder="Ex.: Importação mensal de XML")

        if st.form_submit_button("Salvar Cliente", type="primary"):
            doc_limpo = somente_digitos_fn(doc_in)
            if len(doc_limpo) not in (11, 14):
                st.error("Informe um CNPJ (14 dígitos) ou CPF (11 dígitos) válido.")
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
                        db_s.add(
                            empresa_model(
                                escritorio_id=escritorio_id,
                                usuario_id=usuario_id,
                                cnpj=doc_limpo,
                                razao_social=razao_in.strip(),
                                regime=regime_in,
                                observacao=obs_in.strip(),
                            )
                        )
                    db_s.commit()
                finally:
                    db_s.close()

                st.success(f"Cliente {formatar_doc_fn(doc_limpo)} salvo com sucesso.")
                st.rerun()

    if permitir_exclusao and clientes:
        with st.expander("🗑️ Excluir Cliente Cadastrado", expanded=False):
            mapa_del = {
                f"#{getattr(c, 'id', '')} — {formatar_doc_fn(getattr(c, 'cnpj', ''))} • {getattr(c, 'razao_social', '')}": getattr(c, "id", None)
                for c in clientes
                if getattr(c, "id", None) is not None
            }
            if mapa_del:
                sel_key = f"sel_del_cli_{key_prefix}" if key_prefix else "sel_del_cli"
                btn_key = f"btn_del_cli_{key_prefix}" if key_prefix else "btn_del_cli"
                sel_del = st.selectbox("Selecione o cliente para remover", list(mapa_del.keys()), key=sel_key)
                if st.button("Remover Cliente Selecionado", key=btn_key):
                    db_d = session_factory()
                    try:
                        db_d.query(empresa_model).filter(
                            empresa_model.id == mapa_del[sel_del],
                            empresa_model.escritorio_id == escritorio_id,
                        ).delete(synchronize_session=False)
                        db_d.commit()
                    finally:
                        db_d.close()
                    st.success("Cliente removido do cadastro.")
                    st.rerun()


renderizar_cadastro_clientes_e_passaporte = renderizar_cadastro_clientes
