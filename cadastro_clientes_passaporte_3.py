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
    verificar_passaporte_fn: Callable[..., Dict[str, Any]],
    exigir_cadastro_cliente: bool = False,
    doc_cliente_restrito: str = "",
) -> Dict[str, Any]:
    """
    Identifica o cliente vinculado à empresa de contabilidade (escritorio_id)
    por CNPJ/CPF do emitente ou destinatário. O cliente não exige passaporte próprio;
    o vínculo ocorre com a contabilidade.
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
    for emp in cadastros or []:
        c_emp = somente_digitos_fn(getattr(emp, "cnpj", ""))
        if c_emp:
            mapa_cad[c_emp] = emp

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

    if doc_restrito:
        if doc_restrito in docs_xml:
            return {
                "permitido": True,
                "motivo": "OK",
                "doc_identificado": doc_restrito,
                "nome_cliente": str(doc_parseado.get("nome_emitente") or formatar_doc_fn(doc_restrito)),
                "cadastrado": False,
                "codigo_passaporte": "",
            }
        return {
            "permitido": False,
            "motivo": f"Documento fora do CNPJ/CPF autenticado ({formatar_doc_fn(doc_restrito)}) e não cadastrado.",
            "doc_identificado": emit_doc or dest_doc,
            "nome_cliente": str(doc_parseado.get("nome_emitente") or ""),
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
    Tela para cadastrar e gerenciar clientes (CNPJ/CPF) vinculados
    à empresa de contabilidade (escritorio_id), sem exigir passaporte do cliente.
    """
    registrar_log_fn = kwargs.get("registrar_log_fn")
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

    if clientes:
        linhas_view: List[Dict[str, Any]] = []
        for cli in clientes:
            doc_c = somente_digitos_fn(getattr(cli, "cnpj", ""))
            linhas_view.append(
                {
                    "ID": getattr(cli, "id", ""),
                    "CNPJ / CPF": formatar_doc_fn(doc_c),
                    "Razão Social / Nome": str(getattr(cli, "razao_social", "") or ""),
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
