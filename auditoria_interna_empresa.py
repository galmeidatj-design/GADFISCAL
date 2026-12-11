import re
from typing import Any, Dict, List, Optional, Set

import pandas as pd
import streamlit as st


def _so_digitos_aud(val: Any) -> str:
    return re.sub(r"\D", "", str(val or ""))


def renderizar_auditoria_sistema_gestor(
    session_factory: Any,
    log_auditoria_model: Any,
    usuario_model: Any,
    escritorio_id: int,
    papel_logado: str,
    doc_cliente_restrito: str = "",
    funcionario_model: Optional[Any] = None,
    licenca_model: Optional[Any] = None,
    modo_cliente: bool = False,
) -> None:
    """Exibe o histórico detalhado das ações dos funcionários; no Modo Cliente restringe aos funcionários vinculados ao passaporte da empresa."""
    papel_up = str(papel_logado or "").strip().upper()
    doc_rest = _so_digitos_aud(doc_cliente_restrito)
    escopo_empresa = bool(modo_cliente or doc_rest or papel_up == "CLIENTE")

    if not escopo_empresa and papel_up not in {"GESTOR", "ADMIN"}:
        st.warning("Acesso à auditoria do sistema restrito ao gestor.")
        return

    if escopo_empresa and not doc_rest:
        st.info("Não foi possível identificar o CNPJ/CPF vinculado ao passaporte desta empresa.")
        return

    st.markdown("#### 🕵️ Auditoria do Sistema — Ações por Funcionário")
    if escopo_empresa:
        st.caption(
            "Exibindo exclusivamente os registros dos funcionários vinculados ao passaporte desta empresa."
        )
    else:
        st.caption(
            "Acompanhe o que cada funcionário realizou no sistema "
            "(importações, regras, clientes, cadastros e alterações)."
        )

    db = session_factory()
    try:
        usuarios = (
            db.query(usuario_model)
            .filter(usuario_model.escritorio_id == int(escritorio_id))
            .all()
            if usuario_model is not None
            else []
        )

        passaportes_empresa: List[Any] = []
        codigos_pass_empresa: Set[str] = set()
        if escopo_empresa and licenca_model is not None:
            for p in db.query(licenca_model).order_by(licenca_model.id.desc()).all():
                if _so_digitos_aud(getattr(p, "doc_cliente", "")) == doc_rest:
                    passaportes_empresa.append(p)
                    cod_p = str(getattr(p, "codigo_passaporte", "") or "").strip().upper()
                    if cod_p:
                        codigos_pass_empresa.add(cod_p)

        funcionarios_passaporte: List[Any] = []
        if funcionario_model is not None:
            todos_fp = db.query(funcionario_model).order_by(funcionario_model.id.asc()).all()
            if escopo_empresa:
                funcionarios_passaporte = [
                    fn
                    for fn in todos_fp
                    if _so_digitos_aud(getattr(fn, "doc_cliente", "")) == doc_rest
                    or (
                        bool(codigos_pass_empresa)
                        and str(getattr(fn, "codigo_passaporte", "") or "").strip().upper() in codigos_pass_empresa
                    )
                ]
            else:
                funcionarios_passaporte = [
                    fn for fn in todos_fp if int(getattr(fn, "escritorio_id", 1) or 1) == int(escritorio_id)
                ]

        if escopo_empresa:
            logs = (
                db.query(log_auditoria_model)
                .order_by(log_auditoria_model.id.desc())
                .limit(1500)
                .all()
            )
        else:
            logs = (
                db.query(log_auditoria_model)
                .filter(log_auditoria_model.escritorio_id == int(escritorio_id))
                .order_by(log_auditoria_model.id.desc())
                .limit(1000)
                .all()
            )
    finally:
        db.close()

    mapa_users: Dict[int, str] = {}
    for u in usuarios or []:
        uid_val = getattr(u, "id", None)
        if uid_val is not None:
            nome_u = getattr(u, "nome", "") or f"Usuário #{uid_val}"
            email_u = getattr(u, "email", "") or ""
            mapa_users[int(uid_val)] = f"{nome_u} ({email_u})" if email_u else nome_u

    mapa_fp_chaves: Dict[str, str] = {}
    nomes_funcs_empresa: List[str] = []
    for fn in funcionarios_passaporte:
        nome_fn = str(getattr(fn, "nome_funcionario", "") or "").strip()
        login_fn = str(getattr(fn, "login", "") or "").strip()
        email_fn = str(getattr(fn, "email", "") or "").strip()
        rotulo_fn = f"{nome_fn} ({login_fn})" if (nome_fn and login_fn) else (nome_fn or login_fn or email_fn)
        if rotulo_fn and rotulo_fn not in nomes_funcs_empresa:
            nomes_funcs_empresa.append(rotulo_fn)
        for chave in (nome_fn.lower(), login_fn.lower(), email_fn.lower()):
            if chave:
                mapa_fp_chaves[chave] = rotulo_fn

    linhas: List[Dict[str, Any]] = []
    for lg in logs or []:
        detalhe_val = getattr(lg, "detalhes", None)
        if detalhe_val is None:
            detalhe_val = getattr(lg, "detalhe", "")
        det_str = str(detalhe_val or "")
        det_low = det_str.lower()
        det_up = det_str.upper()
        doc_lg = _so_digitos_aud(getattr(lg, "doc_cliente", ""))

        func_identificado = ""
        for ch_fp, rot_fp in mapa_fp_chaves.items():
            if ch_fp and ch_fp in det_low:
                func_identificado = rot_fp
                break

        if escopo_empresa:
            pertence_empresa = (
                (bool(doc_lg) and doc_lg == doc_rest)
                or (doc_rest in _so_digitos_aud(det_str))
                or any(cod in det_up for cod in codigos_pass_empresa)
                or bool(func_identificado)
            )
            if not pertence_empresa:
                continue
            if not func_identificado:
                if len(nomes_funcs_empresa) == 1:
                    func_identificado = nomes_funcs_empresa[0]
                else:
                    func_identificado = "Funcionário do Passaporte"

        uid_lg = getattr(lg, "usuario_id", None)
        if func_identificado:
            nome_func = func_identificado
        elif uid_lg is not None:
            try:
                nome_func = mapa_users.get(int(uid_lg), f"Usuário #{uid_lg}")
            except (TypeError, ValueError):
                nome_func = f"Usuário #{uid_lg}"
        else:
            nome_func = "Sistema"

        criado_em = getattr(lg, "criado_em", None)
        data_hora_str = (
            criado_em.strftime("%d/%m/%Y %H:%M:%S")
            if hasattr(criado_em, "strftime")
            else str(criado_em or "")
        )

        linhas.append(
            {
                "ID": getattr(lg, "id", ""),
                "Data/Hora": data_hora_str,
                "Funcionário": nome_func,
                "Ação": getattr(lg, "acao", "") or "",
                "Detalhe": det_str,
            }
        )

    if not linhas:
        if escopo_empresa:
            st.info("Nenhuma ação registrada para os funcionários vinculados ao passaporte desta empresa até o momento.")
        else:
            st.info("Nenhuma ação registrada na auditoria do sistema até o momento.")
        return

    df_logs = pd.DataFrame(linhas)
    c1, c2, c3 = st.columns([2, 1.5, 1.5])
    funcs_base = sorted(set(nomes_funcs_empresa + df_logs["Funcionário"].astype(str).unique().tolist())) if escopo_empresa else sorted(df_logs["Funcionário"].astype(str).unique().tolist())
    funcs_opcoes = ["TODOS"] + funcs_base
    acoes_opcoes = ["TODAS"] + sorted(df_logs["Ação"].astype(str).unique().tolist())

    sel_func = c1.selectbox("Filtrar por Funcionário", funcs_opcoes, key="aud_sys_func")
    sel_acao = c2.selectbox("Filtrar por Ação", acoes_opcoes, key="aud_sys_acao")
    busca_det = c3.text_input("Buscar no detalhe", value="", key="aud_sys_busca").strip().lower()

    df_filt = df_logs.copy()
    if sel_func != "TODOS":
        df_filt = df_filt[df_filt["Funcionário"] == sel_func]
    if sel_acao != "TODAS":
        df_filt = df_filt[df_filt["Ação"] == sel_acao]
    if busca_det:
        df_filt = df_filt[
            df_filt["Detalhe"].astype(str).str.lower().str.contains(busca_det, na=False)
            | df_filt["Funcionário"].astype(str).str.lower().str.contains(busca_det, na=False)
            | df_filt["Ação"].astype(str).str.lower().str.contains(busca_det, na=False)
        ]

    st.dataframe(df_filt, use_container_width=True, hide_index=True)
