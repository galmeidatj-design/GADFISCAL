from typing import Any, Dict, List

import pandas as pd
import streamlit as st


def renderizar_auditoria_sistema_gestor(
    session_factory: Any,
    log_auditoria_model: Any,
    usuario_model: Any,
    escritorio_id: int,
    papel_logado: str,
) -> None:
    """Exibe para o gestor o histórico detalhado do que cada funcionário fez no sistema."""
    if str(papel_logado or "").upper() not in {"GESTOR", "ADMIN"}:
        st.warning("Acesso à auditoria do sistema restrito ao gestor.")
        return

    st.markdown("#### 🕵️ Auditoria do Sistema — Ações por Funcionário")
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
        )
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

    linhas: List[Dict[str, Any]] = []
    for lg in logs or []:
        uid_lg = getattr(lg, "usuario_id", None)
        if uid_lg is not None:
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

        detalhe_val = getattr(lg, "detalhes", None)
        if detalhe_val is None:
            detalhe_val = getattr(lg, "detalhe", "")

        linhas.append(
            {
                "ID": getattr(lg, "id", ""),
                "Data/Hora": data_hora_str,
                "Funcionário": nome_func,
                "Ação": getattr(lg, "acao", "") or "",
                "Detalhe": detalhe_val or "",
            }
        )

    if not linhas:
        st.info("Nenhuma ação registrada na auditoria do sistema até o momento.")
        return

    df_logs = pd.DataFrame(linhas)
    c1, c2, c3 = st.columns([2, 1.5, 1.5])
    funcs_opcoes = ["TODOS"] + sorted(df_logs["Funcionário"].astype(str).unique().tolist())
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
