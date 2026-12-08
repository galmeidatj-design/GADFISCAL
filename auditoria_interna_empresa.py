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
    st.caption("Acompanhe o que cada funcionário realizou no sistema (importações, regras, clientes, cadastros e alterações).")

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

    mapa_users = {int(u.id): f"{u.nome} ({u.email})" for u in usuarios}

    linhas = []
    for lg in logs:
        uid_lg = getattr(lg, "usuario_id", None)
        nome_func = mapa_users.get(int(uid_lg), f"Usuário #{uid_lg}") if uid_lg is not None else "Sistema"
        linhas.append(
            {
                "ID": lg.id,
                "Data/Hora": lg.criado_em.strftime("%d/%m/%Y %H:%M:%S") if getattr(lg, "criado_em", None) else "",
                "Funcionário": nome_func,
                "Ação": getattr(lg, "acao", ""),
                "Detalhe": getattr(lg, "detalhes", None) or getattr(lg, "detalhe", "") or "",
            }
        )

    if not linhas:
        st.info("Nenhuma ação registrada na auditoria do sistema até o momento.")
        return

    df_logs = pd.DataFrame(linhas)
    c1, c2, c3 = st.columns([2, 1.5, 1.5])
    funcs_opcoes = ["TODOS"] + sorted(df_logs["Funcionário"].unique().tolist())
    acoes_opcoes = ["TODAS"] + sorted(df_logs["Ação"].unique().tolist())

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
            df_filt["Detalhe"].str.lower().str.contains(busca_det, na=False)
            | df_filt["Funcionário"].str.lower().str.contains(busca_det, na=False)
        ]

    st.dataframe(df_filt, use_container_width=True, hide_index=True)
