PERMISSOES_FUNCIONARIO_PADRAO: Dict[str, str] = {
    "importar_xml": "Importar XMLs / SPED",
    "auditar_lote": "Recalcular / Auditar Lotes",
    "gerenciar_regras": "Criar / Editar Regras Tributárias",
    "gerenciar_clientes": "Cadastrar / Editar Clientes",
    "gerenciar_1100_1500": "Conciliar Registros 1100 / 1500",
    "gerenciar_pendencias": "Gerenciar Pendências e Cobrança",
    "exportar_relatorios": "Exportar Relatórios",
    "excluir_lote": "Excluir Lotes / Limpar Dados",
}


def salvar_permissoes_funcionario(
    session_factory: Callable[[], Any],
    permissao_model: Any,
    escritorio_id: int,
    usuario_id: int,
    permissoes_ativas: List[str],
    utc_now_fn: Callable[[], datetime] = _utcnow,
) -> None:
    if permissao_model is None:
        return
    ativas_set = set(permissoes_ativas or [])
    agora = utc_now_fn()
    db = session_factory()
    try:
        existentes = (
            db.query(permissao_model)
            .filter(
                permissao_model.escritorio_id == int(escritorio_id),
                permissao_model.usuario_id == int(usuario_id),
            )
            .all()
        )
        mapa = {str(p.chave_permissao): p for p in existentes}
        for chave in PERMISSOES_FUNCIONARIO_PADRAO:
            permitido = chave in ativas_set
            if chave in mapa:
                mapa[chave].permitido = permitido
                mapa[chave].atualizado_em = agora
            else:
                db.add(
                    permissao_model(
                        escritorio_id=int(escritorio_id),
                        usuario_id=int(usuario_id),
                        chave_permissao=chave,
                        permitido=permitido,
                        atualizado_em=agora,
                    )
                )
        db.commit()
    finally:
        db.close()


def obter_permissoes_funcionario(
    session_factory: Callable[[], Any],
    permissao_model: Any,
    escritorio_id: int,
    usuario_id: int,
) -> List[str]:
    if permissao_model is None:
        return list(PERMISSOES_FUNCIONARIO_PADRAO.keys())
    db = session_factory()
    try:
        rows = (
            db.query(permissao_model)
            .filter(
                permissao_model.escritorio_id == int(escritorio_id),
                permissao_model.usuario_id == int(usuario_id),
                permissao_model.permitido.is_(True),
            )
            .all()
        )
        return [str(r.chave_permissao) for r in rows]
    finally:
        db.close()


def renderizar_cadastro_funcionarios_gestor(
    session_factory: Callable[[], Any],
    usuario_model: Any,
    permissao_model: Any,
    escritorio_id: int,
    usuario_id_logado: int,
    papel_logado: str,
    hash_senha_fn: Callable[[str], str],
    registrar_log_fn: Optional[Callable[..., None]] = None,
    usuario_nome_logado: str = "",
    limite_funcionarios: int = 20,
    utc_now_fn: Callable[[], datetime] = _utcnow,
) -> None:
    """Aba exclusiva para GESTOR / ADMIN do escritório cadastrar funcionários e limitar ações."""
    papel_norm = str(papel_logado or "").upper()
    if papel_norm not in {"GESTOR", "ADMIN"}:
        st.warning("Acesso restrito ao gestor do escritório.")
        return

    st.markdown("#### 👤 Cadastro de Funcionários e Limitação de Permissões")
    st.caption("Cadastre funcionários do escritório e defina exatamente o que cada usuário pode executar.")

    db = session_factory()
    try:
        funcs = (
            db.query(usuario_model)
            .filter(usuario_model.escritorio_id == int(escritorio_id))
            .order_by(usuario_model.id.asc())
            .all()
        )
        perms_db = (
            db.query(permissao_model)
            .filter(permissao_model.escritorio_id == int(escritorio_id))
            .all()
            if permissao_model is not None
            else []
        )
    finally:
        db.close()

    mapa_perms_user: Dict[int, List[str]] = {}
    for p in perms_db:
        if bool(p.permitido):
            mapa_perms_user.setdefault(int(p.usuario_id), []).append(str(p.chave_permissao))

    if funcs:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "ID": f.id,
                        "Nome": f.nome,
                        "E-mail": f.email,
                        "Papel": f.papel,
                        "Ativo": "Sim" if f.ativo else "Não",
                        "Permissões Limitadas": ", ".join(
                            PERMISSOES_FUNCIONARIO_PADRAO.get(k, k)
                            for k in mapa_perms_user.get(int(f.id), [])
                        )
                        or ("Acesso total (Gestor/Admin)" if str(f.papel).upper() in {"GESTOR", "ADMIN"} else "Sem permissões"),
                    }
                    for f in funcs
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )

    st.markdown("##### Novo Funcionário")
    with st.form("form_gestor_novo_funcionario"):
        c1, c2, c3 = st.columns(3)
        nome_f = c1.text_input("Nome Completo *")
        email_f = c2.text_input("E-mail *")
        senha_f = c3.text_input("Senha Inicial (mín. 6 caracteres) *", type="password")

        c4, c5 = st.columns(2)
        papel_f = c4.selectbox("Perfil", ["ANALISTA", "OPERADOR", "GESTOR"])
        ativo_f = c5.checkbox("Usuário ativo", value=True)

        st.markdown("**Limitação do que o funcionário pode fazer:**")
        chaves_lista = list(PERMISSOES_FUNCIONARIO_PADRAO.items())
        selecionadas_novo: List[str] = []
        cols_p = st.columns(2)
        for idx, (chave, rotulo) in enumerate(chaves_lista):
            padrao_marcado = chave in {
                "importar_xml",
                "auditar_lote",
                "gerenciar_pendencias",
                "exportar_relatorios",
            }
            if cols_p[idx % 2].checkbox(rotulo, value=padrao_marcado, key=f"new_func_perm_{chave}"):
                selecionadas_novo.append(chave)

        if st.form_submit_button("Cadastrar Funcionário", type="primary"):
            ativos_qtd = sum(1 for x in funcs if bool(x.ativo))
            if ativo_f and ativos_qtd >= int(limite_funcionarios or 20):
                st.error(f"Limite de funcionários ativos atingido ({limite_funcionarios}).")
            elif not nome_f.strip() or not email_f.strip() or len(senha_f) < 6:
                st.warning("Preencha nome, e-mail e senha com pelo menos 6 caracteres.")
            else:
                email_limpo = email_f.strip().lower()
                db_n = session_factory()
                try:
                    existe = db_n.query(usuario_model).filter(usuario_model.email == email_limpo).first()
                    if existe:
                        st.error("Já existe usuário cadastrado com este e-mail.")
                    else:
                        novo_u = usuario_model(
                            escritorio_id=int(escritorio_id),
                            nome=nome_f.strip(),
                            email=email_limpo,
                            senha_hash=hash_senha_fn(senha_f),
                            papel=papel_f,
                            ativo=bool(ativo_f),
                        )
                        db_n.add(novo_u)
                        db_n.flush()
                        novo_id = int(novo_u.id)
                        db_n.commit()

                        salvar_permissoes_funcionario(
                            session_factory=session_factory,
                            permissao_model=permissao_model,
                            escritorio_id=int(escritorio_id),
                            usuario_id=novo_id,
                            permissoes_ativas=selecionadas_novo,
                            utc_now_fn=utc_now_fn,
                        )
                        if callable(registrar_log_fn):
                            registrar_log_fn(
                                int(escritorio_id),
                                usuario_id_logado,
                                usuario_nome_logado,
                                "CADASTRAR_FUNCIONARIO",
                                f"Funcionário {nome_f.strip()} ({email_limpo}) [{papel_f}] | Permissões: {', '.join(selecionadas_novo) or 'nenhuma'}",
                            )
                        st.success("Funcionário cadastrado com permissões configuradas.")
                        st.rerun()
                finally:
                    db_n.close()

    if funcs:
        st.divider()
        st.markdown("##### Editar Permissões e Status de Funcionário Existente")
        mapa_f = {f"#{f.id} — {f.nome} ({f.email}) [{f.papel}]": f for f in funcs}
        sel_lbl = st.selectbox("Selecionar Funcionário", list(mapa_f.keys()), key="gestor_edit_func_sel")
        func_alvo = mapa_f[sel_lbl]
        perms_atuais = set(mapa_perms_user.get(int(func_alvo.id), []))

        with st.form(f"form_editar_perms_{func_alvo.id}"):
            status_edit = st.checkbox("Ativo", value=bool(func_alvo.ativo), disabled=(int(func_alvo.id) == int(usuario_id_logado)))
            novas_perms: List[str] = []
            cols_e = st.columns(2)
            for idx, (chave, rotulo) in enumerate(chaves_lista):
                if cols_e[idx % 2].checkbox(
                    rotulo,
                    value=(chave in perms_atuais),
                    key=f"edit_func_{func_alvo.id}_perm_{chave}",
                ):
                    novas_perms.append(chave)

            if st.form_submit_button("Salvar Limitações do Funcionário"):
                db_e = session_factory()
                try:
                    obj_u = (
                        db_e.query(usuario_model)
                        .filter(usuario_model.id == int(func_alvo.id), usuario_model.escritorio_id == int(escritorio_id))
                        .first()
                    )
                    if obj_u and int(func_alvo.id) != int(usuario_id_logado):
                        obj_u.ativo = bool(status_edit)
                    db_e.commit()
                finally:
                    db_e.close()

                salvar_permissoes_funcionario(
                    session_factory=session_factory,
                    permissao_model=permissao_model,
                    escritorio_id=int(escritorio_id),
                    usuario_id=int(func_alvo.id),
                    permissoes_ativas=novas_perms,
                    utc_now_fn=utc_now_fn,
                )
                if callable(registrar_log_fn):
                    registrar_log_fn(
                        int(escritorio_id),
                        usuario_id_logado,
                        usuario_nome_logado,
                        "ATUALIZAR_PERMISSOES_FUNCIONARIO",
                        f"Funcionário #{func_alvo.id} ({func_alvo.nome}) -> {', '.join(novas_perms) or 'nenhuma'}",
                    )
                st.success("Permissões do funcionário atualizadas.")
                st.rerun()
