from datetime import datetime, timezone
from typing import Any, Callable, Dict, List, Optional

import pandas as pd
import streamlit as st


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _somente_digitos_seguro(valor: Any) -> str:
    return "".join(ch for ch in str(valor or "") if ch.isdigit())


def _eh_gestor_ou_admin(papel: Any) -> bool:
    return str(papel or "").strip().upper() in {"GESTOR", "ADMIN"}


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
        return []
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


def _render_seletor_acessos(
    prefixo_key: str,
    mapa_inicial: Dict[str, bool],
) -> List[str]:
    selecionadas: List[str] = []
    chaves_lista = list(PERMISSOES_FUNCIONARIO_PADRAO.items())

    col_esq, col_dir = st.columns(2)
    for idx, (chave, rotulo) in enumerate(chaves_lista):
        alvo_col = col_esq if idx % 2 == 0 else col_dir
        tem_acesso_padrao = bool(mapa_inicial.get(chave, False))
        escolha = alvo_col.selectbox(
            rotulo,
            options=["Tem acesso", "Sem acesso"],
            index=0 if tem_acesso_padrao else 1,
            key=f"{prefixo_key}_{chave}",
        )
        if escolha == "Tem acesso":
            selecionadas.append(chave)
    return selecionadas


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
    if not _eh_gestor_ou_admin(papel_logado):
        st.error("Acesso negado: o cadastro de funcionários é exclusivo para GESTOR ou ADMIN.")
        return

    st.markdown("#### 👤 Cadastro de Funcionários e Controle de Acessos")
    st.caption("Exclusivo para GESTOR / ADMIN. Defina exatamente a que cada funcionário terá ou não terá acesso.")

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

    mapa_perms_user: Dict[int, Dict[str, bool]] = {}
    for p in perms_db:
        uid_p = int(p.usuario_id)
        chave_p = str(p.chave_permissao)
        if chave_p in PERMISSOES_FUNCIONARIO_PADRAO:
            mapa_perms_user.setdefault(uid_p, {})[chave_p] = bool(p.permitido)

    if funcs:
        linhas_tabela = []
        for f in funcs:
            f_id = int(f.id)
            f_papel = str(f.papel or "").upper()
            if _eh_gestor_ou_admin(f_papel):
                com_acesso = ["Todas as funções (Gestor/Admin)"]
                sem_acesso = []
            else:
                p_map = mapa_perms_user.get(f_id, {})
                com_acesso = [
                    rotulo for chave, rotulo in PERMISSOES_FUNCIONARIO_PADRAO.items() if p_map.get(chave, False)
                ]
                sem_acesso = [
                    rotulo for chave, rotulo in PERMISSOES_FUNCIONARIO_PADRAO.items() if not p_map.get(chave, False)
                ]
            linhas_tabela.append({
                "ID": f.id,
                "Nome": f.nome,
                "E-mail": f.email,
                "Perfil": f.papel,
                "Escopo": getattr(f, "doc_cliente_restrito", None) or "Todos",
                "Ativo": "Sim" if f.ativo else "Não",
                "Tem Acesso": ", ".join(com_acesso) if com_acesso else "Nenhum acesso liberado",
                "Sem Acesso": ", ".join(sem_acesso) if sem_acesso else ("—" if _eh_gestor_ou_admin(f_papel) else "Nenhum bloqueio"),
            })
        st.dataframe(pd.DataFrame(linhas_tabela), use_container_width=True, hide_index=True)

    st.divider()
    st.markdown("##### Cadastrar Novo Funcionário")
    with st.form("form_gestor_novo_funcionario"):
        c1, c2, c3 = st.columns(3)
        nome_f = c1.text_input("Nome Completo *")
        email_f = c2.text_input("E-mail *")
        senha_f = c3.text_input("Senha Inicial (mín. 6 caracteres) *", type="password")

        c4, c5, c6 = st.columns(3)
        papel_f = c4.selectbox("Perfil", ["ANALISTA", "OPERADOR", "GESTOR"])
        escopo_f = c5.text_input("CNPJ/CPF Restrito (opcional)", placeholder="Vazio = todos os clientes")
        ativo_f = c6.checkbox("Usuário ativo", value=True)

        st.markdown("**Selecione o que o funcionário terá ou não terá acesso:**")
        padrao_novo = {
            chave: (chave in {"importar_xml", "auditar_lote", "gerenciar_pendencias", "exportar_relatorios"})
            for chave in PERMISSOES_FUNCIONARIO_PADRAO
        }
        selecionadas_novo = _render_seletor_acessos("novo_func_acesso", padrao_novo)

        if st.form_submit_button("Cadastrar Funcionário", type="primary"):
            ativos_qtd = sum(1 for x in funcs if bool(x.ativo))
            email_limpo = (email_f or "").strip().lower()
            doc_limpo = _somente_digitos_seguro(escopo_f) or None

            if not _eh_gestor_ou_admin(papel_logado):
                st.error("Apenas GESTOR ou ADMIN pode cadastrar funcionários.")
            elif ativo_f and ativos_qtd >= int(limite_funcionarios or 20):
                st.error(f"Limite de funcionários ativos atingido ({limite_funcionarios}).")
            elif not (nome_f or "").strip() or not email_limpo or len(senha_f or "") < 6:
                st.warning("Preencha nome, e-mail e senha com pelo menos 6 caracteres.")
            else:
                db_n = session_factory()
                try:
                    existe = db_n.query(usuario_model).filter(usuario_model.escritorio_id == int(escritorio_id), usuario_model.email == email_limpo).first()
                    if existe:
                        st.error("Já existe usuário cadastrado com este e-mail.")
                    else:
                        campos_novo: Dict[str, Any] = {
                            "escritorio_id": int(escritorio_id),
                            "nome": nome_f.strip(),
                            "email": email_limpo,
                            "senha_hash": hash_senha_fn(senha_f),
                            "papel": papel_f,
                            "ativo": bool(ativo_f),
                        }
                        if hasattr(usuario_model, "doc_cliente_restrito"):
                            campos_novo["doc_cliente_restrito"] = doc_limpo

                        novo_u = usuario_model(**campos_novo)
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
                                f"Funcionário {nome_f.strip()} ({email_limpo}) [{papel_f}] | Acessos liberados: {', '.join(selecionadas_novo) or 'nenhum'}",
                            )
                        st.success("Funcionário cadastrado com os acessos configurados.")
                        st.rerun()
                finally:
                    db_n.close()

    if funcs:
        st.divider()
        st.markdown("##### Alterar Acessos, Perfil e Status de Funcionário Existente")
        mapa_f = {f"#{f.id} — {f.nome} ({f.email}) [{f.papel}]": f for f in funcs}
        sel_lbl = st.selectbox("Selecionar Funcionário", list(mapa_f.keys()), key="gestor_edit_func_sel")
        func_alvo = mapa_f[sel_lbl]
        p_map_alvo = mapa_perms_user.get(int(func_alvo.id), {})
        papeis_op = ["ANALISTA", "OPERADOR", "GESTOR", "ADMIN"]
        papel_atual = str(func_alvo.papel or "ANALISTA").upper()
        idx_papel = papeis_op.index(papel_atual) if papel_atual in papeis_op else 0

        with st.form(f"form_editar_perms_{func_alvo.id}"):
            e1, e2, e3 = st.columns(3)
            nome_edit = e1.text_input("Nome", value=str(func_alvo.nome or ""))
            papel_edit = e2.selectbox("Perfil", papeis_op, index=idx_papel)
            escopo_edit = e3.text_input(
                "CNPJ/CPF Restrito",
                value=str(getattr(func_alvo, "doc_cliente_restrito", "") or ""),
            )
            status_edit = st.checkbox(
                "Usuário ativo",
                value=bool(func_alvo.ativo),
                disabled=(int(func_alvo.id) == int(usuario_id_logado)),
            )

            st.markdown("**Defina o acesso de cada função para este funcionário:**")
            novas_perms = _render_seletor_acessos(f"edit_func_{func_alvo.id}_acesso", p_map_alvo)

            if st.form_submit_button("Salvar Acessos do Funcionário", type="primary"):
                db_e = session_factory()
                try:
                    obj_u = (
                        db_e.query(usuario_model)
                        .filter(
                            usuario_model.id == int(func_alvo.id),
                            usuario_model.escritorio_id == int(escritorio_id),
                        )
                        .first()
                    )
                    if obj_u:
                        if nome_edit.strip():
                            obj_u.nome = nome_edit.strip()
                        obj_u.papel = papel_edit
                        if hasattr(obj_u, "doc_cliente_restrito"):
                            obj_u.doc_cliente_restrito = _somente_digitos_seguro(escopo_edit) or None
                        if int(func_alvo.id) != int(usuario_id_logado):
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
                        f"Funcionário #{func_alvo.id} ({nome_edit.strip() or func_alvo.nome}) -> Acessos: {', '.join(novas_perms) or 'nenhum'}",
                    )
                st.success("Acessos do funcionário salvos com sucesso.")
                st.rerun()
