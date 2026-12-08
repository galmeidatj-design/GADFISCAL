import html as _html
from typing import Any, Callable, Dict, List, Optional
import streamlit as st
import pandas as pd

try:
    from usuarios_cliente_3 import hash_senha_cliente
except ModuleNotFoundError:
    try:
        from usuarios_cliente_2 import hash_senha_cliente
    except ModuleNotFoundError:
        from usuarios_cliente import _hash_senha_cliente as hash_senha_cliente


MAPA_CHAVE_PARA_ABA: Dict[str, str] = {
    "visao_geral": "📊 Visão Geral",
    "auditoria_itens": "🧾 Auditoria de Itens",
    "divergencias_checklist": "⚠️ Divergências e Checklist",
    "cruzamento_xml_sped": "💳 Cruzamento XML × SPED",
    "cobranca_causa_raiz": "📣 Cobrança e Causa Raiz",
    "importar_xml_sped": "📂 Importar XMLs / SPED",
    "regras_tributarias": "📌 Regras Tributárias",
    "lotes_exportacao": "📦 Lotes e Exportação",
    "cadastro_clientes": "👥 Cadastro de Clientes",
}


def obter_abas_visiveis_cliente(
    abas_padrao: List[str],
    usuario_papel: str,
    eh_gestor_empresa: bool,
    permissoes_func: Optional[List[str]],
) -> List[str]:
    if str(usuario_papel or "").upper() != "CLIENTE" or eh_gestor_empresa:
        return list(abas_padrao)
    if not isinstance(permissoes_func, list) or not permissoes_func:
        return list(abas_padrao)
    permitidas_set = set(permissoes_func)
    abas_filtradas: List[str] = []
    for nome_aba in abas_padrao:
        chave_correspondente = None
        for chave_p, rotulo_aba in MAPA_CHAVE_PARA_ABA.items():
            if rotulo_aba == nome_aba:
                chave_correspondente = chave_p
                break
        if chave_correspondente is None or chave_correspondente in permitidas_set:
            abas_filtradas.append(nome_aba)
    return abas_filtradas if abas_filtradas else ["📊 Visão Geral"]


def renderizar_resumo_rapido_cliente(
    doc_cliente: str,
    usuario_nome: str,
    papel_empresa: str,
    eh_gestor_empresa: bool,
    permissoes_func: Optional[List[str]],
    docs_filtrados: List[Any],
    lotes_cliente: List[Any],
    status_passaporte: Optional[Dict[str, Any]],
    formatar_doc_fn: Callable[[str], str],
    fmt_brl_fn: Callable[[Any], str],
) -> None:
    if not doc_cliente:
        return
    qtd_docs = len(docs_filtrados or [])
    qtd_div = sum(1 for d in (docs_filtrados or []) if getattr(d, "status_auditoria", "") == "DIVERGENTE")
    ultimo_lote_txt = "Nenhum lote"
    if lotes_cliente:
        l_top = lotes_cliente[0]
        dt_l = getattr(l_top, "criado_em", None)
        dt_s = dt_l.strftime("%d/%m %H:%M") if dt_l else ""
        ultimo_lote_txt = f"#{getattr(l_top, 'id', '')} ({dt_s})" if dt_s else f"#{getattr(l_top, 'id', '')}"

    pass_txt = "Ativo / Liberado"
    if isinstance(status_passaporte, dict):
        if status_passaporte.get("permitido_operar"):
            pass_txt = status_passaporte.get("motivo") or "Ativo / Liberado"
        else:
            pass_txt = status_passaporte.get("motivo") or "Atenção / Pendente"

    doc_fmt = formatar_doc_fn(doc_cliente)
    notas_fmt = f"{qtd_docs} ({qtd_div} div.)"
    perfil_curto = "Gestor" if eh_gestor_empresa else (papel_empresa or "OPERADOR")
    perfil_rotulo = "Gestor da Empresa (Acesso Completo)" if eh_gestor_empresa else f"Funcionário ({papel_empresa or 'OPERADOR'})"

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(
            f'<div class="resumo-cli-card" title="{_html.escape(doc_fmt)}">'
            f'<div class="resumo-cli-label">CNPJ / CPF Ativo</div>'
            f'<div class="resumo-cli-value">{_html.escape(doc_fmt)}</div></div>',
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f'<div class="resumo-cli-card" title="{_html.escape(notas_fmt)}">'
            f'<div class="resumo-cli-label">Notas no Recorte</div>'
            f'<div class="resumo-cli-value">{_html.escape(notas_fmt)}</div></div>',
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f'<div class="resumo-cli-card" title="{_html.escape(ultimo_lote_txt)}">'
            f'<div class="resumo-cli-label">Último Lote</div>'
            f'<div class="resumo-cli-value">{_html.escape(ultimo_lote_txt)}</div></div>',
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f'<div class="resumo-cli-card" title="{_html.escape(perfil_curto)}">'
            f'<div class="resumo-cli-label">Perfil de Acesso</div>'
            f'<div class="resumo-cli-value">{_html.escape(perfil_curto)}</div></div>',
            unsafe_allow_html=True,
        )

    st.markdown(
        f'<div style="font-size:0.80rem;color:#64748b;margin:0.75rem 0 0.85rem 0;line-height:1.5;">'
        f'👤 Sessão: <strong>{_html.escape(usuario_nome)}</strong> • {_html.escape(perfil_rotulo)} • Status: {_html.escape(pass_txt)}'
        f'</div>',
        unsafe_allow_html=True,
    )
    if not eh_gestor_empresa and isinstance(permissoes_func, list) and permissoes_func:
        st.caption("🔑 Permissões ativas: " + ", ".join(permissoes_func))


def renderizar_reset_senha_funcionario_gestor(
    session_factory: Any,
    usuario_cliente_model: Any,
    escritorio_id: int,
    doc_cliente: str,
    usuario_id: int,
    usuario_nome: str,
    hash_credencial_fn: Optional[Callable[[str], str]],
    log_fn: Callable[..., None],
) -> None:
    st.divider()
    st.markdown("#### 🔑 Redefinir Senha de Funcionário (Gestor)")
    db_r = session_factory()
    try:
        funcs = (
            db_r.query(usuario_cliente_model)
            .filter(
                usuario_cliente_model.escritorio_id == escritorio_id,
                usuario_cliente_model.doc_cliente == doc_cliente,
            )
            .order_by(usuario_cliente_model.nome.asc(), usuario_cliente_model.id.asc())
            .all()
        )
        lista_f = [
            {
                "id": int(f.id),
                "nome": str(f.nome or ""),
                "ident": str(getattr(f, "login", None) or getattr(f, "email", "") or ""),
            }
            for f in funcs
        ]
    finally:
        db_r.close()

    if not lista_f:
        st.info("Nenhum funcionário cadastrado para redefinir senha.")
        return

    mapa_f = {f"#{x['id']} — {x['nome']} ({x['ident']})": x["id"] for x in lista_f}
    with st.form("form_reset_senha_func_gestor"):
        rf1, rf2 = st.columns(2)
        alvo_lbl = rf1.selectbox("Funcionário", options=list(mapa_f.keys()))
        nova_senha_f = rf2.text_input("Nova Senha (mín. 6 caracteres)", type="password", value="")
        if st.form_submit_button("Atualizar Senha do Funcionário", type="primary"):
            senha_clean = (nova_senha_f or "").strip()
            if len(senha_clean) < 6:
                st.error("Informe uma nova senha com pelo menos 6 caracteres.")
            else:
                fid = mapa_f[alvo_lbl]
                db_u = session_factory()
                try:
                    obj_f = (
                        db_u.query(usuario_cliente_model)
                        .filter(
                            usuario_cliente_model.id == fid,
                            usuario_cliente_model.escritorio_id == escritorio_id,
                            usuario_cliente_model.doc_cliente == doc_cliente,
                        )
                        .first()
                    )
                    if obj_f:
                        obj_f.senha_hash = hash_senha_cliente(senha_clean)
                        db_u.commit()
                finally:
                    db_u.close()
                log_fn(
                    escritorio_id,
                    usuario_id,
                    usuario_nome,
                    "RESET_SENHA_FUNCIONARIO_EMPRESA",
                    f"Senha redefinida para {alvo_lbl}",
                    doc_cliente=doc_cliente,
                )
                st.success(f"Senha atualizada com sucesso para {alvo_lbl}.")
                st.rerun()


def resumir_diagnostico_xmls(
    extraidos_count: int,
    parsed_ok_count: int,
    fora_contexto_count: int,
    bloqueados_count: int,
    sem_parse_count: int,
) -> str:
    return (
        f"Leitura XML/ZIP: {extraidos_count} XML(s) extraído(s) | "
        f"{parsed_ok_count} válido(s) para importação | "
        f"{fora_contexto_count} fora do CNPJ do cliente | "
        f"{bloqueados_count} bloqueado(s) por cadastro/passaporte | "
        f"{sem_parse_count} sem leitura de layout."
    )
