from datetime import datetime, date, time, timedelta
import io
import re
from typing import Any, Callable, Dict, List, Optional
import pandas as pd
import streamlit as st


def formatar_diff_permissoes(
    permissoes_antes: List[str],
    permissoes_depois: List[str],
    rotulos_perm: Optional[Dict[str, str]] = None,
) -> str:
    rotulos = rotulos_perm or {}
    set_antes = set(permissoes_antes or [])
    set_depois = set(permissoes_depois or [])
    adicionadas = [rotulos.get(p, p) for p in (permissoes_depois or []) if p not in set_antes]
    removidas = [rotulos.get(p, p) for p in (permissoes_antes or []) if p not in set_depois]
    partes: List[str] = []
    if adicionadas:
        partes.append("Adicionadas: " + ", ".join(adicionadas))
    if removidas:
        partes.append("Removidas: " + ", ".join(removidas))
    if not partes:
        return "Sem alteração nas permissões"
    return " | ".join(partes)


def usuario_tem_permissao_acao(
    usuario_papel: str,
    eh_gestor_empresa: bool,
    permissoes_usuario: Optional[List[str]],
    chave_permissao: str,
) -> bool:
    if str(usuario_papel or "").upper() != "CLIENTE" or eh_gestor_empresa:
        return True
    if not isinstance(permissoes_usuario, list) or not permissoes_usuario:
        return True
    return chave_permissao in permissoes_usuario


def verificar_duplicidade_sped_ou_1100(
    session_factory: Any,
    escritorio_id: int,
    cnpj: str,
    competencia: str,
    registro: str = "1100",
    per_apuracao: str = "",
    modelo_1100: Any = None,
    modelo_ctrl: Any = None,
    somente_digitos_fn: Optional[Callable[[str], str]] = None,
) -> Dict[str, Any]:
    limpar = somente_digitos_fn or (lambda s: re.sub(r"\D", "", str(s or "")))
    doc_limpo = limpar(cnpj)
    comp_limpa = str(competencia or "").strip()
    reg_limpo = str(registro or "").strip()
    per_limpo = str(per_apuracao or "").strip()

    if not doc_limpo or not comp_limpa:
        return {"duplicado": False, "qtd": 0, "resumo": ""}

    db = session_factory()
    try:
        if modelo_1100 is not None and reg_limpo in ("1100", "1500"):
            q = db.query(modelo_1100).filter(
                modelo_1100.escritorio_id == escritorio_id,
                modelo_1100.cnpj == doc_limpo,
                modelo_1100.competencia == comp_limpa,
                modelo_1100.registro == reg_limpo,
            )
            if per_limpo:
                q = q.filter(modelo_1100.per_apuracao == per_limpo)
            qtd = q.count()
            if qtd > 0:
                return {
                    "duplicado": True,
                    "qtd": qtd,
                    "resumo": f"Já existem {qtd} lançamento(s) do registro {reg_limpo} para {doc_limpo} na competência {comp_limpa}.",
                }
        elif modelo_ctrl is not None:
            qtd = (
                db.query(modelo_ctrl)
                .filter(
                    modelo_ctrl.escritorio_id == escritorio_id,
                    modelo_ctrl.cnpj == doc_limpo,
                    modelo_ctrl.competencia == comp_limpa,
                )
                .count()
            )
            if qtd > 0:
                return {
                    "duplicado": True,
                    "qtd": qtd,
                    "resumo": f"Já existe controle mensal SPED para {doc_limpo} na competência {comp_limpa} (será atualizado/somado).",
                }
    finally:
        db.close()

    return {"duplicado": False, "qtd": 0, "resumo": ""}


def construir_resumo_executivo_clientes(
    docs: List[Any],
    controles: List[Any],
    empresas_cad: List[Any],
    somente_digitos_fn: Callable[[str], str],
    formatar_doc_fn: Callable[[str], str],
    fmt_brl_fn: Callable[[Any], str],
) -> pd.DataFrame:
    mapa_nomes: Dict[str, str] = {}
    for e in empresas_cad or []:
        d = somente_digitos_fn(getattr(e, "cnpj", "") or "")
        if d:
            mapa_nomes[d] = getattr(e, "razao_social", "") or formatar_doc_fn(d)

    agregado: Dict[str, Dict[str, Any]] = {}
    for doc in docs or []:
        d = somente_digitos_fn(getattr(doc, "cnpj_emitente", "") or "")
        if not d:
            continue
        if d not in agregado:
            agregado[d] = {
                "CNPJ / CPF": formatar_doc_fn(d),
                "Cliente / Emitente": getattr(doc, "nome_emitente", "") or mapa_nomes.get(d) or formatar_doc_fn(d),
                "Qtd. Docs": 0,
                "Docs Divergentes": 0,
                "Valor Total NF (R$)": 0.0,
                "Impacto Divergência (R$)": 0.0,
                "Crédito SPED PIS+COFINS": 0.0,
            }
        agregado[d]["Qtd. Docs"] += 1
        if getattr(doc, "status_auditoria", "") == "DIVERGENTE":
            agregado[d]["Docs Divergentes"] += 1
        agregado[d]["Valor Total NF (R$)"] = round(
            agregado[d]["Valor Total NF (R$)"] + float(getattr(doc, "valor_total_nf", 0.0) or 0.0), 2
        )
        agregado[d]["Impacto Divergência (R$)"] = round(
            agregado[d]["Impacto Divergência (R$)"] + abs(float(getattr(doc, "diferenca_ibs_cbs", 0.0) or 0.0)), 2
        )

    for ctrl in controles or []:
        d = somente_digitos_fn(getattr(ctrl, "cnpj", "") or "")
        if not d:
            continue
        if d not in agregado:
            agregado[d] = {
                "CNPJ / CPF": formatar_doc_fn(d),
                "Cliente / Emitente": getattr(ctrl, "nome_empresa", "") or mapa_nomes.get(d) or formatar_doc_fn(d),
                "Qtd. Docs": 0,
                "Docs Divergentes": 0,
                "Valor Total NF (R$)": 0.0,
                "Impacto Divergência (R$)": 0.0,
                "Crédito SPED PIS+COFINS": 0.0,
            }
        pis_c = float(getattr(ctrl, "credito_pis_sped", 0.0) or 0.0)
        cof_c = float(getattr(ctrl, "credito_cofins_sped", 0.0) or 0.0)
        agregado[d]["Crédito SPED PIS+COFINS"] = round(agregado[d]["Crédito SPED PIS+COFINS"] + pis_c + cof_c, 2)

    if not agregado:
        return pd.DataFrame()
    df = pd.DataFrame(list(agregado.values()))
    return df.sort_values(by=["Impacto Divergência (R$)", "Docs Divergentes", "Qtd. Docs"], ascending=False)


def renderizar_painel_auditoria_por_empresa(
    session_factory: Any,
    empresa_model: Any,
    usuario_cliente_model: Any,
    licenca_model: Any,
    log_auditoria_model: Any,
    escritorio_id: int,
    is_super_admin: bool,
    somente_digitos_fn: Callable[[str], str],
    formatar_doc_fn: Callable[[str], str],
    exportar_xlsx_fn: Callable[[Dict[str, pd.DataFrame]], bytes],
    openpyxl_disponivel: bool,
) -> None:
    st.markdown("#### 👥 Clientes e Funcionários com Acesso (Visão Separada por Empresa)")
    st.caption(
        "Visualize cada empresa separadamente, filtre ações por funcionário, período e tipo de evento, "
        "e exporte a auditoria específica da empresa selecionada."
    )

    limite_logs = st.selectbox(
        "Limite de eventos carregados do histórico",
        options=[200, 500, 1000, 2500],
        index=2,
        key="sb_limite_logs_auditoria_empresa",
    )

    db_vis = session_factory()
    try:
        q_emp_vis = db_vis.query(empresa_model)
        q_uc_vis = db_vis.query(usuario_cliente_model)
        q_lic_vis = db_vis.query(licenca_model)
        q_all_logs_vis = db_vis.query(log_auditoria_model)
        if not is_super_admin:
            q_emp_vis = q_emp_vis.filter(empresa_model.escritorio_id == escritorio_id)
            q_uc_vis = q_uc_vis.filter(usuario_cliente_model.escritorio_id == escritorio_id)
            q_lic_vis = q_lic_vis.filter(licenca_model.escritorio_id == escritorio_id)
            q_all_logs_vis = q_all_logs_vis.filter(log_auditoria_model.escritorio_id == escritorio_id)

        emps_vis = q_emp_vis.order_by(empresa_model.razao_social.asc(), empresa_model.id.asc()).all()
        ucs_vis = q_uc_vis.order_by(usuario_cliente_model.nome.asc(), usuario_cliente_model.id.asc()).all()
        lics_vis = q_lic_vis.order_by(licenca_model.nome_cliente.asc(), licenca_model.id.asc()).all()
        todos_logs_vis = q_all_logs_vis.order_by(log_auditoria_model.id.desc()).limit(int(limite_logs)).all()
    finally:
        db_vis.close()

    mapa_docs_emp: Dict[str, Dict[str, Any]] = {}
    for e_obj in emps_vis:
        d_lim = somente_digitos_fn(getattr(e_obj, "cnpj", "") or "")
        if d_lim:
            mapa_docs_emp[d_lim] = {
                "doc": d_lim,
                "nome": getattr(e_obj, "razao_social", "") or formatar_doc_fn(d_lim),
                "regime": getattr(e_obj, "regime", "") or "Não informado",
                "escritorio_id": int(getattr(e_obj, "escritorio_id", 1) or 1),
            }
    for l_obj in lics_vis:
        d_lim = somente_digitos_fn(getattr(l_obj, "doc_cliente", "") or "")
        if d_lim and d_lim not in mapa_docs_emp:
            mapa_docs_emp[d_lim] = {
                "doc": d_lim,
                "nome": getattr(l_obj, "nome_cliente", "") or formatar_doc_fn(d_lim),
                "regime": getattr(l_obj, "plano", "") or "Passaporte",
                "escritorio_id": int(getattr(l_obj, "escritorio_id", 1) or 1),
            }
    for u_obj in ucs_vis:
        d_lim = somente_digitos_fn(getattr(u_obj, "doc_cliente", "") or "")
        if d_lim and d_lim not in mapa_docs_emp:
            mapa_docs_emp[d_lim] = {
                "doc": d_lim,
                "nome": formatar_doc_fn(d_lim),
                "regime": "Vinculado",
                "escritorio_id": int(getattr(u_obj, "escritorio_id", 1) or 1),
            }
    for lg_obj in todos_logs_vis:
        d_lim = somente_digitos_fn(getattr(lg_obj, "doc_cliente", "") or "")
        if d_lim and d_lim not in mapa_docs_emp:
            mapa_docs_emp[d_lim] = {
                "doc": d_lim,
                "nome": formatar_doc_fn(d_lim),
                "regime": "Histórico de Log",
                "escritorio_id": int(getattr(lg_obj, "escritorio_id", 1) or 1),
            }

    if not mapa_docs_emp:
        st.info("Nenhuma empresa com funcionários ou registros de auditoria encontrada até o momento.")
        return

    lista_docs_ordenada = sorted(
        mapa_docs_emp.values(),
        key=lambda item: (item["nome"].lower(), item["doc"]),
    )
    rotulos_empresas_vis: Dict[str, str] = {}
    for item_e in lista_docs_ordenada:
        d_cod = item_e["doc"]
        qtd_func_emp = sum(1 for u in ucs_vis if somente_digitos_fn(getattr(u, "doc_cliente", "") or "") == d_cod)
        qtd_ev_emp = sum(1 for lg in todos_logs_vis if somente_digitos_fn(getattr(lg, "doc_cliente", "") or "") == d_cod)
        rotulos_empresas_vis[d_cod] = (
            f"{item_e['nome']} ({formatar_doc_fn(d_cod)}) — "
            f"{qtd_func_emp} funcionário(s) | {qtd_ev_emp} evento(s)"
        )

    doc_empresa_sel = st.selectbox(
        "Selecione a Empresa para inspecionar separadamente",
        options=[x["doc"] for x in lista_docs_ordenada],
        format_func=lambda c: rotulos_empresas_vis.get(c, formatar_doc_fn(c)),
        key="sb_auditoria_interno_empresa_separada",
    )

    info_emp_sel = mapa_docs_emp[doc_empresa_sel]
    funcs_emp_sel = [u for u in ucs_vis if somente_digitos_fn(getattr(u, "doc_cliente", "") or "") == doc_empresa_sel]
    logs_emp_sel = [
        lg for lg in todos_logs_vis
        if somente_digitos_fn(getattr(lg, "doc_cliente", "") or "") == doc_empresa_sel
    ]

    m_e1, m_e2, m_e3 = st.columns(3)
    m_e1.metric("Empresa Selecionada", info_emp_sel["nome"])
    m_e2.metric("Funcionários Cadastrados", len(funcs_emp_sel))
    m_e3.metric("Ações Registradas", len(logs_emp_sel))

    st.markdown(f"##### 1. Funcionários com Acesso — {info_emp_sel['nome']}")
    df_funcs_emp = pd.DataFrame(
        [
            {
                "ID": u.id,
                "Funcionário": u.nome,
                "Usuário / E-mail": u.email,
                "Perfil na Empresa": u.papel_empresa,
                "Status": "Ativo" if u.ativo else "Inativo",
                "Permissões": getattr(u, "permissoes", "") or "Padrão",
            }
            for u in funcs_emp_sel
        ]
    )
    if not df_funcs_emp.empty:
        st.dataframe(df_funcs_emp, use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum funcionário vinculado explicitamente a este CNPJ/CPF.")

    st.markdown(f"##### 2. O que Cada Funcionário Fez — {info_emp_sel['nome']}")
    opcoes_func_filtro = ["TODOS"] + sorted(
        {
            f"{u.nome} ({formatar_doc_fn(doc_empresa_sel)})"
            for u in funcs_emp_sel
        }
        | {
            lg.usuario_nome
            for lg in logs_emp_sel
            if (lg.usuario_nome or "").strip()
        }
    )
    acoes_disponiveis = ["TODAS"] + sorted(
        {(lg.acao or "").strip() for lg in logs_emp_sel if (lg.acao or "").strip()}
    )

    f_col1, f_col2, f_col3, f_col4 = st.columns([2, 1.5, 1, 1])
    func_filtro_sel = f_col1.selectbox(
        "Funcionário",
        options=opcoes_func_filtro,
        format_func=lambda v: "Todos os funcionários da empresa" if v == "TODOS" else v,
        key="sb_filtro_funcionario_empresa_interno",
    )
    acao_filtro_sel = f_col2.selectbox(
        "Tipo de Ação",
        options=acoes_disponiveis,
        key="sb_filtro_acao_empresa_interno",
    )
    data_ini_padrao = date.today() - timedelta(days=30)
    data_fim_padrao = date.today()
    dt_ini_sel = f_col3.date_input("De", value=data_ini_padrao, key="dt_ini_aud_emp")
    dt_fim_sel = f_col4.date_input("Até", value=data_fim_padrao, key="dt_fim_aud_emp")

    aplicar_periodo = st.checkbox(
        "Aplicar filtro de data (De / Até)",
        value=False,
        key="chk_aplicar_periodo_aud_emp",
    )

    logs_func_filtrados = logs_emp_sel
    if func_filtro_sel != "TODOS":
        logs_func_filtrados = [
            lg for lg in logs_func_filtrados if (lg.usuario_nome or "").strip() == func_filtro_sel
        ]
    if acao_filtro_sel != "TODAS":
        logs_func_filtrados = [
            lg for lg in logs_func_filtrados if (lg.acao or "").strip() == acao_filtro_sel
        ]
    if aplicar_periodo and isinstance(dt_ini_sel, date) and isinstance(dt_fim_sel, date):
        dt_min = datetime.combine(min(dt_ini_sel, dt_fim_sel), time.min)
        dt_max = datetime.combine(max(dt_ini_sel, dt_fim_sel), time.max)
        logs_func_filtrados = [
            lg for lg in logs_func_filtrados
            if lg.criado_em is not None and (dt_min <= lg.criado_em <= dt_max)
        ]

    df_logs_emp = pd.DataFrame(
        [
            {
                "Data/Hora": lg.criado_em.strftime("%d/%m/%Y %H:%M:%S") if lg.criado_em else "",
                "Funcionário / Usuário": lg.usuario_nome,
                "Ação": lg.acao,
                "Detalhes": lg.detalhes,
            }
            for lg in logs_func_filtrados
        ]
    )

    if not df_logs_emp.empty:
        st.dataframe(df_logs_emp, use_container_width=True, hide_index=True)
    else:
        st.info("Nenhuma ação registrada para os filtros selecionados.")

    exp_c1, exp_c2 = st.columns(2)
    with exp_c1:
        st.download_button(
            "⬇️ Baixar Auditoria da Empresa (CSV)",
            data=df_logs_emp.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"auditoria_empresa_{doc_empresa_sel}.csv",
            mime="text/csv",
            key="btn_dl_aud_emp_csv",
        )
    with exp_c2:
        st.download_button(
            "⬇️ Baixar Auditoria da Empresa (Consolidado)",
            data=exportar_xlsx_fn(
                {
                    "Funcionarios": df_funcs_emp if not df_funcs_emp.empty else pd.DataFrame({"Aviso": ["Sem funcionários"]}),
                    "Acoes_Auditoria": df_logs_emp if not df_logs_emp.empty else pd.DataFrame({"Aviso": ["Sem ações"]}),
                }
            ),
            file_name=f"auditoria_empresa_{doc_empresa_sel}.xlsx" if openpyxl_disponivel else f"auditoria_empresa_{doc_empresa_sel}.csv",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" if openpyxl_disponivel else "text/csv",
            key="btn_dl_aud_emp_xlsx",
        )

    st.divider()
    st.markdown("##### 3. Resumo Consolidado de Todas as Empresas e Quantidade de Funcionários")
    st.dataframe(
        pd.DataFrame(
            [
                {
                    "Empresa": item_e["nome"],
                    "CNPJ / CPF": formatar_doc_fn(item_e["doc"]),
                    "Regime / Origem": item_e["regime"],
                    "Qtd. Funcionários": sum(
                        1 for u in ucs_vis if somente_digitos_fn(getattr(u, "doc_cliente", "") or "") == item_e["doc"]
                    ),
                    "Qtd. Eventos no Log": sum(
                        1 for lg in todos_logs_vis
                        if somente_digitos_fn(getattr(lg, "doc_cliente", "") or "") == item_e["doc"]
                    ),
                }
                for item_e in lista_docs_ordenada
            ]
        ),
        use_container_width=True,
        hide_index=True,
    )
