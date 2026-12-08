from typing import Any, Dict, List

import pandas as pd
from sqlalchemy import inspect as sa_inspect, text
import streamlit as st


def _buscar_logs_seguro(
    session_factory: Any,
    log_auditoria_model: Any,
    escritorio_id: int,
    limite: int = 1000,
) -> List[Dict[str, Any]]:
    db = session_factory()
    try:
        bind = db.get_bind()
        insp = sa_inspect(bind)
        if not insp.has_table("logs_auditoria"):
            return []

        cols_existentes = {c["name"] for c in insp.get_columns("logs_auditoria")}
        if not cols_existentes:
            return []

        candidatas = ["id", "escritorio_id", "usuario_id", "acao", "detalhe", "detalhes", "criado_em"]
        cols_select = [c for c in candidatas if c in cols_existentes]
        if not cols_select:
            return []

        sql = f"SELECT {', '.join(cols_select)} FROM logs_auditoria"
        params: Dict[str, Any] = {}
        if "escritorio_id" in cols_existentes:
            sql += " WHERE escritorio_id = :esc_id"
            params["esc_id"] = int(escritorio_id)
        order_col = "id" if "id" in cols_existentes else cols_select[0]
        sql += f" ORDER BY {order_col} DESC LIMIT :lim"
        params["lim"] = int(limite)

        rows = db.execute(text(sql), params).mappings().all()
        return [dict(r) for r in rows]
    except Exception:
        try:
            db.rollback()
            logs = (
                db.query(log_auditoria_model)
                .filter(log_auditoria_model.escritorio_id == int(escritorio_id))
                .order_by(log_auditoria_model.id.desc())
                .limit(int(limite))
                .all()
            )
            resultado: List[Dict[str, Any]] = []
            for lg in logs or []:
                det = getattr(lg, "detalhes", None)
                if det is None:
                    det = getattr(lg, "detalhe", "")
                resultado.append(
                    {
                        "id": getattr(lg, "id", ""),
                        "usuario_id": getattr(lg, "usuario_id", None),
                        "acao": getattr(lg, "acao", "") or "",
                        "detalhe": det or "",
                        "criado_em": getattr(lg, "criado_em", None),
                    }
                )
            return resultado
        except Exception:
            return []
    finally:
        db.close()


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
    finally:
        db.close()

    logs = _buscar_logs_seguro(
        session_factory=session_factory,
        log_auditoria_model=log_auditoria_model,
        escritorio_id=int(escritorio_id),
        limite=1000,
    )

    mapa_users: Dict[int, str] = {}
    for u in usuarios or []:
        uid_val = getattr(u, "id", None)
        if uid_val is not None:
            nome_u = getattr(u, "nome", "") or f"Usuário #{uid_val}"
            email_u = getattr(u, "email", "") or ""
            mapa_users[int(uid_val)] = f"{nome_u} ({email_u})" if email_u else nome_u

    linhas: List[Dict[str, Any]] = []
    for lg in logs or []:
        uid_lg = lg.get("usuario_id")
        if uid_lg is not None:
            try:
                nome_func = mapa_users.get(int(uid_lg), f"Usuário #{uid_lg}")
            except (TypeError, ValueError):
                nome_func = f"Usuário #{uid_lg}"
        else:
            nome_func = "Sistema"

        criado_em = lg.get("criado_em")
        data_hora_str = (
            criado_em.strftime("%d/%m/%Y %H:%M:%S")
            if hasattr(criado_em, "strftime")
            else str(criado_em or "")
        )

        detalhe_val = lg.get("detalhes")
        if detalhe_val is None:
            detalhe_val = lg.get("detalhe", "")

        linhas.append(
            {
                "ID": lg.get("id", ""),
                "Data/Hora": data_hora_str,
                "Funcionário": nome_func,
                "Ação": lg.get("acao", "") or "",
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
