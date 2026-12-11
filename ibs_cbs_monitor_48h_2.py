from datetime import datetime, timezone
from typing import Any, Callable, Dict, Optional

import pandas as pd
import streamlit as st

try:
    from auditoria_ibs_cbs_48h_2_3 import (
        INTERVALO_VERIFICACAO_HORAS,
        TIMEOUT_VERIFICACAO_SEG,
        URLS_PADRAO_IBSCBS,
        consultar_classificacao_ibs_cbs,
        deve_verificar_fonte_ibscbs,
        executar_verificacao_automatica_48h,
        verificar_url_ibscbs_com_cache,
    )
except Exception:
    from auditoria_ibs_cbs_48h_2 import (
        INTERVALO_VERIFICACAO_HORAS,
        TIMEOUT_VERIFICACAO_SEG,
        URLS_PADRAO_IBSCBS,
        consultar_classificacao_ibs_cbs,
        deve_verificar_fonte_ibscbs,
        executar_verificacao_automatica_48h,
        verificar_url_ibscbs_com_cache,
    )


def _utc_now_naive() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def sincronizacao_automatica_48h_silenciosa(
    session_factory: Callable[[], Any],
    fonte_model: Any,
    escritorio_id: int,
    usuario_id: int,
    registrar_log_fn: Optional[Callable[..., None]] = None,
    usuario_nome: str = "Sistema",
    intervalo_horas: int = INTERVALO_VERIFICACAO_HORAS,
    timeout_seg: int = TIMEOUT_VERIFICACAO_SEG,
) -> Dict[str, Any]:
    """Executa verificação silenciosa a cada 48h usando cache e sem travar a UI."""
    limite_h = max(1, int(intervalo_horas or INTERVALO_VERIFICACAO_HORAS))
    db = session_factory()
    try:
        fontes_db = (
            db.query(fonte_model)
            .filter(fonte_model.escritorio_id == escritorio_id)
            .all()
        )
        if not fontes_db:
            for item in URLS_PADRAO_IBSCBS:
                db.add(
                    fonte_model(
                        escritorio_id=escritorio_id,
                        usuario_id=usuario_id,
                        nome_fonte=item["nome"],
                        tipo_dado=item["tipo_dado"],
                        url_endpoint=item["url"],
                        ativa=bool(item.get("ativa", True)),
                        ultimo_status="PADRAO_48H",
                        ultima_mensagem=f"Fonte oficial cadastrada (intervalo {limite_h}h).",
                    )
                )
            db.commit()
            fontes_db = (
                db.query(fonte_model)
                .filter(fonte_model.escritorio_id == escritorio_id)
                .all()
            )

        agora_ref = _utc_now_naive()
        lista_payload = []
        ignoradas_rapidas = 0
        for fnt in fontes_db:
            if not getattr(fnt, "ativa", True):
                continue
            ult = getattr(fnt, "ultima_sync_em", None)
            if not deve_verificar_fonte_ibscbs(ult, limite_h, agora_ref):
                ignoradas_rapidas += 1
                continue
            lista_payload.append(
                {
                    "id": int(fnt.id),
                    "nome": str(fnt.nome_fonte or ""),
                    "tipo_dado": str(fnt.tipo_dado or ""),
                    "url": str(fnt.url_endpoint or ""),
                    "ativa": True,
                    "intervalo_horas": limite_h,
                    "ultima_verificacao": ult,
                }
            )

        if not lista_payload:
            return {
                "intervalo_horas": limite_h,
                "executadas": 0,
                "ignoradas_janela": ignoradas_rapidas,
                "detalhes": [],
            }

        res = executar_verificacao_automatica_48h(
            fontes=lista_payload,
            intervalo_horas=limite_h,
            timeout_seg=timeout_seg,
            forcar=False,
        )
        res["ignoradas_janela"] = int(res.get("ignoradas_janela", 0)) + ignoradas_rapidas

        mapa_by_id = {int(fnt.id): fnt for fnt in fontes_db}
        mapa_by_url = {
            str(fnt.url_endpoint or "").strip(): fnt
            for fnt in fontes_db
            if str(fnt.url_endpoint or "").strip()
        }
        alterou_db = False
        for det in res.get("detalhes", []):
            if not det.get("executou_rede") and not det.get("cache_hit"):
                continue
            fnt = None
            if det.get("id") is not None:
                try:
                    fnt = mapa_by_id.get(int(det["id"]))
                except (TypeError, ValueError):
                    fnt = None
            if fnt is None:
                fnt = mapa_by_url.get(str(det.get("url") or "").strip())
            if fnt is not None:
                fnt.ultima_sync_em = det.get("verificado_em") or agora_ref
                fnt.ultimo_status = str(det.get("status") or "")
                if hasattr(fnt, "ultima_mensagem"):
                    fnt.ultima_mensagem = str(det.get("mensagem") or "")
                if hasattr(fnt, "ultimo_resumo"):
                    fnt.ultimo_resumo = str(det.get("mensagem") or "")
                alterou_db = True
                if registrar_log_fn and det.get("executou_rede"):
                    registrar_log_fn(
                        escritorio_id,
                        usuario_id,
                        usuario_nome,
                        "AUTO_CHECK_IBSCBS_48H",
                        f"{fnt.nome_fonte}: {fnt.ultimo_status} - {fnt.ultima_mensagem}",
                    )
        if alterou_db:
            db.commit()
        return res
    except Exception as e:
        return {
            "intervalo_horas": limite_h,
            "executadas": 0,
            "ignoradas_janela": 0,
            "erro": str(e),
            "detalhes": [],
        }
    finally:
        db.close()


def renderizar_painel_ibscbs_48h(
    session_factory: Callable[[], Any],
    fonte_model: Any,
    escritorio_id: int,
    usuario_id: int,
    usuario_nome: str = "Usuário",
    registrar_log_fn: Optional[Callable[..., None]] = None,
    utcnow_fn: Optional[Callable[[], datetime]] = None,
) -> None:
    """Renderiza gestão e verificação (48h / manual) de fontes IBS & CBS em módulo separado."""
    now_fn = utcnow_fn or _utc_now_naive
    st.divider()
    st.markdown("#### 🌐 Fontes Oficiais & Verificação Automática (48h) — IBS & CBS")
    st.caption(
        f"Verificação configurada a cada {INTERVALO_VERIFICACAO_HORAS}h com cache e timeout curto ({TIMEOUT_VERIFICACAO_SEG}s), "
        "mantendo regras locais intactas se o portal demorar ou bloquear."
    )

    agora_painel = now_fn()
    db = session_factory()
    try:
        fontes = (
            db.query(fonte_model)
            .filter(fonte_model.escritorio_id == escritorio_id)
            .order_by(fonte_model.id.desc())
            .all()
        )
        rows = []
        for fnt in fontes:
            ult = getattr(fnt, "ultima_sync_em", None)
            pendente_48h = deve_verificar_fonte_ibscbs(ult, INTERVALO_VERIFICACAO_HORAS, agora_painel)
            rows.append(
                {
                    "ID": int(fnt.id),
                    "Fonte": str(fnt.nome_fonte or ""),
                    "Tipo": str(fnt.tipo_dado or ""),
                    "URL": str(fnt.url_endpoint or ""),
                    "Ativa": bool(fnt.ativa),
                    "Última Verificação": ult.strftime("%d/%m/%Y %H:%M") if ult else "Nunca",
                    "Janela 48h": "Vencida (verificará)" if pendente_48h else "Dentro da janela",
                    "Status": str(fnt.ultimo_status or ""),
                    "Detalhes": str(fnt.ultima_mensagem or ""),
                }
            )
    finally:
        db.close()

    if rows:
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    c_btn1, _ = st.columns([1.6, 2.4])
    if c_btn1.button("🔄 Atualizar Fontes Agora (Forçar < 48h)", key="btn_forcar_sync_ibscbs_48h", type="primary", use_container_width=True):
        db_f = session_factory()
        try:
            fontes_f = (
                db_f.query(fonte_model)
                .filter(fonte_model.escritorio_id == escritorio_id, fonte_model.ativa.is_(True))
                .all()
            )
            for fnt in fontes_f:
                res_u = verificar_url_ibscbs_com_cache(
                    url=str(fnt.url_endpoint or ""),
                    ultima_verificacao=getattr(fnt, "ultima_sync_em", None),
                    intervalo_horas=INTERVALO_VERIFICACAO_HORAS,
                    timeout_seg=TIMEOUT_VERIFICACAO_SEG,
                    forcar=True,
                )
                fnt.ultima_sync_em = res_u.get("verificado_em") or now_fn()
                fnt.ultimo_status = str(res_u.get("status") or "")
                if hasattr(fnt, "ultima_mensagem"):
                    fnt.ultima_mensagem = str(res_u.get("mensagem") or "")
                if hasattr(fnt, "ultimo_resumo"):
                    fnt.ultimo_resumo = str(res_u.get("mensagem") or "")
                if res_u.get("ok") and res_u.get("resumo_bruto") and hasattr(fnt, "payload_cache"):
                    fnt.payload_cache = str(res_u.get("resumo_bruto"))
                if registrar_log_fn:
                    registrar_log_fn(
                        escritorio_id,
                        usuario_id,
                        usuario_nome,
                        "SYNC_MANUAL_IBSCBS_48H",
                        f"{fnt.nome_fonte}: {fnt.ultimo_status} - {fnt.ultima_mensagem}",
                    )
            db_f.commit()
        finally:
            db_f.close()
        st.success("Verificação manual concluída e status atualizado.")
        st.rerun()

    with st.expander("➕ Cadastrar nova URL de fonte / endpoint"):
        with st.form("form_nova_fonte_ibscbs_48h"):
            n1, n2, n3 = st.columns([2, 1.3, 2.7])
            nome_f = n1.text_input("Nome da Fonte", value="", placeholder="Ex.: Tabela cClassTrib / API")
            tipo_f = n2.selectbox("Tipo", ["cClassTrib", "CST_IBSCBS", "Notas_Tecnicas", "Dados_Abertos"])
            url_f = n3.text_input("URL (HTTP/HTTPS)", value="", placeholder="https://...")
            if st.form_submit_button("Salvar Fonte", type="primary"):
                if not nome_f.strip() or not url_f.strip():
                    st.error("Informe Nome da Fonte e URL.")
                else:
                    db_s = session_factory()
                    try:
                        db_s.add(
                            fonte_model(
                                escritorio_id=escritorio_id,
                                usuario_id=usuario_id,
                                nome_fonte=nome_f.strip(),
                                tipo_dado=tipo_f,
                                url_endpoint=url_f.strip(),
                                ativa=True,
                                ultimo_status="CADASTRADA",
                                ultima_mensagem=f"Fonte cadastrada (verificação a cada {INTERVALO_VERIFICACAO_HORAS}h).",
                            )
                        )
                        db_s.commit()
                    finally:
                        db_s.close()
                    if registrar_log_fn:
                        registrar_log_fn(
                            escritorio_id,
                            usuario_id,
                            usuario_nome,
                            "CADASTRAR_FONTE_IBSCBS",
                            f"{nome_f.strip()} -> {url_f.strip()}",
                        )
                    st.success("Fonte adicionada.")
                    st.rerun()

    with st.expander("🔎 Consulta rápida de cClassTrib / CST (base local + vigência)"):
        cq1, cq2, cq3 = st.columns(3)
        cod_q = cq1.text_input("Código cClassTrib", value="", placeholder="Ex.: 000001")
        cst_q = cq2.text_input("CST IBS/CBS", value="", placeholder="Ex.: 000")
        comp_q = cq3.text_input("Competência (AAAA-MM)", value="", placeholder="Ex.: 2026-12")
        if st.button("Consultar Classificação", key="btn_cons_class_ibscbs"):
            encontrado = consultar_classificacao_ibs_cbs(cod_q, cst_q, comp_q)
            if encontrado:
                st.json(encontrado)
            else:
                st.info("Código/CST não encontrado na tabela base para a competência informada.")
