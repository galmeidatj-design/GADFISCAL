from typing import Any, Callable, Dict, List
import re
import streamlit as st
from sqlalchemy.orm import defer


def _somente_digitos_local(valor: Any) -> str:
    return re.sub(r"\D+", "", str(valor or ""))


@st.cache_data(ttl=60, show_spinner=False)
def carregar_contexto_pos_login_cache(
    esc_id: int,
    eh_cliente_logado: bool,
    doc_restrito: str,
    modo_cli_leitura: bool,
    comp_sel: str,
    cnpj_sel: str,
    cache_rev: int = 0,
    passaporte_scope: str = "INTERNO",
    *,
    _session_local: Callable = None,
    _DocumentoFiscal: Any = None,
    _EmpresaCadastro: Any = None,
    _RegraTributaria: Any = None,
    _LoteImportacao: Any = None,
    _RegistroCredito11001500: Any = None,
    _PendenciaFechamento: Any = None,
    _ItemFiscal: Any = None,
    _filtrar_empresas_por_origem_estrito: Callable = None,
) -> Dict[str, List[Any]]:
    is_cliente = bool(eh_cliente_logado or modo_cli_leitura)
    doc_limpo = _somente_digitos_local(doc_restrito)

    if is_cliente and not doc_limpo:
        return {
            "docs_all": [],
            "empresas_cad": [],
            "regras": [],
            "lotes": [],
            "regs_1100_1500": [],
            "pendencias_db": [],
            "itens_all": [],
        }

    db = _session_local()
    try:
        docs_all = (
            db.query(_DocumentoFiscal)
            .options(defer(_DocumentoFiscal.xml_raw))
            .filter(_DocumentoFiscal.escritorio_id == int(esc_id))
            .order_by(_DocumentoFiscal.id.desc())
            .all()
        )
        if is_cliente:
            docs_all = [
                d
                for d in docs_all
                if doc_limpo
                in {
                    _somente_digitos_local(getattr(d, "cnpj_destinatario", "")),
                    _somente_digitos_local(getattr(d, "cnpj_emitente", "")),
                    _somente_digitos_local(getattr(d, "doc_cliente", "")),
                }
            ]

        empresas_cad = _filtrar_empresas_por_origem_estrito(
            db.query(_EmpresaCadastro)
            .filter(_EmpresaCadastro.escritorio_id == int(esc_id))
            .order_by(_EmpresaCadastro.razao_social.asc())
            .all(),
            modo_cliente=bool(modo_cli_leitura),
        )
        regras = (
            db.query(_RegraTributaria)
            .filter(_RegraTributaria.escritorio_id == int(esc_id))
            .order_by(_RegraTributaria.prioridade.asc(), _RegraTributaria.id.asc())
            .all()
        )

        if is_cliente:
            lote_ids_cli = {
                getattr(d, "lote_id", None)
                for d in docs_all
                if getattr(d, "lote_id", None) is not None
            }
            lotes = (
                db.query(_LoteImportacao)
                .filter(
                    _LoteImportacao.escritorio_id == int(esc_id),
                    _LoteImportacao.id.in_(lote_ids_cli),
                )
                .order_by(_LoteImportacao.id.desc())
                .all()
                if lote_ids_cli
                else []
            )
        else:
            lotes = (
                db.query(_LoteImportacao)
                .filter(_LoteImportacao.escritorio_id == int(esc_id))
                .order_by(_LoteImportacao.id.desc())
                .all()
            )

        q_1100 = db.query(_RegistroCredito11001500).filter(
            _RegistroCredito11001500.escritorio_id == int(esc_id)
        )
        if is_cliente:
            q_1100 = q_1100.filter(_RegistroCredito11001500.doc_cliente == doc_restrito)
        elif cnpj_sel != "TODOS":
            q_1100 = q_1100.filter(_RegistroCredito11001500.doc_cliente == cnpj_sel)
        if comp_sel != "TODAS":
            q_1100 = q_1100.filter(_RegistroCredito11001500.competencia == comp_sel)
        regs_1100_1500 = q_1100.order_by(_RegistroCredito11001500.id.desc()).all()

        q_pend = db.query(_PendenciaFechamento).filter(
            _PendenciaFechamento.escritorio_id == int(esc_id)
        )
        if is_cliente:
            q_pend = q_pend.filter(_PendenciaFechamento.doc_cliente == doc_restrito)
        elif cnpj_sel != "TODOS":
            q_pend = q_pend.filter(_PendenciaFechamento.doc_cliente == cnpj_sel)
        if comp_sel != "TODAS":
            q_pend = q_pend.filter(_PendenciaFechamento.competencia == comp_sel)
        pendencias_db = q_pend.order_by(_PendenciaFechamento.id.desc()).all()

        doc_ids_all = [d.id for d in docs_all]
        itens_all = (
            db.query(_ItemFiscal)
            .filter(_ItemFiscal.documento_id.in_(doc_ids_all))
            .all()
            if doc_ids_all
            else []
        )
    finally:
        db.close()

    return {
        "docs_all": docs_all,
        "empresas_cad": empresas_cad,
        "regras": regras,
        "lotes": lotes,
        "regs_1100_1500": regs_1100_1500,
        "pendencias_db": pendencias_db,
        "itens_all": itens_all,
    }
