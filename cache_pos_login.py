from typing import Any, Callable, Dict, List, Set
import re
import streamlit as st
from sqlalchemy.orm import defer, inspect as sa_inspect


def _somente_digitos_local(valor: Any) -> str:
    return re.sub(r"\D+", "", str(valor or ""))


def _chunks_ids(ids: List[int], tamanho: int = 500):
    for i in range(0, len(ids), tamanho):
        yield ids[i : i + tamanho]


def _orm_obj_to_dict(obj, ignorar_colunas=None):
    if obj is None or isinstance(obj, (str, int, float, bool)):
        return obj
    if isinstance(obj, dict):
        return {k: _orm_obj_to_dict(v, ignorar_colunas) for k, v in obj.items()}
    if isinstance(obj, (list, tuple, set)):
        return [_orm_obj_to_dict(x, ignorar_colunas) for x in obj]
    mapper = getattr(obj, "__mapper__", None)
    if mapper is not None:
        ignorar = set(ignorar_colunas or ())
        state = sa_inspect(obj)
        unloaded = set(state.unloaded)
        out = {}
        for col in mapper.columns:
            if col.key in ignorar or col.key in unloaded:
                out[col.key] = None
                continue
            out[col.key] = _orm_obj_to_dict(getattr(obj, col.key, None), ignorar_colunas)
        return out
    data = getattr(obj, "__dict__", None)
    if isinstance(data, dict):
        return {k: _orm_obj_to_dict(v, ignorar_colunas) for k, v in data.items() if not str(k).startswith("_")}
    return str(obj)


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
    scope_upper = str(passaporte_scope or "").strip().upper()
    eh_portal_cliente_restrito = bool(eh_cliente_logado) and not scope_upper.startswith("ESCRITORIO")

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
        if eh_portal_cliente_restrito and doc_limpo:
            empresas_cad = [
                e for e in (empresas_cad or [])
                if _somente_digitos_local(getattr(e, "cnpj", "") or getattr(e, "doc_cliente", "")) == doc_limpo
            ]

        regras = (
            db.query(_RegraTributaria)
            .filter(_RegraTributaria.escritorio_id == int(esc_id))
            .order_by(_RegraTributaria.prioridade.asc(), _RegraTributaria.id.asc())
            .all()
        )
        if is_cliente:
            regras = [
                r for r in (regras or [])
                if _somente_digitos_local(getattr(r, "cnpj_emitente", "") or getattr(r, "doc_cliente", "")) in {"", doc_limpo}
            ]

        if is_cliente:
            lote_ids_cli: Set[Any] = {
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
            lotes = [
                l for l in (lotes or [])
                if _somente_digitos_local(getattr(l, "doc_cliente_contexto", "")) in {"", doc_limpo}
            ]
        else:
            lotes = (
                db.query(_LoteImportacao)
                .filter(_LoteImportacao.escritorio_id == int(esc_id))
                .order_by(_LoteImportacao.id.desc())
                .all()
            )

        cnpj_filtro = _somente_digitos_local(cnpj_sel)
        q_1100 = db.query(_RegistroCredito11001500).filter(
            _RegistroCredito11001500.escritorio_id == int(esc_id)
        )
        if comp_sel != "TODAS":
            q_1100 = q_1100.filter(_RegistroCredito11001500.competencia == comp_sel)
        regs_1100_1500 = q_1100.order_by(_RegistroCredito11001500.id.desc()).all()
        if is_cliente:
            regs_1100_1500 = [
                r for r in regs_1100_1500
                if _somente_digitos_local(getattr(r, "doc_cliente", "")) == doc_limpo
            ]
        elif cnpj_sel != "TODOS" and cnpj_filtro:
            regs_1100_1500 = [
                r for r in regs_1100_1500
                if _somente_digitos_local(getattr(r, "doc_cliente", "")) == cnpj_filtro
            ]

        q_pend = db.query(_PendenciaFechamento).filter(
            _PendenciaFechamento.escritorio_id == int(esc_id)
        )
        if comp_sel != "TODAS":
            q_pend = q_pend.filter(_PendenciaFechamento.competencia == comp_sel)
        pendencias_db = q_pend.order_by(_PendenciaFechamento.id.desc()).all()
        if is_cliente:
            pendencias_db = [
                p for p in pendencias_db
                if _somente_digitos_local(getattr(p, "doc_cliente", "")) == doc_limpo
            ]
        elif cnpj_sel != "TODOS" and cnpj_filtro:
            pendencias_db = [
                p for p in pendencias_db
                if _somente_digitos_local(getattr(p, "doc_cliente", "")) == cnpj_filtro
            ]

        doc_ids_all = [int(d.id) for d in docs_all if getattr(d, "id", None) is not None]
        itens_all: List[Any] = []
        for chunk in _chunks_ids(doc_ids_all):
            itens_all.extend(
                db.query(_ItemFiscal).filter(_ItemFiscal.documento_id.in_(chunk)).all()
            )

        payload = {
            "docs_all": [_orm_obj_to_dict(x, {"xml_raw"}) for x in (docs_all or [])],
            "empresas_cad": [_orm_obj_to_dict(x) for x in (empresas_cad or [])],
            "regras": [_orm_obj_to_dict(x) for x in (regras or [])],
            "lotes": [_orm_obj_to_dict(x) for x in (lotes or [])],
            "regs_1100_1500": [_orm_obj_to_dict(x) for x in (regs_1100_1500 or [])],
            "pendencias_db": [_orm_obj_to_dict(x) for x in (pendencias_db or [])],
            "itens_all": [_orm_obj_to_dict(x) for x in (itens_all or [])],
        }
    finally:
        db.close()

    return payload
