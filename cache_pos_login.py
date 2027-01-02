from typing import Any, Callable, Dict, List, Set
import re
import streamlit as st
from sqlalchemy.orm import defer, inspect as sa_inspect


def _somente_digitos_local(valor: Any) -> str:
    return re.sub(r"\D+", "", str(valor or ""))


def _chunks_ids(ids: List[int], tamanho: int = 500):
    for i in range(0, len(ids), tamanho):
        yield ids[i : i + tamanho]


def _extrair_docs_competencia(doc: Any) -> str:
    for attr in ("competencia", "comp", "periodo"):
        val = getattr(doc, attr, None)
        if val:
            return str(val).strip()
    data_emissao = getattr(doc, "data_emissao", None) or getattr(doc, "dt_emissao", None)
    if data_emissao is not None:
        texto = str(data_emissao).strip()
        if len(texto) >= 7 and texto[4] == "-":
            return f"{texto[5:7]}/{texto[:4]}"
        if len(texto) >= 10 and texto[2] == "/":
            return texto[3:10]
    return ""


def _doc_pertence_ao_cliente(doc: Any, doc_limpo: str) -> bool:
    if not doc_limpo:
        return False
    candidatos = {
        _somente_digitos_local(getattr(doc, "cnpj_destinatario", "")),
        _somente_digitos_local(getattr(doc, "cnpj_emitente", "")),
        _somente_digitos_local(getattr(doc, "doc_cliente", "")),
        _somente_digitos_local(getattr(doc, "passaporte_doc", "")),
    }
    candidatos.discard("")
    return doc_limpo in candidatos


def _registro_vinculado_estrito(obj: Any, doc_limpo: str, attrs: List[str]) -> bool:
    """Fail-closed: nunca libera registro com campo vazio para cliente de passaporte."""
    if not doc_limpo:
        return False
    valores = {_somente_digitos_local(getattr(obj, a, "")) for a in attrs}
    valores.discard("")
    return doc_limpo in valores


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


@st.cache_data(ttl=60, max_entries=64, show_spinner=False)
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
    _filtrar_docs_por_competencia: bool = False,
    _incluir_itens_no_cache: bool = True,
) -> Dict[str, List[Any]]:
    scope_upper = str(passaporte_scope or "").strip().upper()
    # Modo interno (liberação de passaportes / gestão do escritório) só vale quando NÃO há sessão de cliente
    modo_interno_gestao = (
        not bool(eh_cliente_logado)
        and not bool(modo_cli_leitura)
        and (scope_upper in {"", "INTERNO"} or scope_upper.startswith("ESCRITORIO"))
    )
    is_cliente = not modo_interno_gestao
    doc_limpo = _somente_digitos_local(doc_restrito)

    # Fail-closed: qualquer contexto de cliente/passaporte sem documento válido retorna vazio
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
            docs_all = [d for d in (docs_all or []) if _doc_pertence_ao_cliente(d, doc_limpo)]
        elif cnpj_sel not in {"", "TODOS"}:
            cnpj_alvo = _somente_digitos_local(cnpj_sel)
            if cnpj_alvo:
                docs_all = [d for d in (docs_all or []) if _doc_pertence_ao_cliente(d, cnpj_alvo)]

        if _filtrar_docs_por_competencia and comp_sel and comp_sel != "TODAS":
            comp_alvo = str(comp_sel).strip()
            docs_all = [d for d in (docs_all or []) if _extrair_docs_competencia(d) == comp_alvo]

        empresas_raw = (
            db.query(_EmpresaCadastro)
            .filter(_EmpresaCadastro.escritorio_id == int(esc_id))
            .order_by(_EmpresaCadastro.razao_social.asc())
            .all()
        )
        empresas_cad = (
            _filtrar_empresas_por_origem_estrito(empresas_raw, modo_cliente=bool(is_cliente))
            if callable(_filtrar_empresas_por_origem_estrito)
            else empresas_raw
        )
        if is_cliente:
            empresas_cad = [
                e
                for e in (empresas_cad or [])
                if _registro_vinculado_estrito(e, doc_limpo, ["cnpj", "doc_cliente", "passaporte_doc"])
            ]

        regras = (
            db.query(_RegraTributaria)
            .filter(_RegraTributaria.escritorio_id == int(esc_id))
            .order_by(_RegraTributaria.prioridade.asc(), _RegraTributaria.id.asc())
            .all()
        )
        if is_cliente:
            regras = [
                r
                for r in (regras or [])
                if _registro_vinculado_estrito(r, doc_limpo, ["cnpj_emitente", "doc_cliente", "passaporte_doc"])
            ]

        if is_cliente:
            lote_ids_cli: Set[Any] = {
                getattr(d, "lote_id", None)
                for d in (docs_all or [])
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
                l
                for l in (lotes or [])
                if (
                    getattr(l, "id", None) in lote_ids_cli
                    or _registro_vinculado_estrito(l, doc_limpo, ["doc_cliente_contexto", "doc_cliente", "passaporte_doc"])
                )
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
        if comp_sel and comp_sel != "TODAS":
            q_1100 = q_1100.filter(_RegistroCredito11001500.competencia == comp_sel)
        regs_1100_1500 = q_1100.order_by(_RegistroCredito11001500.id.desc()).all()
        if is_cliente:
            regs_1100_1500 = [
                r
                for r in (regs_1100_1500 or [])
                if _registro_vinculado_estrito(r, doc_limpo, ["doc_cliente", "cnpj", "passaporte_doc"])
            ]
        elif cnpj_sel != "TODOS" and cnpj_filtro:
            regs_1100_1500 = [
                r
                for r in (regs_1100_1500 or [])
                if _registro_vinculado_estrito(r, cnpj_filtro, ["doc_cliente", "cnpj", "passaporte_doc"])
            ]

        q_pend = db.query(_PendenciaFechamento).filter(
            _PendenciaFechamento.escritorio_id == int(esc_id)
        )
        if comp_sel and comp_sel != "TODAS":
            q_pend = q_pend.filter(_PendenciaFechamento.competencia == comp_sel)
        pendencias_db = q_pend.order_by(_PendenciaFechamento.id.desc()).all()
        if is_cliente:
            pendencias_db = [
                p
                for p in (pendencias_db or [])
                if _registro_vinculado_estrito(p, doc_limpo, ["doc_cliente", "cnpj", "passaporte_doc"])
            ]
        elif cnpj_sel != "TODOS" and cnpj_filtro:
            pendencias_db = [
                p
                for p in (pendencias_db or [])
                if _registro_vinculado_estrito(p, cnpj_filtro, ["doc_cliente", "cnpj", "passaporte_doc"])
            ]

        itens_all: List[Any] = []
        if _incluir_itens_no_cache:
            doc_ids_all = [int(d.id) for d in (docs_all or []) if getattr(d, "id", None) is not None]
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
