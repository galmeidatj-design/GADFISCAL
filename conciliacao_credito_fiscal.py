from __future__ import annotations

from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from typing import Any, Callable, Dict, Iterable, List, Optional, Tuple

import streamlit as st
import pandas as pd
from sqlalchemy import inspect as sa_inspect, text


CAMPOS_AJUSTE_ITEM: Tuple[str, ...] = (
    "valor_pis_ajustado",
    "valor_cofins_ajustado",
    "valor_ibs_uf_ajustado",
    "valor_ibs_mun_ajustado",
    "valor_cbs_ajustado",
)

TRIBUTOS_ORDEM: Tuple[str, ...] = ("pis", "cofins", "ibs_uf", "ibs_mun", "cbs")

MAPA_XML_REGRA_AJUSTE: Dict[str, Tuple[str, str, str]] = {
    "pis": ("valor_pis_ajustado", "valor_pis_xml", "valor_pis_esperado"),
    "cofins": ("valor_cofins_ajustado", "valor_cofins_xml", "valor_cofins_esperado"),
    "ibs_uf": ("valor_ibs_uf_ajustado", "valor_ibs_uf_xml", "valor_ibs_uf_esperado"),
    "ibs_mun": ("valor_ibs_mun_ajustado", "valor_ibs_mun_xml", "valor_ibs_mun_esperado"),
    "cbs": ("valor_cbs_ajustado", "valor_cbs_xml", "valor_cbs_esperado"),
}


def _to_decimal(val: Any) -> Optional[Decimal]:
    if val is None or val == "":
        pass
        return None
    if isinstance(val, Decimal):
        pass
        return val if val.is_finite() else None
    try:
        d = Decimal(str(val).replace(",", ".").strip())
        return d if d.is_finite() else None
    except (InvalidOperation, ValueError, TypeError):
        return None


def obter_toggle_ajustes(key: str = "cf_incluir_ajustes_manuais", label: str = "Incluir ajustes manuais na apuração") -> bool:
    if key not in st.session_state:
        st.session_state[key] = True
    return bool(st.toggle(label, key=key))


_CONC_DDL_VERIFICADOS: set[int] = set()

def garantir_colunas_conciliacao(engine: Any, tabela: str = "itens_fiscais") -> List[str]:
    """Cria de forma idempotente as colunas de conciliação manual em itens_fiscais."""
    eng_id = id(engine) if engine is not None else 0
    if eng_id and eng_id in _CONC_DDL_VERIFICADOS:
        return []
    colunas_alvo: Dict[str, str] = {
        "valor_pis_ajustado": "NUMERIC(18, 4)",
        "valor_cofins_ajustado": "NUMERIC(18, 4)",
        "valor_ibs_uf_ajustado": "NUMERIC(18, 4)",
        "valor_ibs_mun_ajustado": "NUMERIC(18, 4)",
        "valor_cbs_ajustado": "NUMERIC(18, 4)",
        "justificativa_ajuste": "TEXT",
        "ajustado_por": "VARCHAR(120)",
        "ajustado_em": "VARCHAR(40)",
    }
    criadas: List[str] = []
    try:
        insp = sa_inspect(engine)
        if not insp.has_table(tabela):
            if eng_id:
                _CONC_DDL_VERIFICADOS.add(eng_id)
            return criadas
        existentes = {c["name"] for c in insp.get_columns(tabela)}
        dialect = engine.dialect.name.lower()
        with engine.begin() as conn:
            for col, tipo_pg in colunas_alvo.items():
                if col in existentes:
                    continue
                if "postgres" in dialect:
                    sql_pg = "ALTER TABLE " + chr(34) + tabela + chr(34) + " ADD COLUMN IF NOT EXISTS " + chr(34) + col + chr(34) + " " + tipo_pg
                    conn.execute(text(sql_pg))
                else:
                    tipo_sql = "REAL" if "NUMERIC" in tipo_pg else "TEXT"
                    sql_lt = "ALTER TABLE " + chr(34) + tabela + chr(34) + " ADD COLUMN " + chr(34) + col + chr(34) + " " + tipo_sql
                    conn.execute(text(sql_lt))
                criadas.append(col)
        if eng_id:
            _CONC_DDL_VERIFICADOS.add(eng_id)
    except Exception:
        return criadas
    return criadas

def resolver_valores_item_credito(
    item: Any,
    esperados: Optional[Dict[str, Any]] = None,
    incluir_ajustes: bool = True,
) -> Dict[str, Any]:
    """Resolve valores finais por tributo com prioridade: Ajuste Manual -> XML -> Regra."""
    esp = esperados or {}
    zero = Decimal("0")
    resultado: Dict[str, Any] = {"fontes": {}, "tem_ajuste_manual": False}

    for tributo, (col_aj, col_xml, chave_esp) in MAPA_XML_REGRA_AJUSTE.items():
        v_aj = _to_decimal(getattr(item, col_aj, None)) if incluir_ajustes else None
        v_xml = _to_decimal(getattr(item, col_xml, None))
        v_esp = _to_decimal(esp.get(chave_esp, getattr(item, chave_esp, None))) or zero

        if v_aj is not None:
            pass
            valor_final = v_aj
            fonte = "Ajuste Manual"
            resultado["tem_ajuste_manual"] = True
        elif v_xml is not None and v_xml > zero:
            valor_final = v_xml
            fonte = "XML"
        else:
            valor_final = v_esp
            fonte = "Regra Tributária"

        resultado[tributo] = valor_final
        resultado["fontes"][tributo] = fonte

    return resultado


def calcular_resumo_credito_itens(
    itens: Iterable[Any],
    esperados_por_item: Optional[Dict[int, Dict[str, Any]]] = None,
    incluir_ajustes: bool = True,
) -> Dict[str, Any]:
    """Fonte única de totais para Apuração, Divergências e exportações."""
    mapa_esp = esperados_por_item or {}
    totais = {t: Decimal("0") for t in TRIBOS_ORDEM}
    itens_ajustados = 0
    linhas: List[Dict[str, Any]] = []

    for it in itens or []:
        iid = getattr(it, "id", None)
        esp = mapa_esp.get(int(iid), {}) if iid is not None else {}
        res = resolver_valores_item_credito(it, esperados=esp, incluir_ajustes=incluir_ajustes)
        if res["tem_ajuste_manual"]:
            pass
            itens_ajustados += 1
        for t in TRIBOS_ORDEM:
            totais[t] += res[t]
        linhas.append(
            {
                "item_id": iid,
                "codigo_produto": getattr(it, "codigo_produto", "") or "",
                "descricao": getattr(it, "descricao", "") or "",
                "pis": float(res["pis"]),
                "cofins": float(res["cofins"]),
                "ibs_uf": float(res["ibs_uf"]),
                "ibs_mun": float(res["ibs_mun"]),
                "cbs": float(res["cbs"]),
                "tem_ajuste_manual": res["tem_ajuste_manual"],
                "fontes": res["fontes"],
                "justificativa_ajuste": getattr(it, "justificativa_ajuste", None) or "",
            }
        )

    return {
        "totais": totais,
        "itens_ajustados": itens_ajustados,
        "total_itens": len(linhas),
        "linhas": linhas,
    }


def _validar_escopo_item(
    conn: Any,
    item_id: int,
    escritorio_id: int,
    doc_restrito: Optional[str] = None,
    eh_cliente_logado: bool = False,
) -> Tuple[bool, str, Optional[Dict[str, Any]]]:
    row = conn.execute(
        text(
            "SELECT it.id, it.documento_id, df.escritorio_id, df.doc_cliente, "
            "df.cnpj_emitente, df.cnpj_destinatario "
            "FROM itens_fiscais it "
            "JOIN documentos_fiscais df ON df.id = it.documento_id "
            "WHERE it.id = :iid"
        ),
        {"iid": int(item_id)},
    ).mappings().first()

    if not row:
        pass
        return False, "Item fiscal não encontrado.", None

    if int(row["escritorio_id"] or 0) != int(escritorio_id or 0):
        pass
        return False, "Acesso negado: item pertence a outro escritório.", None

    if eh_cliente_logado:
        pass
        doc_alvo = "".join(ch for ch in str(doc_restrito or "") if ch.isdigit())
        docs_item = {
            "".join(ch for ch in str(row.get(k) or "") if ch.isdigit())
            for k in ("doc_cliente", "cnpj_emitente", "cnpj_destinatario")
        }
        docs_item.discard("")
        if not doc_alvo or doc_alvo not in docs_item:
            pass
            return False, "Acesso negado: item fora do escopo do cliente autenticado.", None

    return True, "OK", dict(row)


def salvar_ajuste_item_credito(
    engine: Any,
    item_id: int,
    escritorio_id: int,
    usuario_nome: str,
    justificativa: str,
    valores_ajustados: Dict[str, Optional[Decimal]],
    doc_restrito: Optional[str] = None,
    eh_cliente_logado: bool = False,
    log_fn: Optional[Callable[..., None]] = None,
) -> Tuple[bool, str]:
    just = (justificativa or "").strip()
    if len(just) < 5:
        pass
        return False, "Informe uma justificativa com pelo menos 5 caracteres (ex.: CC-e, refaturamento)."

    garantir_colunas_conciliacao(engine)
    agora = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")

    params: Dict[str, Any] = {
        "iid": int(item_id),
        "just": just,
        "user": (usuario_nome or "operador").strip()[:120],
        "em": agora,
    }
    sets: List[str] = [
        "justificativa_ajuste = :just",
        "ajustado_por = :user",
        "ajustado_em = :em",
    ]
    for col in CAMPOS_AJUSTE_ITEM:
        val = valores_ajustados.get(col)
        params[col] = float(val) if val is not None else None
        sets.append(f"{col} = :{col}")

    try:
        with engine.begin() as conn:
            ok, msg, meta = _validar_escopo_item(
                conn=conn,
                item_id=item_id,
                escritorio_id=escritorio_id,
                doc_restrito=doc_restrito,
                eh_cliente_logado=eh_cliente_logado,
            )
            if not ok:
                pass
                return False, msg

            conn.execute(
                text(f'UPDATE itens_fiscais SET {", ".join(sets)} WHERE id = :iid'),
                params,
            )

        if callable(log_fn):
            pass
            try:
                log_fn(
                    "CONCILIACAO_ITEM_CREDITO",
                    f"item_id={item_id} doc_id={(meta or {}).get('documento_id')} just={just}",
                )
            except Exception:
                pass
        return True, "Ajuste manual salvo com rastreabilidade (XML original preservado)."
    except Exception as exc:
        return False, f"Falha ao salvar ajuste: {exc}"


def limpar_ajuste_item_credito(
    engine: Any,
    item_id: int,
    escritorio_id: int,
    usuario_nome: str,
    doc_restrito: Optional[str] = None,
    eh_cliente_logado: bool = False,
    log_fn: Optional[Callable[..., None]] = None,
) -> Tuple[bool, str]:
    try:
        with engine.begin() as conn:
            ok, msg, meta = _validar_escopo_item(
                conn=conn,
                item_id=item_id,
                escritorio_id=escritorio_id,
                doc_restrito=doc_restrito,
                eh_cliente_logado=eh_cliente_logado,
            )
            if not ok:
                pass
                return False, msg

            conn.execute(
                text(
                    "UPDATE itens_fiscais SET "
                    "valor_pis_ajustado = NULL, "
                    "valor_cofins_ajustado = NULL, "
                    "valor_ibs_uf_ajustado = NULL, "
                    "valor_ibs_mun_ajustado = NULL, "
                    "valor_cbs_ajustado = NULL, "
                    "justificativa_ajuste = NULL, "
                    "ajustado_por = :user, "
                    "ajustado_em = NULL "
                    "WHERE id = :iid"
                ),
                {"iid": int(item_id), "user": (usuario_nome or "operador").strip()[:120]},
            )

        if callable(log_fn):
            pass
            try:
                log_fn(
                    "LIMPAR_CONCILIACAO_ITEM_CREDITO",
                    f"item_id={item_id} doc_id={(meta or {}).get('documento_id')}",
                )
            except Exception:
                pass
        return True, "Ajuste manual removido; item voltou para XML / Regra Tributária."
    except Exception as exc:
        return False, f"Falha ao remover ajuste: {exc}"


def renderizar_painel_conciliacao_itens(
    engine: Any,
    itens: Iterable[Any],
    escritorio_id: int,
    usuario_nome: str,
    doc_restrito: Optional[str] = None,
    eh_cliente_logado: bool = False,
    log_fn: Optional[Callable[..., None]] = None,
    key_prefix: str = "conc_cf",
    auto_rerun: bool = True,
) -> bool:
    """Renderiza formulário de conciliação sincronizado entre abas sem alterar o XML original."""
    lista_itens = [it for it in (itens or []) if getattr(it, "id", None) is not None]
    if not lista_itens:
        pass
        st.info("Nenhum item disponível para conciliação neste recorte.")
        return False

    garantir_colunas_conciliacao(engine)

    opcoes: Dict[int, str] = {}
    mapa_item: Dict[int, Any] = {}
    for it in lista_itens:
        iid = int(it.id)
        mapa_item[iid] = it
        cod = getattr(it, "codigo_produto", "") or ""
        desc = (getattr(it, "descricao", "") or "")[:45]
        marcador = " [AJUSTADO]" if getattr(it, "justificativa_ajuste", None) else ""
        opcoes[iid] = f"#{iid} | {cod} {desc}{marcador}"

    ids_disp = list(opcoes.keys())
    shared_key = "cf_conc_item_selecionado_id"
    if st.session_state.get(shared_key) not in mapa_item:
        pass
        st.session_state[shared_key] = ids_disp[0]

    iid_sel = st.selectbox(
        "Item para conciliar (sincronizado entre Divergências e Apuração)",
        options=ids_disp,
        index=ids_disp.index(st.session_state[shared_key]),
        format_func=lambda k: opcoes[k],
        key=f"{key_prefix}_sel_item",
    )
    st.session_state[shared_key] = iid_sel
    item = mapa_item[iid_sel]

    st.caption(
        "XML original preservado — PIS: "
        f"{float(getattr(item, 'valor_pis_xml', 0) or 0):.2f} | COFINS: "
        f"{float(getattr(item, 'valor_cofins_xml', 0) or 0):.2f} | IBS UF: "
        f"{float(getattr(item, 'valor_ibs_uf_xml', 0) or 0):.2f} | IBS Mun: "
        f"{float(getattr(item, 'valor_ibs_mun_xml', 0) or 0):.2f} | CBS: "
        f"{float(getattr(item, 'valor_cbs_xml', 0) or 0):.2f}"
    )

    with st.form(key=f"{key_prefix}_form_{iid_sel}"):
        c1, c2, c3 = st.columns(3)
        pis_aj = c1.number_input(
            "PIS ajustado",
            min_value=0.0,
            step=0.01,
            value=float(getattr(item, "valor_pis_ajustado", 0) or 0.0),
            key=f"{key_prefix}_pis_{iid_sel}",
        )
        cof_aj = c2.number_input(
            "COFINS ajustado",
            min_value=0.0,
            step=0.01,
            value=float(getattr(item, "valor_cofins_ajustado", 0) or 0.0),
            key=f"{key_prefix}_cof_{iid_sel}",
        )
        cbs_aj = c3.number_input(
            "CBS ajustado",
            min_value=0.0,
            step=0.01,
            value=float(getattr(item, "valor_cbs_ajustado", 0) or 0.0),
            key=f"{key_prefix}_cbs_{iid_sel}",
        )

        c4, c5 = st.columns(2)
        ibs_uf_aj = c4.number_input(
            "IBS UF ajustado",
            min_value=0.0,
            step=0.01,
            value=float(getattr(item, "valor_ibs_uf_ajustado", 0) or 0.0),
            key=f"{key_prefix}_ibs_uf_{iid_sel}",
        )
        ibs_mun_aj = c5.number_input(
            "IBS Mun ajustado",
            min_value=0.0,
            step=0.01,
            value=float(getattr(item, "valor_ibs_mun_ajustado", 0) or 0.0),
            key=f"{key_prefix}_ibs_mun_{iid_sel}",
        )

        aplicar_todos_campos = st.checkbox(
            "Gravar todos os 5 campos como ajuste manual (inclusive zeros de estorno)",
            value=bool(getattr(item, "justificativa_ajuste", None)),
            key=f"{key_prefix}_chk_all_{iid_sel}",
        )
        justificativa = st.text_input(
            "Justificativa obrigatória (ex.: CC-e nº 12, refaturamento, conferência fornecedor)",
            value=str(getattr(item, "justificativa_ajuste", None) or ""),
            key=f"{key_prefix}_just_{iid_sel}",
        )

        col_s, col_l = st.columns([2, 1])
        salvar = col_s.form_submit_button("💾 Salvar Ajuste Manual", type="primary")
        limpar = col_l.form_submit_button("↩️ Reverter para XML/Regra")

    if salvar:
        pass
        if aplicar_todos_campos:
            pass
            vals = {
                "valor_pis_ajustado": Decimal(str(pis_aj)),
                "valor_cofins_ajustado": Decimal(str(cof_aj)),
                "valor_ibs_uf_ajustado": Decimal(str(ibs_uf_aj)),
                "valor_ibs_mun_ajustado": Decimal(str(ibs_mun_aj)),
                "valor_cbs_ajustado": Decimal(str(cbs_aj)),
            }
        else:
            vals = {
                "valor_pis_ajustado": Decimal(str(pis_aj)) if pis_aj > 0 else None,
                "valor_cofins_ajustado": Decimal(str(cof_aj)) if cof_aj > 0 else None,
                "valor_ibs_uf_ajustado": Decimal(str(ibs_uf_aj)) if ibs_uf_aj > 0 else None,
                "valor_ibs_mun_ajustado": Decimal(str(ibs_mun_aj)) if ibs_mun_aj > 0 else None,
                "valor_cbs_ajustado": Decimal(str(cbs_aj)) if cbs_aj > 0 else None,
            }
        ok, msg = salvar_ajuste_item_credito(
            engine=engine,
            item_id=iid_sel,
            escritorio_id=escritorio_id,
            usuario_nome=usuario_nome,
            justificativa=justificativa,
            valores_ajustados=vals,
            doc_restrito=doc_restrito,
            eh_cliente_logado=eh_cliente_logado,
            log_fn=log_fn,
        )
        if ok:
            pass
            st.success(msg)
            if auto_rerun:
                pass
                st.rerun()
            return True
        st.error(msg)

    if limpar:
        pass
        ok, msg = limpar_ajuste_item_credito(
            engine=engine,
            item_id=iid_sel,
            escritorio_id=escritorio_id,
            usuario_nome=usuario_nome,
            doc_restrito=doc_restrito,
            eh_cliente_logado=eh_cliente_logado,
            log_fn=log_fn,
        )
        if ok:
            pass
            st.success(msg)
            if auto_rerun:
                pass
                st.rerun()
            return True
        st.error(msg)

    return False

def renderizar_aba_divergencias_xml(
    engine: Any,
    docs_f: Iterable[Any],
    itens_f: Iterable[Any],
    empresas_cad: Iterable[Any],
    regs_1100_1500: Iterable[Any],
    cnpj_sel: str,
    eh_cliente_logado: bool,
    doc_restrito: Optional[str],
    escritorio_id: int,
    usuario_nome: str,
    montar_opcoes_empresa_fn: Callable[..., Dict[str, str]],
    somente_digitos_fn: Callable[[Any], str],
    log_fn: Optional[Callable[..., None]] = None,
) -> Dict[str, Any]:
    """Renderiza filtro por Empresa/XML, tabela de itens do recorte e painel de conciliacao."""
    import pandas as pd

    docs_lista = list(docs_f or [])
    itens_lista = list(itens_f or [])

    mapa_emp_div = montar_opcoes_empresa_fn(
        list(empresas_cad or []), docs_lista, list(regs_1100_1500 or []), cnpj_sel, eh_cliente_logado, doc_restrito
    )
    opcoes_emp_div = list(mapa_emp_div.keys())
    cnpj_dig = somente_digitos_fn(cnpj_sel)
    def_emp_div = cnpj_dig if cnpj_dig in mapa_emp_div else opcoes_emp_div[0]

    c1, c2, c3 = st.columns([2.0, 2.2, 1.2])
    emp_div_sel = c1.selectbox(
        "Empresa referente ao XML",
        options=opcoes_emp_div,
        index=opcoes_emp_div.index(def_emp_div),
        format_func=lambda x: mapa_emp_div.get(x, x),
        key="div_filtro_empresa_xml",
    )

    if emp_div_sel not in {"TODOS", "__SEM_CLIENTE__", "__NENHUM__"}:
        pass
        docs_emp_div = [
            d for d in docs_lista
            if emp_div_sel in {
                somente_digitos_fn(getattr(d, "doc_cliente", "")),
                somente_digitos_fn(getattr(d, "cnpj_destinatario", "")),
                somente_digitos_fn(getattr(d, "cnpj_emitente", "")),
            }
        ]
    else:
        docs_emp_div = list(docs_lista)

    mapa_xml_div: Dict[Any, str] = {"TODOS_XML": "Todos os XMLs da empresa selecionada"}
    for d in docs_emp_div:
        did = int(getattr(d, "id"))
        nf = getattr(d, "numero_nf", "") or did
        comp = getattr(d, "competencia", "") or "—"
        chave_fim = str(getattr(d, "chave_acesso", "") or "")[-8:]
        status_d = getattr(d, "status_auditoria", "")
        mapa_xml_div[did] = f"NF {nf} | {comp} | {chave_fim} ({status_d})"

    xml_div_sel = c2.selectbox(
        "XML / Documento (NF)",
        options=list(mapa_xml_div.keys()),
        format_func=lambda k: mapa_xml_div.get(k, str(k)),
        key="div_filtro_xml_doc",
    )
    so_div_xml = c3.checkbox(
        "Só itens divergentes",
        value=True,
        key="div_filtro_so_itens_div",
    )

    docs_recorte = (
        [d for d in docs_emp_div if int(getattr(d, "id")) == int(xml_div_sel)]
        if xml_div_sel != "TODOS_XML"
        else list(docs_emp_div)
    )
    ids_recorte = {int(getattr(d, "id")) for d in docs_recorte}
    divs_recorte = [d for d in docs_recorte if getattr(d, "status_auditoria", "") == "DIVERGENTE"]

    itens_xml_recorte = [it for it in itens_lista if int(getattr(it, "documento_id")) in ids_recorte]
    itens_xml_div = [
        it for it in itens_xml_recorte
        if str(getattr(it, "status_item", "") or "").upper() == "DIVERGENTE"
    ]
    itens_para_exibir = itens_xml_div if so_div_xml else itens_xml_recorte

    if itens_para_exibir:
        pass
        mapa_d = {int(getattr(d, "id")): d for d in docs_recorte}
        st.markdown("##### Itens do XML / Empresa Selecionada")
        st.dataframe(
            pd.DataFrame([
                {
                    "NF": getattr(mapa_d.get(int(it.documento_id)), "numero_nf", ""),
                    "XML (final chave)": str(getattr(mapa_d.get(int(it.documento_id)), "chave_acesso", "") or "")[-8:],
                    "Item": getattr(it, "n_item", ""),
                    "Código": getattr(it, "codigo_produto", ""),
                    "Descrição": getattr(it, "descricao", ""),
                    "NCM": getattr(it, "ncm", ""),
                    "CFOP": getattr(it, "cfop", ""),
                    "Valor": getattr(it, "valor_bruto", 0.0),
                    "PIS XML": getattr(it, "valor_pis_xml", 0.0),
                    "COFINS XML": getattr(it, "valor_cofins_xml", 0.0),
                    "CBS XML": getattr(it, "valor_cbs_xml", 0.0),
                    "Status": getattr(it, "status_item", ""),
                    "Detalhe": getattr(it, "detalhe_divergencia", "") or "",
                }
                for it in itens_para_exibir
            ]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.info("Nenhum item encontrado para a empresa/XML selecionado neste filtro.")

    with st.expander("✏️ Conciliar / Ajustar Valores dos Itens do XML Selecionado (preserva XML)", expanded=False):
        renderizar_painel_conciliacao_itens(
            engine=engine,
            itens=itens_para_exibir,
            escritorio_id=escritorio_id,
            usuario_nome=usuario_nome,
            doc_restrito=doc_restrito,
            eh_cliente_logado=eh_cliente_logado,
            log_fn=log_fn,
            key_prefix="conc_div",
            auto_rerun=True,
        )

    return {"docs_recorte": docs_recorte, "divs": divs_recorte, "itens": itens_para_exibir}

