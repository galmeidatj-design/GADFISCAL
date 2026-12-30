from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Set, Tuple

ZERO = Decimal("0.00")
CENT = Decimal("0.01")
CEM = Decimal("100")

# CSTs ou códigos/prefixos de cClassTrib típicos de não incidência, isenção, imunidade ou suspensão
CSTS_SEM_TRIBUTACAO_PADRAO: Set[str] = {
    "40",
    "41",
    "50",
    "51",
    "60",
    "040",
    "041",
    "050",
    "051",
    "060",
    "400",
    "410",
    "500",
    "510",
    "550",
}

CCLASS_SEM_TRIBUTACAO_PREFIXOS: Tuple[str, ...] = (
    "200",  # Ex.: imunidades / isenções / diferimentos específicos conforme tabela cClassTrib
    "400",
    "410",
    "500",
    "510",
    "550",
)


def to_dec(valor: Any, padrao: Optional[Decimal] = ZERO) -> Optional[Decimal]:
    if valor is None or valor == "":
        return padrao
    if isinstance(valor, Decimal):
        return valor
    texto = str(valor).strip().replace("R$", "").replace(" ", "")
    if "," in texto and "." in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "," in texto:
        texto = texto.replace(",", ".")
    try:
        return Decimal(texto)
    except Exception:
        return padrao


def r2(valor: Decimal) -> Decimal:
    return valor.quantize(CENT, rounding=ROUND_HALF_UP)


def resolver_base_calculo_item(item: Dict[str, Any]) -> Tuple[Decimal, str]:
    """
    Resolve a base de cálculo própria do item para IBS/CBS:
    1. Usa vBC explícita do grupo IBS/CBS se informada (> 0 ou explicitamente fornecida).
    2. Caso contrário, calcula valor_bruto - desconto_incondicional + frete + seguro + outras_despesas.
    """
    vbc_explicita = to_dec(item.get("vbc_ibscbs"), None)
    if vbc_explicita is None:
        vbc_explicita = to_dec(item.get("base_calculo_ibscbs"), None)
    if vbc_explicita is not None and vbc_explicita > ZERO:
        return r2(vbc_explicita), "vBC_EXPLICITA_IBSCBS"

    valor_bruto = to_dec(item.get("valor_bruto"), ZERO) or ZERO
    desconto = to_dec(item.get("desconto_incondicional"), None)
    if desconto is None:
        desconto = to_dec(item.get("v_desc"), ZERO) or ZERO
    frete = to_dec(item.get("v_frete"), ZERO) or ZERO
    seguro = to_dec(item.get("v_seg"), ZERO) or ZERO
    outras = to_dec(item.get("v_outro"), ZERO) or ZERO

    base = valor_bruto - desconto + frete + seguro + outras
    if base < ZERO:
        base = ZERO

    origem = "VALOR_BRUTO_COM_EXCLUSOES" if any(x != ZERO for x in (desconto, frete, seguro, outras)) else "VALOR_BRUTO"
    return r2(base), origem


def _operacao_sem_tributacao_esperada(item: Dict[str, Any], regra: Optional[Dict[str, Any]]) -> bool:
    cst = str(item.get("cst_ibscbs") or "").strip()
    cclass = str(item.get("c_class_trib") or "").strip()

    if cst in CSTS_SEM_TRIBUTACAO_PADRAO:
        return True
    if cclass and any(cclass.startswith(pref) for pref in CCLASS_SEM_TRIBUTACAO_PREFIXOS):
        return True

    if regra is not None:
        aliq_ibs_uf = to_dec(regra.get("aliq_ibs_uf_esperada"), ZERO) or ZERO
        aliq_ibs_mun = to_dec(regra.get("aliq_ibs_mun_esperada"), ZERO) or ZERO
        aliq_cbs = to_dec(regra.get("aliq_cbs_esperada"), ZERO) or ZERO
        if aliq_ibs_uf == ZERO and aliq_ibs_mun == ZERO and aliq_cbs == ZERO:
            return True

    return False


def validar_coerencia_cst_cclass_aliquota(
    item: Dict[str, Any],
    regra: Optional[Dict[str, Any]],
) -> List[Dict[str, str]]:
    """
    Verifica coerência entre CST, cClassTrib e alíquotas/valores destacados no XML.
    Retorna lista de alertas específicos (não apenas diferença de cálculo).
    """
    alertas: List[Dict[str, str]] = []
    cst = str(item.get("cst_ibscbs") or "").strip()
    cclass = str(item.get("c_class_trib") or "").strip()

    aliq_ibs_uf_xml = to_dec(item.get("aliq_ibs_uf_xml"), ZERO) or ZERO
    aliq_ibs_mun_xml = to_dec(item.get("aliq_ibs_mun_xml"), ZERO) or ZERO
    aliq_cbs_xml = to_dec(item.get("aliq_cbs_xml"), ZERO) or ZERO

    val_ibs_uf_xml = to_dec(item.get("valor_ibs_uf_xml"), ZERO) or ZERO
    val_ibs_mun_xml = to_dec(item.get("valor_ibs_mun_xml"), ZERO) or ZERO
    val_cbs_xml = to_dec(item.get("valor_cbs_xml"), ZERO) or ZERO

    tem_destaque_xml = any(
        x > ZERO for x in (aliq_ibs_uf_xml, aliq_ibs_mun_xml, aliq_cbs_xml, val_ibs_uf_xml, val_ibs_mun_xml, val_cbs_xml)
    )

    sem_trib = _operacao_sem_tributacao_esperada(item, regra)

    if sem_trib and tem_destaque_xml:
        alertas.append(
            {
                "tipo": "COERENCIA_SEM_TRIBUTACAO_COM_DESTAQUE",
                "mensagem": (
                    f"CST '{cst or 'N/I'}' / cClassTrib '{cclass or 'N/I'}' indica operação sem destaque padrão, "
                    f"mas o XML trouxe alíquota/valor (IBS UF {aliq_ibs_uf_xml}%, IBS Mun {aliq_ibs_mun_xml}%, CBS {aliq_cbs_xml}%)."
                ),
            }
        )

    if not sem_trib and not tem_destaque_xml and regra is not None:
        aliq_esp_soma = (
            (to_dec(regra.get("aliq_ibs_uf_esperada"), ZERO) or ZERO)
            + (to_dec(regra.get("aliq_ibs_mun_esperada"), ZERO) or ZERO)
            + (to_dec(regra.get("aliq_cbs_esperada"), ZERO) or ZERO)
        )
        if aliq_esp_soma > ZERO:
            alertas.append(
                {
                    "tipo": "COERENCIA_TRIBUTADO_SEM_DESTAQUE",
                    "mensagem": (
                        f"Operação enquadrada com tributação esperada ({aliq_esp_soma}% total), "
                        f"mas CST '{cst or 'N/I'}' / cClassTrib '{cclass or 'N/I'}' veio sem alíquota/valor no XML."
                    ),
                }
            )

    if cst and not cclass:
        alertas.append(
            {
                "tipo": "COERENCIA_CCLASS_AUSENTE",
                "mensagem": f"Item possui CST IBS/CBS '{cst}', mas o campo cClassTrib não foi informado no XML.",
            }
        )

    return alertas


def _regra_compativel(regra: Dict[str, Any], doc: Dict[str, Any], item: Dict[str, Any]) -> bool:
    cnpj_regra = "".join(ch for ch in str(regra.get("cnpj_emitente") or "") if ch.isdigit())
    cnpj_doc = "".join(ch for ch in str(doc.get("cnpj_emitente") or "") if ch.isdigit())
    if cnpj_regra and cnpj_regra != cnpj_doc:
        return False

    crt_regra = str(regra.get("crt_emitente") or "").strip()
    crt_doc = str(doc.get("crt_emitente") or "").strip()
    if crt_regra and crt_regra != crt_doc:
        return False

    cfop_regra = str(regra.get("cfop") or "").strip()
    cfop_item = str(item.get("cfop") or "").strip()
    if cfop_regra and cfop_regra != cfop_item:
        return False

    ncm_prefixo = "".join(ch for ch in str(regra.get("ncm_prefixo") or "") if ch.isdigit())
    ncm_item = "".join(ch for ch in str(item.get("ncm") or "") if ch.isdigit())
    if ncm_prefixo and not ncm_item.startswith(ncm_prefixo):
        return False

    cst_regra = str(regra.get("cst_ibscbs") or "").strip()
    cst_item = str(item.get("cst_ibscbs") or "").strip()
    if cst_regra and cst_regra != cst_item:
        return False

    cclass_regra = str(regra.get("c_class_trib") or "").strip()
    cclass_item = str(item.get("c_class_trib") or "").strip()
    if cclass_regra and cclass_regra != cclass_item:
        return False

    return True


def _especificidade_regra(regra: Dict[str, Any]) -> int:
    campos = ("cnpj_emitente", "ncm_prefixo", "cfop", "c_class_trib", "cst_ibscbs", "crt_emitente")
    return sum(1 for c in campos if str(regra.get(c) or "").strip())


def selecionar_regra_item(
    regras: List[Dict[str, Any]],
    doc: Dict[str, Any],
    item: Dict[str, Any],
) -> Optional[Dict[str, Any]]:
    ativas = [r for r in regras if r.get("ativa", True) and _regra_compativel(r, doc, item)]
    if not ativas:
        return None
    ativas.sort(
        key=lambda r: (
            int(r.get("prioridade", 100)),
            -_especificidade_regra(r),
            int(r.get("id", 0)),
        )
    )
    return ativas[0]


def apurar_documento_ibscbs_v2(
    doc: Dict[str, Any],
    itens: List[Dict[str, Any]],
    regras: List[Dict[str, Any]],
    tolerancia_arredondamento: Decimal = Decimal("0.02"),
) -> Dict[str, Any]:
    """
    Apura IBS (UF + Mun) e CBS por item usando base própria do tributo,
    valida coerência CST x cClassTrib x alíquota e separa alertas de arredondamento/coerência.
    """
    tot_ibs_uf_xml = ZERO
    tot_ibs_mun_xml = ZERO
    tot_cbs_xml = ZERO

    tot_ibs_uf_esp = ZERO
    tot_ibs_mun_esp = ZERO
    tot_cbs_esp = ZERO

    qtd_divergencia_material = 0
    qtd_arredondamento = 0
    qtd_alertas_coerencia = 0

    itens_auditados: List[Dict[str, Any]] = []
    divergencias_detalhadas: List[Dict[str, Any]] = []
    alertas_coerencia_doc: List[Dict[str, Any]] = []

    for idx, it in enumerate(itens, start=1):
        regra = selecionar_regra_item(regras, doc, it)
        base_calc, origem_base = resolver_base_calculo_item(it)

        aliq_ibs_uf = to_dec(regra.get("aliq_ibs_uf_esperada"), ZERO) if regra else ZERO
        aliq_ibs_mun = to_dec(regra.get("aliq_ibs_mun_esperada"), ZERO) if regra else ZERO
        aliq_cbs = to_dec(regra.get("aliq_cbs_esperada"), ZERO) if regra else ZERO

        ibs_uf_esp = r2((base_calc * (aliq_ibs_uf or ZERO)) / CEM)
        ibs_mun_esp = r2((base_calc * (aliq_ibs_mun or ZERO)) / CEM)
        cbs_esp = r2((base_calc * (aliq_cbs or ZERO)) / CEM)

        ibs_uf_xml = r2(to_dec(it.get("valor_ibs_uf_xml"), ZERO) or ZERO)
        ibs_mun_xml = r2(to_dec(it.get("valor_ibs_mun_xml"), ZERO) or ZERO)
        cbs_xml = r2(to_dec(it.get("valor_cbs_xml"), ZERO) or ZERO)

        tot_ibs_uf_xml += ibs_uf_xml
        tot_ibs_mun_xml += ibs_mun_xml
        tot_cbs_xml += cbs_xml

        tot_ibs_uf_esp += ibs_uf_esp
        tot_ibs_mun_esp += ibs_mun_esp
        tot_cbs_esp += cbs_esp

        mensagens_item: List[str] = []
        status_item = "CONFORME"

        alertas_it = validar_coerencia_cst_cclass_aliquota(it, regra)
        if alertas_it:
            qtd_alertas_coerencia += len(alertas_it)
            status_item = "ALERTA_COERENCIA"
            for al in alertas_it:
                mensagens_item.append(f"[COERÊNCIA] {al['mensagem']}")
                alertas_coerencia_doc.append(
                    {
                        "n_item": str(it.get("n_item", idx)),
                        "ncm": str(it.get("ncm", "")),
                        "cfop": str(it.get("cfop", "")),
                        "cst_ibscbs": str(it.get("cst_ibscbs", "")),
                        "c_class_trib": str(it.get("c_class_trib", "")),
                        "tipo_alerta": al["tipo"],
                        "mensagem": al["mensagem"],
                    }
                )

        comparacoes: List[Tuple[str, Decimal, Decimal]] = [
            ("IBS_UF", ibs_uf_xml, ibs_uf_esp),
            ("IBS_MUN", ibs_mun_xml, ibs_mun_esp),
            ("CBS", cbs_xml, cbs_esp),
        ]

        for tributo, v_xml, v_esp in comparacoes:
            dif = v_xml - v_esp
            abs_dif = abs(dif)
            if abs_dif == ZERO:
                continue
            if abs_dif <= tolerancia_arredondamento:
                qtd_arredondamento += 1
                if status_item == "CONFORME":
                    status_item = "ARREDONDAMENTO"
                mensagens_item.append(
                    f"[ARREDONDAMENTO] {tributo}: XML R$ {v_xml} vs Esp. R$ {v_esp} (dif. R$ {dif})"
                )
            else:
                qtd_divergencia_material += 1
                status_item = "DIVERGENTE"
                msg = (
                    f"[DIVERGÊNCIA] Item {it.get('n_item', idx)} ({tributo}, base {origem_base} R$ {base_calc}): "
                    f"XML R$ {v_xml} vs Esp. R$ {v_esp} (dif. R$ {dif})"
                )
                mensagens_item.append(msg)
                divergencias_detalhadas.append(
                    {
                        "n_item": str(it.get("n_item", idx)),
                        "ncm": str(it.get("ncm", "")),
                        "cfop": str(it.get("cfop", "")),
                        "tributo": tributo,
                        "origem_base": origem_base,
                        "base_calculo": float(base_calc),
                        "valor_xml": float(v_xml),
                        "valor_esperado": float(v_esp),
                        "diferenca": float(dif),
                        "regra": regra.get("nome_regra") if regra else "Sem regra específica",
                    }
                )

        item_atualizado = dict(it)
        item_atualizado.update(
            {
                "base_calculo_utilizada": float(base_calc),
                "origem_base_calculo": origem_base,
                "valor_ibs_uf_esperado": float(ibs_uf_esp),
                "valor_ibs_mun_esperado": float(ibs_mun_esp),
                "valor_cbs_esperado": float(cbs_esp),
                "status_item": status_item,
                "detalhe_divergencia": " | ".join(mensagens_item),
            }
        )
        itens_auditados.append(item_atualizado)

    total_xml = r2(tot_ibs_uf_xml + tot_ibs_mun_xml + tot_cbs_xml)
    total_esp = r2(tot_ibs_uf_esp + tot_ibs_mun_esp + tot_cbs_esp)
    dif_total = r2(total_xml - total_esp)

    if qtd_divergencia_material > 0:
        status_doc = "DIVERGENTE"
        resumo = (
            f"{qtd_divergencia_material} divergência(s) material(is) de IBS/CBS "
            f"(Dif. total: R$ {dif_total})"
        )
    elif qtd_alertas_coerencia > 0:
        status_doc = "ALERTA_COERENCIA"
        resumo = (
            f"{qtd_alertas_coerencia} alerta(s) de coerência CST/cClassTrib/alíquota "
            f"(Dif. valor: R$ {dif_total})"
        )
    elif qtd_arredondamento > 0:
        status_doc = "CONFORME"
        resumo = f"Conforme com {qtd_arredondamento} ajuste(s) de arredondamento dentro da tolerância."
    else:
        status_doc = "CONFORME"
        resumo = "IBS e CBS conferem com a base e regra aplicadas."

    return {
        "valor_ibs_uf_xml": float(r2(tot_ibs_uf_xml)),
        "valor_ibs_mun_xml": float(r2(tot_ibs_mun_xml)),
        "valor_cbs_xml": float(r2(tot_cbs_xml)),
        "valor_ibs_cbs_esperado": float(total_esp),
        "diferenca_ibs_cbs": float(dif_total),
        "status_auditoria": status_doc,
        "qtd_divergencias": qtd_divergencia_material,
        "qtd_alertas_coerencia": qtd_alertas_coerencia,
        "qtd_arredondamento": qtd_arredondamento,
        "resumo_auditoria": resumo,
        "itens": itens_auditados,
        "divergencias": divergencias_detalhadas,
        "alertas_coerencia": alertas_coerencia_doc,
    }


def calcular_taxa_falso_positivo_lote(
    lote_id: Any,
    documentos_lote: List[Dict[str, Any]],
    decisoes_revisao: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Calcula a taxa de falso positivo de um lote com base na revisão humana.

    Esperado em cada item de `decisoes_revisao`:
    - `documento_id`
    - `aprovado_sem_alteracao`: bool (True se o revisor aprovou a nota sem alterar tributos/regras)
    - `motivo_ajuste`: str opcional (ex.: "Regra genérica", "Tolerância base", "Procedente")
    """
    docs_divergentes_ids = {
        d.get("id")
        for d in documentos_lote
        if str(d.get("status_auditoria") or "").upper() == "DIVERGENTE"
    }

    revisoes_div = [
        r for r in decisoes_revisao if r.get("documento_id") in docs_divergentes_ids
    ]

    total_div_lote = len(docs_divergentes_ids)
    total_revisados = len(revisoes_div)
    falsos_positivos = sum(1 for r in revisoes_div if bool(r.get("aprovado_sem_alteracao")))
    divergencias_procedentes = max(0, total_revisados - falsos_positivos)

    taxa_fp_sobre_revisados = (
        round((falsos_positivos / total_revisados) * 100.0, 2) if total_revisados > 0 else 0.0
    )
    taxa_fp_sobre_divergentes_lote = (
        round((falsos_positivos / total_div_lote) * 100.0, 2) if total_div_lote > 0 else 0.0
    )

    if total_revisados == 0:
        recomendacao = "Aguardando revisão humana das notas marcadas como DIVERGENTE."
    elif taxa_fp_sobre_revisados >= 25.0:
        recomendacao = (
            "Taxa elevada de falso positivo: revisar regras amplas, exclusões de base ou tolerância de arredondamento."
        )
    elif taxa_fp_sobre_revisados >= 10.0:
        recomendacao = "Taxa moderada de falso positivo: inspecionar os casos aprovados sem alteração para refinar filtros."
    else:
        recomendacao = "Taxa baixa de falso positivo: motor calibrado para este lote."

    return {
        "lote_id": lote_id,
        "total_documentos_lote": len(documentos_lote),
        "total_divergentes_lote": total_div_lote,
        "total_divergentes_revisados": total_revisados,
        "falsos_positivos": falsos_positivos,
        "divergencias_procedentes": divergencias_procedentes,
        "taxa_falso_positivo_revisados_pct": taxa_fp_sobre_revisados,
        "taxa_falso_positivo_lote_pct": taxa_fp_sobre_divergentes_lote,
        "recomendacao": recomendacao,
    }
