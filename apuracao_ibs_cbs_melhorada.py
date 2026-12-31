from decimal import Decimal, ROUND_HALF_UP
import re
from typing import Any, Dict, List, Optional, Tuple

ZERO = Decimal("0.00")
CENT = Decimal("0.01")
CEM = Decimal("100")


def _digitos(val: Any) -> str:
    return re.sub(r"\D+", "", str(val or ""))


def to_dec(valor: Any, padrao: Decimal = ZERO) -> Decimal:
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


def _regra_compativel(regra: Dict[str, Any], doc: Dict[str, Any], item: Dict[str, Any]) -> bool:
    cnpj_regra = _digitos(regra.get("cnpj_emitente"))
    cnpj_doc = _digitos(doc.get("cnpj_emitente"))
    if cnpj_regra and cnpj_regra != cnpj_doc:
        return False

    crt_regra = str(regra.get("crt_emitente") or "").strip()
    crt_doc = str(doc.get("crt_emitente") or "").strip()
    if crt_regra and crt_regra != crt_doc:
        return False

    cfop_regra = _digitos(regra.get("cfop"))
    cfop_item = _digitos(item.get("cfop"))
    if cfop_regra and cfop_regra != cfop_item:
        return False

    ncm_prefixo = _digitos(regra.get("ncm_prefixo"))
    ncm_item = _digitos(item.get("ncm"))
    if ncm_prefixo and not ncm_item.startswith(ncm_prefixo):
        return False

    cst_regra = _digitos(regra.get("cst_ibscbs"))
    cst_item = _digitos(item.get("cst_ibscbs"))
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


def apurar_documento_ibscbs(
    doc: Dict[str, Any],
    itens: List[Dict[str, Any]],
    regras: List[Dict[str, Any]],
    tolerancia_arredondamento: Decimal = Decimal("0.02"),
) -> Dict[str, Any]:
    """Apura IBS (UF + Mun) e CBS por item e consolida o documento."""
    itens_lista = list(itens or [])
    total_ibs_uf_xml = ZERO
    total_ibs_mun_xml = ZERO
    total_cbs_xml = ZERO

    total_ibs_uf_esp = ZERO
    total_ibs_mun_esp = ZERO
    total_cbs_esp = ZERO

    itens_auditados: List[Dict[str, Any]] = []
    divergencias_detalhadas: List[Dict[str, Any]] = []
    qtd_arredondamento = 0
    qtd_divergencia_material = 0
    qtd_sem_regra = 0

    for idx, it in enumerate(itens_lista, start=1):
        regra = selecionar_regra_item(regras, doc, it)
        if regra is None:
            qtd_sem_regra += 1
        base = to_dec(it.get("base_calculo"), to_dec(it.get("valor_bruto"), ZERO))
        if base < ZERO:
            base = ZERO

        aliq_ibs_uf = to_dec(regra.get("aliq_ibs_uf_esperada"), ZERO) if regra else ZERO
        aliq_ibs_mun = to_dec(regra.get("aliq_ibs_mun_esperada"), ZERO) if regra else ZERO
        aliq_cbs = to_dec(regra.get("aliq_cbs_esperada"), ZERO) if regra else ZERO

        ibs_uf_esp = r2((base * aliq_ibs_uf) / CEM)
        ibs_mun_esp = r2((base * aliq_ibs_mun) / CEM)
        cbs_esp = r2((base * aliq_cbs) / CEM)

        ibs_uf_xml = r2(to_dec(it.get("valor_ibs_uf_xml"), ZERO))
        ibs_mun_xml = r2(to_dec(it.get("valor_ibs_mun_xml"), ZERO))
        cbs_xml = r2(to_dec(it.get("valor_cbs_xml"), ZERO))

        total_ibs_uf_xml += ibs_uf_xml
        total_ibs_mun_xml += ibs_mun_xml
        total_cbs_xml += cbs_xml

        total_ibs_uf_esp += ibs_uf_esp
        total_ibs_mun_esp += ibs_mun_esp
        total_cbs_esp += cbs_esp

        comparacoes: List[Tuple[str, Decimal, Decimal]] = [
            ("IBS_UF", ibs_uf_xml, ibs_uf_esp),
            ("IBS_MUN", ibs_mun_xml, ibs_mun_esp),
            ("CBS", cbs_xml, cbs_esp),
        ]

        erros_item: List[str] = []
        status_item = "CONFORME"

        for tributo, v_xml, v_esp in comparacoes:
            dif = v_xml - v_esp
            abs_dif = abs(dif)
            if abs_dif == ZERO:
                continue
            if abs_dif <= tolerancia_arredondamento:
                qtd_arredondamento += 1
                if status_item != "DIVERGENTE":
                    status_item = "ARREDONDAMENTO"
                erros_item.append(
                    f"{tributo}: XML R$ {v_xml} vs Esperado R$ {v_esp} (dif. R$ {dif} dentro da tolerância)"
                )
            else:
                qtd_divergencia_material += 1
                status_item = "DIVERGENTE"
                msg = (
                    f"Item {it.get('n_item', idx)} ({tributo}): XML R$ {v_xml} "
                    f"vs Esperado R$ {v_esp} (dif. R$ {dif})"
                )
                erros_item.append(msg)
                divergencias_detalhadas.append(
                    {
                        "n_item": str(it.get("n_item", idx)),
                        "ncm": str(it.get("ncm", "")),
                        "cfop": str(it.get("cfop", "")),
                        "tributo": tributo,
                        "valor_xml": float(v_xml),
                        "valor_esperado": float(v_esp),
                        "diferenca": float(dif),
                        "regra": regra.get("nome_regra") if regra else "Sem regra específica",
                    }
                )

        item_copy = dict(it)
        item_copy.update(
            {
                "valor_ibs_uf_esperado": float(ibs_uf_esp),
                "valor_ibs_mun_esperado": float(ibs_mun_esp),
                "valor_cbs_esperado": float(cbs_esp),
                "status_item": status_item,
                "regra_aplicada": regra.get("nome_regra") if regra else "",
                "detalhe_divergencia": " | ".join(erros_item),
            }
        )
        itens_auditados.append(item_copy)

    total_xml = r2(total_ibs_uf_xml + total_ibs_mun_xml + total_cbs_xml)
    total_esp = r2(total_ibs_uf_esp + total_ibs_mun_esp + total_cbs_esp)
    dif_total = r2(total_xml - total_esp)

    if qtd_divergencia_material > 0:
        status_doc = "DIVERGENTE"
        resumo = (
            f"{qtd_divergencia_material} divergência(s) material(is) de IBS/CBS "
            f"(Dif. total: R$ {dif_total})"
        )
    elif qtd_arredondamento > 0:
        status_doc = "CONFORME"
        resumo = f"Conforme com {qtd_arredondamento} ajuste(s) de arredondamento dentro da tolerância."
    elif qtd_sem_regra > 0 and total_xml > ZERO:
        status_doc = "SEM_REGRA"
        resumo = f"XML com IBS/CBS sem regra compatível em {qtd_sem_regra} item(ns)."
    else:
        status_doc = "CONFORME"
        resumo = "IBS e CBS conferem com a regra aplicada."

    return {
        "valor_ibs_uf_xml": float(r2(total_ibs_uf_xml)),
        "valor_ibs_mun_xml": float(r2(total_ibs_mun_xml)),
        "valor_cbs_xml": float(r2(total_cbs_xml)),
        "valor_ibs_cbs_esperado": float(total_esp),
        "diferenca_ibs_cbs": float(dif_total),
        "status_auditoria": status_doc,
        "qtd_divergencias": qtd_divergencia_material,
        "qtd_arredondamento": qtd_arredondamento,
        "qtd_sem_regra": qtd_sem_regra,
        "resumo_auditoria": resumo,
        "itens": itens_auditados,
        "divergencias": divergencias_detalhadas,
    }