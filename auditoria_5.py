from datetime import datetime, timezone
from decimal import Decimal, ROUND_HALF_UP
import hashlib
import io
import re
import zipfile
from typing import Any, Callable, Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET

import pandas as pd

TOLERANCIA_DECIMAL = Decimal("0.02")
LIMITE_ARREDONDAMENTO = Decimal("0.05")
ZERO = Decimal("0.00")
CEM = Decimal("100")


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def somente_digitos(s: Any) -> str:
    return re.sub(r"\D", "", str(s or ""))


def formatar_cnpj_cpf(doc: Any) -> str:
    d = somente_digitos(doc)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return str(doc or "").strip()


def to_decimal(val: Any, default: Decimal = Decimal("0")) -> Decimal:
    if val is None:
        return default
    if isinstance(val, Decimal):
        return val if val.is_finite() else default
    if isinstance(val, (int, float)):
        try:
            d = Decimal(str(val))
            return d if d.is_finite() else default
        except Exception:
            return default
    s = str(val).strip()
    if not s:
        return default
    s = s.replace("R$", "").replace(" ", "")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        d = Decimal(s)
        return d if d.is_finite() else default
    except Exception:
        return default


def q2(val: Any) -> Decimal:
    if val is None:
        return ZERO
    d = val if isinstance(val, Decimal) else to_decimal(val, ZERO)
    if not d.is_finite():
        return ZERO
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def fmt_brl(val: Any) -> str:
    d = q2(to_decimal(val, ZERO))
    sinal = "-" if d < 0 else ""
    abs_d = abs(d)
    inteiro, frac = f"{abs_d:.2f}".split(".")
    inteiro_fmt = re.sub(r"\B(?=(\d{3})+(?!\d))", ".", inteiro)
    return f"{sinal}R$ {inteiro_fmt},{frac}"


def parse_dh_emi(dh_str: str) -> Tuple[Optional[datetime], str]:
    raw = (dh_str or "").strip()
    if not raw:
        return None, ""
    try:
        dt = datetime.fromisoformat(raw)
        if dt.tzinfo is not None:
            dt = dt.astimezone(timezone.utc).replace(tzinfo=None)
        return dt, dt.strftime("%Y-%m")
    except Exception:
        pass
    m = re.match(r"^(\d{4}-\d{2}-\d{2})", raw)
    if m:
        try:
            dt = datetime.fromisoformat(m.group(1) + "T00:00:00")
            return dt, dt.strftime("%Y-%m")
        except Exception:
            return None, m.group(1)[:7]
    return None, ""


def _local_name(tag: str) -> str:
    return tag.split("}", 1)[1] if "}" in tag else tag


def _find_child(elem: Optional[ET.Element], local_tag: str) -> Optional[ET.Element]:
    if elem is None:
        return None
    for ch in elem:
        if _local_name(ch.tag) == local_tag:
            return ch
    return None


def _find_children(elem: Optional[ET.Element], local_tag: str) -> List[ET.Element]:
    if elem is None:
        return []
    return [ch for ch in elem if _local_name(ch.tag) == local_tag]


def _find_descendant(elem: Optional[ET.Element], local_tag: str) -> Optional[ET.Element]:
    if elem is None:
        return None
    if _local_name(elem.tag) == local_tag:
        return elem
    for ch in elem:
        found = _find_descendant(ch, local_tag)
        if found is not None:
            return found
    return None


def _text_of(elem: Optional[ET.Element], local_tag: str) -> str:
    found = _find_child(elem, local_tag)
    return found.text.strip() if found is not None and found.text else ""


def _decimal_of(elem: Optional[ET.Element], local_tag: str) -> Optional[Decimal]:
    found = _find_child(elem, local_tag)
    if found is None or found.text is None or found.text.strip() == "":
        return None
    return to_decimal(found.text.strip(), ZERO)


def _es_regra_generica_padrao(regra: Any) -> bool:
    return not (
        somente_digitos(getattr(regra, "cnpj_emitente", ""))
        or somente_digitos(getattr(regra, "crt_emitente", ""))
        or somente_digitos(getattr(regra, "cfop", ""))
        or somente_digitos(getattr(regra, "ncm_prefixo", ""))
    )


def selecionar_regra(
    regras: List[Any],
    crt_emit: str,
    cfop: str,
    ncm: str,
    cnpj_emit: str = "",
) -> Optional[Any]:
    ativas = [r for r in (regras or []) if getattr(r, "ativa", False)]
    ativas.sort(key=lambda r: (getattr(r, "prioridade", 100) or 100, getattr(r, "id", 0) or 0))
    regra_generica_fallback: Optional[Any] = None

    for r in ativas:
        r_cnpj = somente_digitos(getattr(r, "cnpj_emitente", ""))
        r_crt = somente_digitos(getattr(r, "crt_emitente", ""))
        r_cfop = somente_digitos(getattr(r, "cfop", ""))
        r_ncm = somente_digitos(getattr(r, "ncm_prefixo", ""))

        if r_cnpj and r_cnpj != somente_digitos(cnpj_emit):
            continue
        if r_crt and r_crt != somente_digitos(crt_emit):
            continue
        if r_cfop and r_cfop != somente_digitos(cfop):
            continue
        if r_ncm and not somente_digitos(ncm).startswith(r_ncm):
            continue

        if _es_regra_generica_padrao(r):
            if regra_generica_fallback is None:
                regra_generica_fallback = r
        else:
            return r

    return regra_generica_fallback


def explicar_diferencas_documento(
    doc: Any,
    itens_doc: List[Any],
    regras: Optional[List[Any]] = None,
) -> List[Dict[str, str]]:
    explicacoes: List[Dict[str, str]] = []
    regras_ativas = regras or []

    for it in itens_doc:
        regra = selecionar_regra(
            regras_ativas,
            getattr(doc, "crt_emitente", "") or "",
            getattr(it, "cfop", "") or "",
            getattr(it, "ncm", "") or "",
            getattr(doc, "cnpj_emitente", "") or "",
        )
        nome_regra = getattr(regra, "nome_regra", None) if regra else "Sem regra específica aplicável (alíquota esperada 0,00%)"
        v_bruto = q2(to_decimal(getattr(it, "valor_bruto", ZERO), ZERO))
        v_base = q2(to_decimal(getattr(it, "base_calculo_esperada", v_bruto), v_bruto))
        item_rotulo = (
            f"Item {getattr(it, 'n_item', '1')} "
            f"(Cód. {getattr(it, 'codigo_produto', '') or '--'} | "
            f"NCM {getattr(it, 'ncm', '') or '--'} | "
            f"CFOP {getattr(it, 'cfop', '') or '--'})"
        )

        cheques_tributo = [
            (
                "IBS_UF",
                q2(to_decimal(getattr(it, "valor_ibs_uf_xml", ZERO), ZERO)),
                q2(to_decimal(getattr(it, "valor_ibs_uf_esperado", ZERO), ZERO)),
                to_decimal(getattr(regra, "aliq_ibs_uf_esperada", 0) if regra else 0, ZERO),
                "<det><imposto>...<gIBSUF><vIBSUF> / <pIBSUF>",
            ),
            (
                "IBS_Mun",
                q2(to_decimal(getattr(it, "valor_ibs_mun_xml", ZERO), ZERO)),
                q2(to_decimal(getattr(it, "valor_ibs_mun_esperado", ZERO), ZERO)),
                to_decimal(getattr(regra, "aliq_ibs_mun_esperada", 0) if regra else 0, ZERO),
                "<det><imposto>...<gIBSMun><vIBSMun>",
            ),
            (
                "CBS",
                q2(to_decimal(getattr(it, "valor_cbs_xml", ZERO), ZERO)),
                q2(to_decimal(getattr(it, "valor_cbs_esperado", ZERO), ZERO)),
                to_decimal(getattr(regra, "aliq_cbs_esperada", 0) if regra else 0, ZERO),
                "<det><imposto>...<gCBS><vCBS> / <pCBS>",
            ),
            (
                "PIS",
                q2(to_decimal(getattr(it, "valor_pis_xml", ZERO), ZERO)),
                q2(to_decimal(getattr(it, "valor_pis_esperado", ZERO), ZERO)),
                to_decimal(getattr(regra, "aliq_pis_esperada", 0) if regra else 0, ZERO),
                "<det><imposto><PIS>...<vPIS> / <pPIS> / <CST>",
            ),
            (
                "COFINS",
                q2(to_decimal(getattr(it, "valor_cofins_xml", ZERO), ZERO)),
                q2(to_decimal(getattr(it, "valor_cofins_esperado", ZERO), ZERO)),
                to_decimal(getattr(regra, "aliq_cofins_esperada", 0) if regra else 0, ZERO),
                "<det><imposto><COFINS>...<vCOFINS> / <pCOFINS> / <CST>",
            ),
        ]

        for trib, v_xml, v_esp, aliq_reg, tag_xml in cheques_tributo:
            dif = q2(v_xml - v_esp)
            abs_dif = abs(dif)
            if abs_dif > TOLERANCIA_DECIMAL or (v_esp == ZERO and v_xml > ZERO):
                base_calc = v_base if v_base > ZERO else v_bruto

                if v_esp == ZERO and v_xml > ZERO:
                    categoria_classe = "Destaque Indevido"
                    badge_css = "badge-material"
                    porque = (
                        f"A referência '{nome_regra}' espera R$ 0,00 para {trib} neste item, "
                        f"mas o XML destacou {fmt_brl(v_xml)} (possível tributação indevida ou regra diferente da aplicada no emissor)."
                    )
                elif v_xml == ZERO and v_esp > ZERO:
                    categoria_classe = "Imposto Não Destacado"
                    badge_css = "badge-sem-destaque"
                    porque = (
                        f"Imposto não destacado no XML (R$ 0,00), enquanto '{nome_regra}' espera {fmt_brl(v_esp)} "
                        f"({aliq_reg:.2f}% sobre {fmt_brl(base_calc)}) — verificar CST, isenção/suspensão ou falta de destaque no item."
                    )
                elif abs_dif <= LIMITE_ARREDONDAMENTO:
                    categoria_classe = "Arredondamento (Centavos)"
                    badge_css = "badge-arred"
                    direcao = "abaixo" if dif < ZERO else "acima"
                    porque = (
                        f"Diferença de {fmt_brl(abs_dif)} ({direcao} do esperado) compatível com arredondamento decimal na emissão do XML "
                        f"frente ao cálculo exato de {aliq_reg:.2f}% sobre {fmt_brl(base_calc)}."
                    )
                else:
                    categoria_classe = "Divergência Material"
                    badge_css = "badge-material"
                    if dif < ZERO:
                        porque = (
                            f"O valor destacado no XML ({fmt_brl(v_xml)}) ficou {fmt_brl(abs_dif)} ABAIXO do esperado ({fmt_brl(v_esp)}). "
                            f"Indica alíquota efetiva menor que {aliq_reg:.2f}% no XML, base de cálculo menor que {fmt_brl(base_calc)} "
                            f"ou enquadramento divergente de '{nome_regra}'."
                        )
                    else:
                        porque = (
                            f"O valor destacado no XML ({fmt_brl(v_xml)}) ficou {fmt_brl(dif)} ACIMA do esperado ({fmt_brl(v_esp)}). "
                            f"Indica alíquota efetiva maior que {aliq_reg:.2f}% no XML, base de cálculo maior que {fmt_brl(base_calc)} "
                            f"ou enquadramento divergente de '{nome_regra}'."
                        )

                explicacoes.append(
                    {
                        "item": item_rotulo,
                        "tributo": trib,
                        "categoria_classe": categoria_classe,
                        "badge_css": badge_css,
                        "xml": fmt_brl(v_xml),
                        "esperado": fmt_brl(v_esp),
                        "diferenca": fmt_brl(dif),
                        "formula": f"{fmt_brl(base_calc)} × {aliq_reg:.2f}% = {fmt_brl(v_esp)} ({nome_regra})",
                        "onde": f"{tag_xml} e <det><prod><vProd> ({fmt_brl(v_bruto)})",
                        "porque": porque,
                    }
                )

    if not explicacoes and getattr(doc, "status_auditoria", "") == "DIVERGENTE":
        v_xml_tot = (
            to_decimal(getattr(doc, "valor_ibs_uf", ZERO), ZERO)
            + to_decimal(getattr(doc, "valor_ibs_mun", ZERO), ZERO)
            + to_decimal(getattr(doc, "valor_cbs", ZERO), ZERO)
        )
        explicacoes.append(
            {
                "item": f"NF {getattr(doc, 'numero_nf', '') or getattr(doc, 'id', '')}",
                "tributo": "Documento / Totais",
                "categoria_classe": "Divergência Material",
                "badge_css": "badge-material",
                "xml": fmt_brl(v_xml_tot),
                "esperado": fmt_brl(getattr(doc, "valor_ibs_cbs_esperado", ZERO)),
                "diferenca": fmt_brl(getattr(doc, "diferenca_ibs_cbs", ZERO)),
                "formula": "Soma dos itens vs. Totais da NF-e",
                "onde": "<total><IBSCBSTot> / <ICMSTot> vs. <det>",
                "porque": getattr(doc, "resumo_auditoria", "") or "Divergência identificada nos totais do documento.",
            }
        )

    return explicacoes


def parsear_xml_nfe(xml_bytes: bytes, regras: List[Any]) -> Optional[Dict[str, Any]]:
    try:
        texto_xml = xml_bytes.decode("utf-8-sig", errors="replace").strip()
        if not texto_xml:
            return None
        root = ET.fromstring(texto_xml.encode("utf-8"))
    except Exception:
        return None

    inf_nfe = _find_descendant(root, "infNFe")
    if inf_nfe is None:
        return None

    chave = somente_digitos(inf_nfe.attrib.get("Id", "")) or hashlib.sha256(xml_bytes).hexdigest()[:44]
    ide = _find_child(inf_nfe, "ide")
    emit = _find_child(inf_nfe, "emit")
    dest = _find_child(inf_nfe, "dest")
    total = _find_child(inf_nfe, "total")
    icms_tot = _find_child(total, "ICMSTot")
    ibscbs_tot = _find_descendant(total, "IBSCBSTot") or _find_descendant(total, "gIBSCBSTot")

    dt_emi, comp = parse_dh_emi(_text_of(ide, "dhEmi") or _text_of(ide, "dEmi"))
    cnpj_emit = somente_digitos(_text_of(emit, "CNPJ")) or somente_digitos(_text_of(emit, "CPF"))
    cnpj_dest = somente_digitos(_text_of(dest, "CNPJ")) or somente_digitos(_text_of(dest, "CPF"))
    nome_emit = _text_of(emit, "xNome")
    uf_emit = _text_of(_find_child(emit, "enderEmit"), "UF")
    crt_emit = _text_of(emit, "CRT")
    uf_dest = _text_of(_find_child(dest, "enderDest"), "UF")

    v_prod_tot = _decimal_of(icms_tot, "vProd") or ZERO
    v_pis_tot = _decimal_of(icms_tot, "vPIS") or ZERO
    v_cofins_tot = _decimal_of(icms_tot, "vCOFINS") or ZERO
    v_nf_tot = _decimal_of(icms_tot, "vNF") or ZERO

    v_ibs_uf_doc = _decimal_of(_find_descendant(ibscbs_tot, "gIBSUF"), "vIBSUF") or ZERO
    v_ibs_mun_doc = _decimal_of(_find_descendant(ibscbs_tot, "gIBSMun"), "vIBSMun") or ZERO
    v_cbs_doc = _decimal_of(_find_descendant(ibscbs_tot, "gCBS"), "vCBS") or ZERO

    itens_out: List[Dict[str, Any]] = []
    divergencias_doc: List[str] = []
    ibs_cbs_esp_doc = ZERO

    for idx, det in enumerate(_find_children(inf_nfe, "det"), start=1):
        n_item = det.attrib.get("nItem") or str(idx)
        prod = _find_child(det, "prod")
        imposto = _find_child(det, "imposto")

        c_prod = _text_of(prod, "cProd")
        x_prod = _text_of(prod, "xProd")
        ncm = somente_digitos(_text_of(prod, "NCM"))
        cfop = somente_digitos(_text_of(prod, "CFOP"))
        v_bruto = _decimal_of(prod, "vProd") or ZERO

        pis_elem = _find_child(imposto, "PIS")
        pis_sub = next((ch for ch in pis_elem), None) if pis_elem is not None else None
        cst_pis = _text_of(pis_sub, "CST")
        aliq_pis_x = _decimal_of(pis_sub, "pPIS") or ZERO
        v_pis_x = _decimal_of(pis_sub, "vPIS") or ZERO

        cofins_elem = _find_child(imposto, "COFINS")
        cofins_sub = next((ch for ch in cofins_elem), None) if cofins_elem is not None else None
        cst_cofins = _text_of(cofins_sub, "CST")
        aliq_cofins_x = _decimal_of(cofins_sub, "pCOFINS") or ZERO
        v_cofins_x = _decimal_of(cofins_sub, "vCOFINS") or ZERO

        ibscbs_elem = _find_descendant(imposto, "IBSCBS") or _find_descendant(imposto, "gIBSCBS")
        cst_ibs = _text_of(ibscbs_elem, "CST")
        c_class = _text_of(ibscbs_elem, "cClassTrib")
        aliq_ibs_uf_x = _decimal_of(_find_descendant(ibscbs_elem, "gIBSUF"), "pIBSUF") or ZERO
        v_ibs_uf_x = _decimal_of(_find_descendant(ibscbs_elem, "gIBSUF"), "vIBSUF") or ZERO
        v_ibs_mun_x = _decimal_of(_find_descendant(ibscbs_elem, "gIBSMun"), "vIBSMun") or ZERO
        aliq_cbs_x = _decimal_of(_find_descendant(ibscbs_elem, "gCBS"), "pCBS") or ZERO
        v_cbs_x = _decimal_of(_find_descendant(ibscbs_elem, "gCBS"), "vCBS") or ZERO

        regra = selecionar_regra(regras, crt_emit, cfop, ncm, cnpj_emit)
        a_ibs_uf_e = to_decimal(getattr(regra, "aliq_ibs_uf_esperada", 0) if regra else 0, ZERO)
        a_ibs_mun_e = to_decimal(getattr(regra, "aliq_ibs_mun_esperada", 0) if regra else 0, ZERO)
        a_cbs_e = to_decimal(getattr(regra, "aliq_cbs_esperada", 0) if regra else 0, ZERO)
        a_pis_e = to_decimal(getattr(regra, "aliq_pis_esperada", 0) if regra else 0, ZERO)
        a_cof_e = to_decimal(getattr(regra, "aliq_cofins_esperada", 0) if regra else 0, ZERO)

        v_ibs_uf_e = q2((v_bruto * a_ibs_uf_e) / CEM) if a_ibs_uf_e > ZERO else ZERO
        v_ibs_mun_e = q2((v_bruto * a_ibs_mun_e) / CEM) if a_ibs_mun_e > ZERO else ZERO
        v_cbs_e = q2((v_bruto * a_cbs_e) / CEM) if a_cbs_e > ZERO else ZERO
        v_pis_e = q2((v_bruto * a_pis_e) / CEM) if a_pis_e > ZERO else ZERO
        v_cof_e = q2((v_bruto * a_cof_e) / CEM) if a_cof_e > ZERO else ZERO

        ibs_cbs_esp_doc = q2(ibs_cbs_esp_doc + v_ibs_uf_e + v_ibs_mun_e + v_cbs_e)

        motivos_it: List[str] = []
        if abs(q2(v_pis_x - v_pis_e)) > TOLERANCIA_DECIMAL or (v_pis_e == ZERO and v_pis_x > ZERO):
            motivos_it.append(f"PIS divergente: XML {fmt_brl(v_pis_x)} vs Esp. {fmt_brl(v_pis_e)}")
        if abs(q2(v_cofins_x - v_cof_e)) > TOLERANCIA_DECIMAL or (v_cof_e == ZERO and v_cofins_x > ZERO):
            motivos_it.append(f"COFINS divergente: XML {fmt_brl(v_cofins_x)} vs Esp. {fmt_brl(v_cof_e)}")
        if abs(q2(v_ibs_uf_x - v_ibs_uf_e)) > TOLERANCIA_DECIMAL or (v_ibs_uf_e == ZERO and v_ibs_uf_x > ZERO):
            motivos_it.append(f"IBS_UF divergente: XML {fmt_brl(v_ibs_uf_x)} vs Esp. {fmt_brl(v_ibs_uf_e)}")
        if abs(q2(v_ibs_mun_x - v_ibs_mun_e)) > TOLERANCIA_DECIMAL or (v_ibs_mun_e == ZERO and v_ibs_mun_x > ZERO):
            motivos_it.append(f"IBS_Mun divergente: XML {fmt_brl(v_ibs_mun_x)} vs Esp. {fmt_brl(v_ibs_mun_e)}")
        if abs(q2(v_cbs_x - v_cbs_e)) > TOLERANCIA_DECIMAL or (v_cbs_e == ZERO and v_cbs_x > ZERO):
            motivos_it.append(f"CBS divergente: XML {fmt_brl(v_cbs_x)} vs Esp. {fmt_brl(v_cbs_e)}")

        status_it = "DIVERGENTE" if motivos_it else "CONFORME"
        detalhe_it = f"Item {n_item} ({c_prod or ncm}): " + " | ".join(motivos_it) if motivos_it else ""
        if detalhe_it:
            divergencias_doc.append(detalhe_it)

        itens_out.append(
            {
                "n_item": n_item,
                "codigo_produto": c_prod,
                "descricao": x_prod,
                "ncm": ncm,
                "cfop": cfop,
                "valor_bruto": float(q2(v_bruto)),
                "base_calculo_esperada": float(q2(v_bruto)),
                "cst_pis": cst_pis,
                "aliq_pis_xml": float(q2(aliq_pis_x)),
                "valor_pis_xml": float(q2(v_pis_x)),
                "valor_pis_esperado": float(v_pis_e),
                "cst_cofins": cst_cofins,
                "aliq_cofins_xml": float(q2(aliq_cofins_x)),
                "valor_cofins_xml": float(q2(v_cofins_x)),
                "valor_cofins_esperado": float(v_cof_e),
                "cst_ibscbs": cst_ibs,
                "c_class_trib": c_class,
                "aliq_ibs_uf_xml": float(q2(aliq_ibs_uf_x)),
                "valor_ibs_uf_xml": float(q2(v_ibs_uf_x)),
                "valor_ibs_uf_esperado": float(v_ibs_uf_e),
                "valor_ibs_mun_xml": float(q2(v_ibs_mun_x)),
                "valor_ibs_mun_esperado": float(v_ibs_mun_e),
                "aliq_cbs_xml": float(q2(aliq_cbs_x)),
                "valor_cbs_xml": float(q2(v_cbs_x)),
                "valor_cbs_esperado": float(v_cbs_e),
                "status_item": status_it,
                "detalhe_divergencia": detalhe_it,
            }
        )

    ibs_cbs_xml_doc = q2(v_ibs_uf_doc + v_ibs_mun_doc + v_cbs_doc)
    if ibs_cbs_xml_doc == ZERO and itens_out:
        ibs_cbs_xml_doc = q2(
            sum(
                to_decimal(it["valor_ibs_uf_xml"], ZERO)
                + to_decimal(it["valor_ibs_mun_xml"], ZERO)
                + to_decimal(it["valor_cbs_xml"], ZERO)
                for it in itens_out
            )
        )

    status_doc = "DIVERGENTE" if divergencias_doc else "CONFORME"
    resumo_doc = " | ".join(divergencias_doc[:5]) if divergencias_doc else "Sem divergências na regra ativa."

    return {
        "chave_acesso": chave,
        "numero_nf": _text_of(ide, "nNF"),
        "serie_nf": _text_of(ide, "serie"),
        "data_emissao": dt_emi,
        "competencia": comp,
        "cnpj_emitente": cnpj_emit,
        "cnpj_destinatario": cnpj_dest,
        "nome_emitente": nome_emit,
        "uf_emitente": uf_emit,
        "crt_emitente": crt_emit,
        "uf_destinatario": uf_dest,
        "valor_produtos": float(q2(v_prod_tot)),
        "valor_pis": float(q2(v_pis_tot)),
        "valor_cofins": float(q2(v_cofins_tot)),
        "valor_ibs_uf": float(q2(v_ibs_uf_doc)),
        "valor_ibs_mun": float(q2(v_ibs_mun_doc)),
        "valor_cbs": float(q2(v_cbs_doc)),
        "valor_total_nf": float(q2(v_nf_tot)),
        "valor_ibs_cbs_esperado": float(ibs_cbs_esp_doc),
        "diferenca_ibs_cbs": float(q2(ibs_cbs_xml_doc - ibs_cbs_esp_doc)),
        "status_auditoria": status_doc,
        "qtd_divergencias": len(divergencias_doc),
        "resumo_auditoria": resumo_doc,
        "xml_raw": texto_xml,
        "itens": itens_out,
    }


def parsear_sped_efd_contribuicoes(txt_bytes: bytes) -> Dict[str, Any]:
    texto = txt_bytes.decode("latin-1", errors="replace")
    cnpj_0000 = ""
    nome_0000 = ""
    comp_0000 = ""
    cred_pis_m200 = ZERO
    cred_cofins_m200 = ZERO
    qtd_c100 = 0
    valor_c100 = ZERO

    for linha in texto.splitlines():
        partes = linha.split("|")
        if len(partes) < 3:
            continue
        reg = partes[1].strip()
        if reg == "0000":
            dt_ini = somente_digitos(partes[5] if len(partes) > 5 else "")
            if len(dt_ini) == 8:
                comp_0000 = f"{dt_ini[4:8]}-{dt_ini[2:4]}"
            nome_0000 = (partes[6] if len(partes) > 6 else "").strip()
            cnpj_0000 = somente_digitos(partes[7] if len(partes) > 7 else "")
        elif reg == "C100":
            qtd_c100 += 1
            valor_c100 = q2(valor_c100 + to_decimal(partes[12] if len(partes) > 12 else 0, ZERO))
        elif reg == "M200":
            cred_pis_m200 = q2(
                cred_pis_m200
                + to_decimal(partes[12] if len(partes) > 12 else (partes[2] if len(partes) > 2 else 0), ZERO)
            )
        elif reg == "M600":
            cred_cofins_m200 = q2(
                cred_cofins_m200
                + to_decimal(partes[12] if len(partes) > 12 else (partes[2] if len(partes) > 2 else 0), ZERO)
            )

    return {
        "cnpj": cnpj_0000,
        "nome_empresa": nome_0000,
        "competencia": comp_0000,
        "credito_pis_sped": float(cred_pis_m200),
        "credito_cofins_sped": float(cred_cofins_m200),
        "qtd_c100": qtd_c100,
        "valor_c100": float(valor_c100),
    }


def extrair_xmls_upload(uploaded_files: List[Any]) -> List[Tuple[str, bytes]]:
    extraidos: List[Tuple[str, bytes]] = []

    def _ler_zip(nome_z: str, zbytes: bytes) -> None:
        try:
            with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    fname = info.filename
                    data = zf.read(info)
                    if fname.lower().endswith(".xml"):
                        extraidos.append((f"{nome_z}::{fname}", data))
                    elif fname.lower().endswith(".zip"):
                        _ler_zip(f"{nome_z}::{fname}", data)
        except zipfile.BadZipFile:
            pass

    for up in uploaded_files or []:
        nome = getattr(up, "name", "arquivo")
        dados = up.getvalue()
        if nome.lower().endswith(".xml"):
            extraidos.append((nome, dados))
        elif nome.lower().endswith(".zip"):
            _ler_zip(nome, dados)
    return extraidos


def persistir_lote_e_documentos(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    usuario_id: int,
    nome_lote: str,
    docs_parseados: List[Dict[str, Any]],
    doc_cliente_contexto: str = "",
) -> Dict[str, Any]:
    doc_ctx = somente_digitos(doc_cliente_contexto)
    docs_validos: List[Dict[str, Any]] = []
    ignorados_contexto = 0

    for d in docs_parseados or []:
        emit_doc = somente_digitos(d.get("cnpj_emitente"))
        dest_doc = somente_digitos(d.get("cnpj_destinatario"))
        # Em contexto restrito de cliente (portal do cliente), aceita documentos onde o cliente é emitente ou destinatário.
        # Em contexto de escritório (doc_ctx vazio), aceita documentos de múltiplos clientes cadastrados/emitentes.
        if doc_ctx and doc_ctx not in {emit_doc, dest_doc}:
            ignorados_contexto += 1
            continue
        docs_validos.append(d)

    db = session_factory()
    try:
        comps_doc = sorted({d["competencia"] for d in docs_validos if d.get("competencia")})
        lote = lote_model(
            escritorio_id=escritorio_id,
            usuario_id=usuario_id,
            nome_arquivo=nome_lote[:255],
            hash_lote=hashlib.sha256(
                f"{escritorio_id}:{usuario_id}:{nome_lote}:{doc_ctx}:{len(docs_validos)}:{_utcnow().isoformat()}".encode("utf-8")
            ).hexdigest(),
            competencia_alvo=comps_doc[0] if len(comps_doc) == 1 else None,
            total_arquivos_xml=len(docs_validos),
            total_documentos=len(docs_validos),
            total_itens=sum(len(d.get("itens", [])) for d in docs_validos),
            total_divergencias=sum(int(d.get("qtd_divergencias", 0)) for d in docs_validos),
            valor_total_nf=float(sum(to_decimal(d.get("valor_total_nf", 0), ZERO) for d in docs_validos)),
            status="CONCLUIDO",
        )
        db.add(lote)
        db.flush()

        inseridos = 0
        atualizados = 0
        for d in docs_validos:
            existente = (
                db.query(documento_model)
                .filter(
                    documento_model.escritorio_id == escritorio_id,
                    documento_model.chave_acesso == d["chave_acesso"],
                )
                .first()
            )
            if existente:
                doc_orm = existente
                db.query(item_model).filter(item_model.documento_id == doc_orm.id).delete(synchronize_session=False)
                atualizados += 1
            else:
                doc_orm = documento_model(
                    escritorio_id=escritorio_id,
                    usuario_id=usuario_id,
                    chave_acesso=d["chave_acesso"],
                )
                db.add(doc_orm)
                db.flush()
                inseridos += 1

            doc_orm.usuario_id = usuario_id
            doc_orm.lote_id = lote.id
            doc_orm.numero_nf = d["numero_nf"]
            doc_orm.serie_nf = d["serie_nf"]
            doc_orm.data_emissao = d["data_emissao"]
            doc_orm.competencia = d["competencia"]
            doc_orm.cnpj_emitente = d["cnpj_emitente"]
            doc_orm.nome_emitente = d["nome_emitente"]
            doc_orm.uf_emitente = d["uf_emitente"]
            doc_orm.crt_emitente = d["crt_emitente"]
            doc_orm.uf_destinatario = d["uf_destinatario"]
            doc_orm.valor_produtos = d["valor_produtos"]
            doc_orm.valor_pis = d["valor_pis"]
            doc_orm.valor_cofins = d["valor_cofins"]
            doc_orm.valor_ibs_uf = d["valor_ibs_uf"]
            doc_orm.valor_ibs_mun = d["valor_ibs_mun"]
            doc_orm.valor_cbs = d["valor_cbs"]
            doc_orm.valor_total_nf = d["valor_total_nf"]
            doc_orm.valor_ibs_cbs_esperado = d["valor_ibs_cbs_esperado"]
            doc_orm.diferenca_ibs_cbs = d["diferenca_ibs_cbs"]
            doc_orm.status_auditoria = d["status_auditoria"]
            doc_orm.qtd_divergencias = d["qtd_divergencias"]
            doc_orm.resumo_auditoria = d["resumo_auditoria"]
            doc_orm.xml_raw = d["xml_raw"]

            for it in d.get("itens", []):
                db.add(
                    item_model(
                        escritorio_id=escritorio_id,
                        documento_id=doc_orm.id,
                        usuario_id=usuario_id,
                        **it,
                    )
                )

        db.commit()
        return {
            "lote_id": lote.id,
            "inseridos": inseridos,
            "atualizados": atualizados,
            "ignorados": ignorados_contexto,
            "competencias": comps_doc,
        }
    finally:
        db.close()


def auditar_lote_ou_escritorio(
    session_factory: Callable[[], Any],
    documento_model: Any,
    item_model: Any,
    regra_model: Any,
    escritorio_id: int,
    usuario_id: int,
    lote_id: Optional[int] = None,
    doc_cliente_restrito: str = "",
    verificar_passaporte_fn: Optional[Callable[..., Dict[str, Any]]] = None,
    licenca_model: Any = None,
    fatura_model: Any = None,
    formatar_doc_fn: Optional[Callable[[Any], str]] = None,
) -> Tuple[int, List[str]]:
    doc_alvo = somente_digitos(doc_cliente_restrito)
    fmt_fn = formatar_doc_fn or formatar_cnpj_cpf
    db = session_factory()
    try:
        regras = db.query(regra_model).filter(regra_model.escritorio_id == escritorio_id).all()
        if not regras and int(escritorio_id or 1) != 1:
            regras = db.query(regra_model).filter(regra_model.escritorio_id == 1).all()

        query = db.query(documento_model).filter(documento_model.escritorio_id == escritorio_id)
        if lote_id is not None:
            query = query.filter(documento_model.lote_id == int(lote_id))
        if doc_alvo:
            query = query.filter(documento_model.cnpj_emitente == doc_alvo)

        docs = query.all()
        alterados = 0
        bloqueios: List[str] = []

        for d in docs:
            if not getattr(d, "xml_raw", None):
                continue
            cnpj_doc = somente_digitos(getattr(d, "cnpj_emitente", "")) or doc_alvo
            if verificar_passaporte_fn and licenca_model is not None:
                check_p = verificar_passaporte_fn(
                    session_factory=session_factory,
                    licenca_model=licenca_model,
                    fatura_model=fatura_model,
                    doc_cliente=cnpj_doc,
                    somente_digitos_fn=somente_digitos,
                    formatar_doc_fn=fmt_fn,
                    dias_tolerancia=5,
                    exigir_cadastro=False,
                    escritorio_id=escritorio_id,
                )
                if not check_p.get("permitido_operar", True):
                    bloqueios.append(check_p.get("motivo", "Acesso bloqueado por licença/passaporte."))
                    continue

            p = parsear_xml_nfe(d.xml_raw.encode("utf-8"), regras)
            if not p:
                continue

            d.numero_nf = p.get("numero_nf", d.numero_nf)
            d.serie_nf = p.get("serie_nf", d.serie_nf)
            d.data_emissao = p.get("data_emissao", d.data_emissao)
            d.competencia = p.get("competencia", d.competencia)
            d.cnpj_emitente = p.get("cnpj_emitente", d.cnpj_emitente)
            d.nome_emitente = p.get("nome_emitente", d.nome_emitente)
            d.uf_emitente = p.get("uf_emitente", d.uf_emitente)
            d.crt_emitente = p.get("crt_emitente", d.crt_emitente)
            d.uf_destinatario = p.get("uf_destinatario", d.uf_destinatario)
            d.valor_produtos = p.get("valor_produtos", d.valor_produtos)
            d.valor_pis = p.get("valor_pis", d.valor_pis)
            d.valor_cofins = p.get("valor_cofins", d.valor_cofins)
            d.valor_ibs_uf = p.get("valor_ibs_uf", d.valor_ibs_uf)
            d.valor_ibs_mun = p.get("valor_ibs_mun", d.valor_ibs_mun)
            d.valor_cbs = p.get("valor_cbs", d.valor_cbs)
            d.valor_total_nf = p.get("valor_total_nf", d.valor_total_nf)
            d.valor_ibs_cbs_esperado = p["valor_ibs_cbs_esperado"]
            d.diferenca_ibs_cbs = p["diferenca_ibs_cbs"]
            d.status_auditoria = p["status_auditoria"]
            d.qtd_divergencias = p["qtd_divergencias"]
            d.resumo_auditoria = p["resumo_auditoria"]

            db.query(item_model).filter(item_model.documento_id == d.id).delete(synchronize_session=False)
            for it in p.get("itens", []):
                db.add(
                    item_model(
                        escritorio_id=escritorio_id,
                        documento_id=d.id,
                        usuario_id=usuario_id,
                        **it,
                    )
                )
            alterados += 1

        db.commit()
        return alterados, list(dict.fromkeys(bloqueios))
    finally:
        db.close()


def excluir_lote_escritorio(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    lote_id: int,
) -> None:
    db = session_factory()
    try:
        doc_ids = [
            r[0]
            for r in db.query(documento_model.id)
            .filter(
                documento_model.escritorio_id == escritorio_id,
                documento_model.lote_id == lote_id,
            )
            .all()
        ]
        if doc_ids:
            db.query(item_model).filter(item_model.documento_id.in_(doc_ids)).delete(synchronize_session=False)
        db.query(documento_model).filter(
            documento_model.escritorio_id == escritorio_id,
            documento_model.lote_id == lote_id,
        ).delete(synchronize_session=False)
        db.query(lote_model).filter(
            lote_model.escritorio_id == escritorio_id,
            lote_model.id == lote_id,
        ).delete(synchronize_session=False)
        db.commit()
    finally:
        db.close()


def limpar_dados_escritorio(
    session_factory: Callable[[], Any],
    lote_model: Any,
    documento_model: Any,
    item_model: Any,
    escritorio_id: int,
    doc_cliente_alvo: Optional[str] = None,
) -> int:
    db = session_factory()
    try:
        cnpj_limpo = somente_digitos(doc_cliente_alvo) if doc_cliente_alvo and doc_cliente_alvo != "TODOS" else ""
        if cnpj_limpo:
            docs_alvo = (
                db.query(documento_model)
                .filter(
                    documento_model.escritorio_id == escritorio_id,
                    documento_model.cnpj_emitente == cnpj_limpo,
                )
                .all()
            )
            doc_ids = [d.id for d in docs_alvo]
            lote_ids = {d.lote_id for d in docs_alvo if getattr(d, "lote_id", None)}
            if doc_ids:
                db.query(item_model).filter(item_model.documento_id.in_(doc_ids)).delete(synchronize_session=False)
                db.query(documento_model).filter(documento_model.id.in_(doc_ids)).delete(synchronize_session=False)
            for lid in lote_ids:
                restantes = db.query(documento_model).filter(documento_model.lote_id == lid).count()
                if restantes == 0:
                    db.query(lote_model).filter(lote_model.id == lid).delete(synchronize_session=False)
            db.commit()
            return len(doc_ids)

        qtd_total = db.query(documento_model).filter(documento_model.escritorio_id == escritorio_id).count()
        db.query(item_model).filter(item_model.escritorio_id == escritorio_id).delete(synchronize_session=False)
        db.query(documento_model).filter(documento_model.escritorio_id == escritorio_id).delete(synchronize_session=False)
        db.query(lote_model).filter(lote_model.escritorio_id == escritorio_id).delete(synchronize_session=False)
        db.commit()
        return qtd_total
    finally:
        db.close()


def cruzar_e_agrupar_xml_sped(
    df_itens: pd.DataFrame,
    df_conciliacao_sped: pd.DataFrame,
    tolerancia_rs: float = 0.05,
) -> Dict[str, pd.DataFrame]:
    tol = to_decimal(tolerancia_rs, Decimal("0.05"))
    grupos: Dict[Tuple[str, str, str, str, str], Dict[str, Any]] = {}

    if df_itens is not None and not df_itens.empty:
        for _, it in df_itens.iterrows():
            v_pis_x = to_decimal(it.get("valor_pis_xml", 0.0), ZERO)
            v_pis_e = to_decimal(it.get("valor_pis_esperado", 0.0), ZERO)
            v_cof_x = to_decimal(it.get("valor_cofins_xml", 0.0), ZERO)
            v_cof_e = to_decimal(it.get("valor_cofins_esperado", 0.0), ZERO)
            dif_pis = q2(v_pis_x - v_pis_e)
            dif_cof = q2(v_cof_x - v_cof_e)
            impacto = q2(abs(dif_pis) + abs(dif_cof))

            motivos: List[str] = []
            if abs(dif_pis) > tol or (v_pis_e == ZERO and v_pis_x > ZERO):
                motivos.append("PIS")
            if abs(dif_cof) > tol or (v_cof_e == ZERO and v_cof_x > ZERO):
                motivos.append("COFINS")
            if not motivos:
                continue

            forn = str(it.get("fornecedor") or it.get("cnpj_emitente") or "Não informado").strip()
            chave = (
                " + ".join(motivos),
                forn,
                str(it.get("cst_pis") or "--").strip() or "--",
                str(it.get("cst_cofins") or "--").strip() or "--",
                str(it.get("cfop") or "--").strip() or "--",
            )
            if chave not in grupos:
                grupos[chave] = {
                    "Tipo Divergência": chave[0],
                    "Fornecedor / Emitente": chave[1],
                    "CST PIS": chave[2],
                    "CST COFINS": chave[3],
                    "CFOP": chave[4],
                    "Qtd. Ocorrências": 0,
                    "Dif. PIS (R$)": ZERO,
                    "Dif. COFINS (R$)": ZERO,
                    "Impacto Total (R$)": ZERO,
                }
            g = grupos[chave]
            g["Qtd. Ocorrências"] += 1
            g["Dif. PIS (R$)"] = q2(g["Dif. PIS (R$)"] + dif_pis)
            g["Dif. COFINS (R$)"] = q2(g["Dif. COFINS (R$)"] + dif_cof)
            g["Impacto Total (R$)"] = q2(g["Impacto Total (R$)"] + impacto)

    df_agrup = (
        pd.DataFrame(
            [
                {
                    **{k: v for k, v in val.items() if not isinstance(v, Decimal)},
                    "Dif. PIS (R$)": float(val["Dif. PIS (R$)"]),
                    "Dif. COFINS (R$)": float(val["Dif. COFINS (R$)"]),
                    "Impacto Total (R$)": float(val["Impacto Total (R$)"]),
                }
                for val in grupos.values()
            ]
        ).sort_values(by=["Qtd. Ocorrências", "Impacto Total (R$)"], ascending=False)
        if grupos
        else pd.DataFrame()
    )

    df_cruz = pd.DataFrame()
    if df_conciliacao_sped is not None and not df_conciliacao_sped.empty:
        df_cruz = df_conciliacao_sped.copy()
        if "Dif. (SPED - XML)" in df_cruz.columns:
            df_cruz["Abs. Dif. (R$)"] = df_cruz["Dif. (SPED - XML)"].apply(lambda x: abs(float(to_decimal(x, ZERO))))
            df_cruz = df_cruz.sort_values(by="Abs. Dif. (R$)", ascending=False).drop(columns=["Abs. Dif. (R$)"])

    return {"agrupamento_itens": df_agrup, "cruzamento_xml_sped": df_cruz}


def gerar_cobranca_cliente(
    df_pendencias: pd.DataFrame,
    nome_cliente: str,
    cnpj: str,
    competencia: str,
    prazo_envio: str = "até amanhã às 17h",
) -> Dict[str, Any]:
    cnpj_fmt = formatar_cnpj_cpf(cnpj) if cnpj and cnpj != "TODOS" else "Todos os CNPJs"
    comp_fmt = competencia if competencia and competencia != "TODAS" else "Período atual"

    if df_pendencias is None or df_pendencias.empty:
        return {
            "tem_pendencia": False,
            "msg_whatsapp": f"Olá {nome_cliente}, conferimos a competência {comp_fmt} ({cnpj_fmt}) e não há pendências abertas.",
            "msg_email": f"Assunto: Fechamento Fiscal {comp_fmt} - {nome_cliente}\n\nSem pendências abertas para {cnpj_fmt}.",
            "df_exportacao": pd.DataFrame(),
        }

    contagem = df_pendencias["categoria"].value_counts().to_dict() if "categoria" in df_pendencias.columns else {}
    impacto_total = q2(sum(to_decimal(v, ZERO) for v in df_pendencias.get("impacto_rs", pd.Series(dtype=float))))
    resumo_curto = ", ".join(f"{qtd}x {cat}" for cat, qtd in contagem.items()) or f"{len(df_pendencias)} pendência(s)"

    linhas_det = [
        f"- [{r.get('categoria', 'Pendência')}] Doc {r.get('numero_doc') or '--'} | {r.get('cliente_fornecedor') or 'N/I'}: {r.get('resumo_pendencia') or ''}"
        for _, r in df_pendencias.iterrows()
    ]
    bloco = "\n".join(linhas_det[:40])

    msg_whatsapp = (
        f"Olá {nome_cliente}, estamos no fechamento fiscal da competência {comp_fmt} ({cnpj_fmt}).\n"
        f"Precisamos do retorno {prazo_envio}:\n"
        f"• Pendências: {resumo_curto}\n"
        f"• Impacto mapeado: {fmt_brl(impacto_total)}"
    )
    msg_email = (
        f"Assunto: Pendências de Fechamento Fiscal - {nome_cliente} ({comp_fmt})\n\n"
        f"Olá {nome_cliente},\n\n"
        f"Identificamos pendências para o fechamento da competência {comp_fmt} ({cnpj_fmt}):\n"
        f"- Resumo: {resumo_curto}\n"
        f"- Impacto mapeado: {fmt_brl(impacto_total)}\n\n"
        f"Itens:\n{bloco}\n\n"
        f"Retorno {prazo_envio}."
    )
    return {
        "tem_pendencia": True,
        "msg_whatsapp": msg_whatsapp,
        "msg_email": msg_email,
        "df_exportacao": df_pendencias.copy(),
    }
