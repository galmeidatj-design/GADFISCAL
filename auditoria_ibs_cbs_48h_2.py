from datetime import datetime, timezone
from decimal import Decimal, ROUND_HALF_UP
import hashlib
import io
import json
import re
import threading
import urllib.error
import urllib.request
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


def _score_especificidade_regra(regra: Any) -> int:
    score = 0
    if somente_digitos(getattr(regra, "cnpj_emitente", "")):
        score += 8
    if somente_digitos(getattr(regra, "cfop", "")):
        score += 4
    if somente_digitos(getattr(regra, "ncm_prefixo", "")):
        score += 3
    if somente_digitos(getattr(regra, "crt_emitente", "")) or str(getattr(regra, "regime_tributario", "") or "").strip():
        score += 2
    if str(getattr(regra, "c_class_trib", "") or "").strip():
        score += 1
    if str(getattr(regra, "cst_ibscbs", "") or "").strip():
        score += 1
    return score


def _es_regra_generica_padrao(regra: Any) -> bool:
    return _score_especificidade_regra(regra) == 0


def selecionar_regra(
    regras: List[Any],
    crt_emit: str,
    cfop: str,
    ncm: str,
    cnpj_emit: str = "",
    cst_ibscbs: str = "",
    c_class_trib: str = "",
) -> Optional[Any]:
    ativas = [r for r in (regras or []) if getattr(r, "ativa", False)]
    candidatas: List[Tuple[int, int, int, Any]] = []

    cnpj_norm = somente_digitos(cnpj_emit)
    crt_norm = somente_digitos(crt_emit)
    cfop_norm = somente_digitos(cfop)
    ncm_norm = somente_digitos(ncm)
    cst_norm = re.sub(r"[^A-Za-z0-9]", "", str(cst_ibscbs or "").strip()).upper()
    cclass_norm = re.sub(r"[^A-Za-z0-9]", "", str(c_class_trib or "").strip()).upper()

    for idx, r in enumerate(ativas):
        r_cnpj = somente_digitos(getattr(r, "cnpj_emitente", ""))
        r_crt = somente_digitos(getattr(r, "crt_emitente", ""))
        r_cfop = somente_digitos(getattr(r, "cfop", ""))
        r_ncm = somente_digitos(getattr(r, "ncm_prefixo", ""))
        r_cst = re.sub(r"[^A-Za-z0-9]", "", str(getattr(r, "cst_ibscbs", "") or "").strip()).upper()
        r_cclass = re.sub(r"[^A-Za-z0-9]", "", str(getattr(r, "c_class_trib", "") or "").strip()).upper()

        if r_cnpj and r_cnpj != cnpj_norm:
            continue
        if r_crt and r_crt != crt_norm:
            continue
        if r_cfop and r_cfop != cfop_norm:
            continue
        if r_ncm and not ncm_norm.startswith(r_ncm):
            continue
        if r_cst and r_cst != cst_norm:
            continue
        if r_cclass and r_cclass != cclass_norm:
            continue

        prio = int(getattr(r, "prioridade", 100) or 100)
        esp = _score_especificidade_regra(r)
        rid = int(getattr(r, "id", 0) or 0)
        candidatas.append((prio, -esp, rid if rid > 0 else idx, r))

    if not candidatas:
        return None
    candidatas.sort(key=lambda t: (t[0], t[1], t[2]))
    return candidatas[0][3]


def avaliar_classificacao_item_ibs_cbs(
    cst_ibscbs: str = "",
    c_class_trib: str = "",
    valor_ibs_uf: Any = ZERO,
    valor_ibs_mun: Any = ZERO,
    valor_cbs: Any = ZERO,
    competencia: str = "",
    tabela_custom: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    cst = re.sub(r"[^A-Za-z0-9]", "", str(cst_ibscbs or "").strip())
    cod = re.sub(r"[^A-Za-z0-9]", "", str(c_class_trib or "").strip()).upper()
    v_tot = q2(
        to_decimal(valor_ibs_uf, ZERO)
        + to_decimal(valor_ibs_mun, ZERO)
        + to_decimal(valor_cbs, ZERO)
    )
    info = consultar_classificacao_ibs_cbs(
        c_class_trib=cod,
        cst_ibscbs=cst,
        competencia=competencia,
        tabela_custom=tabela_custom,
    )
    alertas: List[str] = []
    if v_tot > ZERO and not cod:
        alertas.append("Destaque de IBS/CBS sem tag cClassTrib informada no item.")
    if cod and info is None:
        alertas.append(f"cClassTrib '{cod}' não localizada na tabela de referência.")
    if cst and isinstance(info, dict) and info.get("cst"):
        cst_ref = str(info.get("cst", "")).strip()
        if cst_ref and cst_ref != cst:
            alertas.append(f"CST '{cst}' diverge do CST '{cst_ref}' associado ao código '{cod}'.")

    return {
        "valida": len(alertas) == 0,
        "cst": cst,
        "c_class_trib": cod,
        "classificacao": info,
        "alertas": alertas,
    }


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
            getattr(it, "cst_ibscbs", "") or "",
            getattr(it, "c_class_trib", "") or "",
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


def _extrair_chave_acesso_valida(inf_nfe: ET.Element, root: ET.Element) -> str:
    attr_id = somente_digitos(inf_nfe.attrib.get("Id", ""))
    if len(attr_id) == 44:
        return attr_id
    for tag_cand in ("chNFe", "chCTe"):
        el = _find_descendant(root, tag_cand)
        if el is not None and el.text:
            dig = somente_digitos(el.text)
            if len(dig) == 44:
                return dig
    return ""


def _detectar_situacao_xml(root: ET.Element) -> Tuple[str, str]:
    # Verifica eventos de cancelamento ou protocolo com cStat de cancelamento/denegação
    for el in root.iter():
        tag = _local_name(el.tag)
        if tag == "tpEvento" and (el.text or "").strip() in {"110111", "110112"}:
            return "CANCELADA", "XML de evento de cancelamento de NF-e identificado."
        if tag == "cStat" and (el.text or "").strip() in {"101", "135", "155", "110", "301", "302"}:
            cod_st = (el.text or "").strip()
            if cod_st in {"101", "135", "155"}:
                return "CANCELADA", f"Documento/evento com status de cancelamento (cStat {cod_st})."
            return "DENEGADA", f"Documento com status denegado/irregular (cStat {cod_st})."
    return "AUTORIZADA", ""


def parsear_xml_nfe(
    xml_bytes: bytes,
    regras: List[Any],
    tabela_class_trib: Optional[List[Dict[str, Any]]] = None,
    rejeitar_canceladas: bool = False,
) -> Optional[Dict[str, Any]]:
    if not xml_bytes:
        return None
    texto_xml = ""
    for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252"):
        try:
            texto_xml = xml_bytes.decode(enc).strip()
            break
        except UnicodeDecodeError:
            continue
    if not texto_xml:
        texto_xml = xml_bytes.decode("utf-8", errors="replace").strip()

    try:
        root = ET.fromstring(texto_xml.encode("utf-8"))
    except Exception:
        return None

    situacao_doc, alerta_situacao = _detectar_situacao_xml(root)
    if rejeitar_canceladas and situacao_doc in {"CANCELADA", "DENEGADA"}:
        return None

    inf_nfe = _find_descendant(root, "infNFe")
    if inf_nfe is None:
        return None

    chave = _extrair_chave_acesso_valida(inf_nfe, root)
    if len(chave) != 44:
        return None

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

    if alerta_situacao:
        divergencias_doc.append(alerta_situacao)

    for idx, det in enumerate(_find_children(inf_nfe, "det"), start=1):
        n_item = det.attrib.get("nItem") or str(idx)
        prod = _find_child(det, "prod")
        imposto = _find_child(det, "imposto")

        c_prod = _text_of(prod, "cProd")
        x_prod = _text_of(prod, "xProd")
        ncm = somente_digitos(_text_of(prod, "NCM"))
        cfop = somente_digitos(_text_of(prod, "CFOP"))
        v_bruto = _decimal_of(prod, "vProd") or ZERO
        v_desc = _decimal_of(prod, "vDesc") or ZERO
        v_base_item = q2(max(ZERO, v_bruto - v_desc))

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

        regra = selecionar_regra(regras, crt_emit, cfop, ncm, cnpj_emit, cst_ibs, c_class)
        sem_regra_aplicavel = regra is None
        a_ibs_uf_e = to_decimal(getattr(regra, "aliq_ibs_uf_esperada", 0) if regra else 0, ZERO)
        a_ibs_mun_e = to_decimal(getattr(regra, "aliq_ibs_mun_esperada", 0) if regra else 0, ZERO)
        a_cbs_e = to_decimal(getattr(regra, "aliq_cbs_esperada", 0) if regra else 0, ZERO)
        a_pis_e = to_decimal(getattr(regra, "aliq_pis_esperada", 0) if regra else 0, ZERO)
        a_cof_e = to_decimal(getattr(regra, "aliq_cofins_esperada", 0) if regra else 0, ZERO)

        v_ibs_uf_e = q2((v_base_item * a_ibs_uf_e) / CEM) if a_ibs_uf_e > ZERO else ZERO
        v_ibs_mun_e = q2((v_base_item * a_ibs_mun_e) / CEM) if a_ibs_mun_e > ZERO else ZERO
        v_cbs_e = q2((v_base_item * a_cbs_e) / CEM) if a_cbs_e > ZERO else ZERO
        v_pis_e = q2((v_base_item * a_pis_e) / CEM) if a_pis_e > ZERO else ZERO
        v_cof_e = q2((v_base_item * a_cof_e) / CEM) if a_cof_e > ZERO else ZERO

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

        if tabela_class_trib is not None:
            aval_cls = avaliar_classificacao_item_ibs_cbs(
                cst_ibscbs=cst_ibs,
                c_class_trib=c_class,
                valor_ibs_uf=v_ibs_uf_x,
                valor_ibs_mun=v_ibs_mun_x,
                valor_cbs=v_cbs_x,
                competencia=comp,
                tabela_custom=tabela_class_trib,
            )
            for al in aval_cls.get("alertas", []):
                motivos_it.append(al)

        if motivos_it:
            status_it = "DIVERGENTE"
            detalhe_it = f"Item {n_item} ({c_prod or ncm}): " + " | ".join(motivos_it)
            divergencias_doc.append(detalhe_it)
        elif sem_regra_aplicavel:
            status_it = "CONFORME"
            detalhe_it = f"Item {n_item} ({c_prod or ncm}): Sem regra específica cadastrada (alíquota esperada 0,00%)."
        else:
            status_it = "CONFORME"
            detalhe_it = ""

        itens_out.append(
            {
                "n_item": n_item,
                "codigo_produto": c_prod,
                "descricao": x_prod,
                "ncm": ncm,
                "cfop": cfop,
                "valor_bruto": float(q2(v_bruto)),
                "base_calculo_esperada": float(v_base_item),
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
    if divergencias_doc:
        resumo_doc = " | ".join(divergencias_doc[:5])
    elif not regras:
        resumo_doc = "Sem regra tributária cadastrada no escritório (alíquota esperada 0,00%)."
    else:
        resumo_doc = "Validado sem divergências na regra ativa."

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
        "situacao_documento": situacao_doc,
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


def _decodificar_texto_seguro(raw_bytes: bytes) -> str:
    if not raw_bytes:
        return ""
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("latin-1", errors="replace")


def parsear_sped_efd_contribuicoes(txt_bytes: bytes) -> Dict[str, Any]:
    texto = _decodificar_texto_seguro(txt_bytes)
    cnpj_0000 = ""
    nome_0000 = ""
    comp_0000 = ""
    cred_pis_m200 = ZERO
    cred_cofins_m200 = ZERO
    qtd_c100 = 0
    valor_c100 = ZERO
    total_1100 = ZERO
    total_1500 = ZERO
    avisos: List[str] = []

    for num_linha, linha in enumerate(texto.splitlines(), start=1):
        if not linha.strip():
            continue
        partes = [p.strip() for p in linha.strip("|").split("|")]
        if not partes:
            continue
        reg = partes[0]
        if reg == "0000":
            if len(partes) < 8:
                avisos.append(f"Linha {num_linha}: registro 0000 incompleto.")
                continue
            dt_ini = somente_digitos(partes[4] if len(partes) > 4 else "")
            if len(dt_ini) == 8:
                comp_0000 = f"{dt_ini[4:8]}-{dt_ini[2:4]}"
            nome_0000 = partes[5] if len(partes) > 5 else ""
            cnpj_0000 = somente_digitos(partes[6] if len(partes) > 6 else "")
            if len(cnpj_0000) not in (11, 14):
                avisos.append(f"Linha {num_linha}: CNPJ/CPF do registro 0000 inválido ('{cnpj_0000}').")
        elif reg == "C100":
            qtd_c100 += 1
            if len(partes) > 11:
                valor_c100 = q2(valor_c100 + to_decimal(partes[11], ZERO))
        elif reg == "M200":
            val_m200 = to_decimal(partes[11] if len(partes) > 11 else (partes[1] if len(partes) > 1 else 0), ZERO)
            cred_pis_m200 = q2(cred_pis_m200 + val_m200)
        elif reg == "M600":
            val_m600 = to_decimal(partes[11] if len(partes) > 11 else (partes[1] if len(partes) > 1 else 0), ZERO)
            cred_cofins_m200 = q2(cred_cofins_m200 + val_m600)
        elif reg == "1100":
            if len(partes) > 4:
                total_1100 = q2(total_1100 + to_decimal(partes[4], ZERO))
        elif reg == "1500":
            if len(partes) > 4:
                total_1500 = q2(total_1500 + to_decimal(partes[4], ZERO))

    return {
        "cnpj": cnpj_0000,
        "nome_empresa": nome_0000,
        "competencia": comp_0000,
        "credito_pis_sped": float(cred_pis_m200),
        "credito_cofins_sped": float(cred_cofins_m200),
        "total_reg_1100": float(total_1100),
        "total_reg_1500": float(total_1500),
        "qtd_c100": qtd_c100,
        "valor_c100": float(valor_c100),
        "avisos": avisos,
    }


def extrair_xmls_upload_com_erros(uploaded_files: List[Any]) -> Tuple[List[Tuple[str, bytes]], List[str]]:
    extraidos: List[Tuple[str, bytes]] = []
    erros_extracao: List[str] = []

    def _ler_zip(nome_z: str, zbytes: bytes) -> None:
        try:
            with zipfile.ZipFile(io.BytesIO(zbytes)) as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    fname = info.filename
                    try:
                        data = zf.read(info)
                    except Exception as exc_r:
                        erros_extracao.append(f"{nome_z}::{fname} — falha ao ler entrada do ZIP: {exc_r}")
                        continue
                    if fname.lower().endswith(".xml"):
                        extraidos.append((f"{nome_z}::{fname}", data))
                    elif fname.lower().endswith(".zip"):
                        _ler_zip(f"{nome_z}::{fname}", data)
        except zipfile.BadZipFile:
            erros_extracao.append(f"{nome_z} — arquivo ZIP inválido ou corrompido.")
        except Exception as exc_z:
            erros_extracao.append(f"{nome_z} — erro ao abrir ZIP: {exc_z}")

    for up in uploaded_files or []:
        nome = getattr(up, "name", "arquivo")
        dados = up.getvalue()
        if nome.lower().endswith(".xml"):
            extraidos.append((nome, dados))
        elif nome.lower().endswith(".zip"):
            _ler_zip(nome, dados)
        else:
            erros_extracao.append(f"{nome} — extensão não suportada (use .xml ou .zip).")

    return extraidos, erros_extracao


def extrair_xmls_upload(uploaded_files: List[Any]) -> List[Tuple[str, bytes]]:
    extraidos, _ = extrair_xmls_upload_com_erros(uploaded_files)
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

    for d in (docs_parseados or []):
        if doc_ctx:
            emit_d = somente_digitos(d.get("cnpj_emitente"))
            dest_d = somente_digitos(d.get("cnpj_destinatario"))
            if doc_ctx not in {emit_d, dest_d}:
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

        chaves_lote = [d["chave_acesso"] for d in docs_validos if d.get("chave_acesso")]
        mapa_existentes: Dict[str, Any] = {}
        if chaves_lote:
            existentes_list = (
                db.query(documento_model)
                .filter(
                    documento_model.escritorio_id == escritorio_id,
                    documento_model.chave_acesso.in_(chaves_lote),
                )
                .all()
            )
            mapa_existentes = {obj.chave_acesso: obj for obj in existentes_list}

        if mapa_existentes:
            ids_existentes = [obj.id for obj in mapa_existentes.values() if getattr(obj, "id", None)]
            if ids_existentes:
                db.query(item_model).filter(item_model.documento_id.in_(ids_existentes)).delete(synchronize_session=False)

        inseridos = 0
        atualizados = 0
        for d in docs_validos:
            existente = mapa_existentes.get(d["chave_acesso"])
            if existente:
                doc_orm = existente
                atualizados += 1
            else:
                doc_orm = documento_model(
                    escritorio_id=escritorio_id,
                    usuario_id=usuario_id,
                    chave_acesso=d["chave_acesso"],
                )
                db.add(doc_orm)
                db.flush()
                mapa_existentes[d["chave_acesso"]] = doc_orm
                inseridos += 1

            doc_orm.usuario_id = usuario_id
            doc_orm.lote_id = lote.id
            doc_orm.numero_nf = d["numero_nf"]
            doc_orm.serie_nf = d["serie_nf"]
            doc_orm.data_emissao = d["data_emissao"]
            doc_orm.competencia = d["competencia"]
            doc_orm.cnpj_emitente = d["cnpj_emitente"]
            if hasattr(doc_orm, "cnpj_destinatario"):
                doc_orm.cnpj_destinatario = d.get("cnpj_destinatario", "")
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


def _avaliar_passaporte_em_memoria(
    doc_limpo: str,
    mapa_passaportes: Dict[str, Any],
    mapa_faturas_por_passaporte: Dict[int, List[Any]],
    formatar_doc_fn: Callable[[Any], str],
    dias_tolerancia: int = 5,
    exigir_cadastro: bool = False,
) -> Dict[str, Any]:
    if not doc_limpo:
        return {
            "doc_cliente": "",
            "tem_passaporte": False,
            "permitido_operar": not exigir_cadastro,
            "situacao": "SEM_DOC",
            "motivo": "Documento (CNPJ/CPF) não informado.",
            "passaporte": None,
            "faturas_abertas": 0,
        }
    passaporte = mapa_passaportes.get(doc_limpo)
    if not passaporte:
        return {
            "doc_cliente": doc_limpo,
            "tem_passaporte": False,
            "permitido_operar": not exigir_cadastro,
            "situacao": "SEM_PASSAPORTE",
            "motivo": (
                f"Cliente {formatar_doc_fn(doc_limpo)} sem passaporte cadastrado."
                if exigir_cadastro
                else f"Cliente {formatar_doc_fn(doc_limpo)} sem passaporte restritivo (liberado)."
            ),
            "passaporte": None,
            "faturas_abertas": 0,
        }

    agora = _utcnow()
    st_pass = (passaporte.status or "").upper()
    if st_pass == "BLOQUEADA":
        return {
            "doc_cliente": doc_limpo,
            "tem_passaporte": True,
            "permitido_operar": False,
            "situacao": "BLOQUEADA",
            "motivo": f"Passaporte {passaporte.codigo_passaporte} ({formatar_doc_fn(doc_limpo)}) está BLOQUEADO.",
            "passaporte": passaporte,
            "faturas_abertas": 0,
        }
    if passaporte.data_validade and agora > passaporte.data_validade:
        return {
            "doc_cliente": doc_limpo,
            "tem_passaporte": True,
            "permitido_operar": False,
            "situacao": "EXPIRADA",
            "motivo": (
                f"Passaporte {passaporte.codigo_passaporte} ({formatar_doc_fn(doc_limpo)}) "
                f"expirado em {passaporte.data_validade.strftime('%d/%m/%Y')}."
            ),
            "passaporte": passaporte,
            "faturas_abertas": 0,
        }

    faturas = mapa_faturas_por_passaporte.get(int(passaporte.id), [])
    abertas = 0
    vencidas_alem_tol = 0
    for f in faturas:
        st_f = (f.status or "").upper()
        if st_f not in ("PAGO", "ISENTO"):
            abertas += 1
            if f.data_vencimento and (agora - f.data_vencimento).days > dias_tolerancia:
                vencidas_alem_tol += 1

    if vencidas_alem_tol > 0:
        return {
            "doc_cliente": doc_limpo,
            "tem_passaporte": True,
            "permitido_operar": False,
            "situacao": "INADIMPLENTE",
            "motivo": (
                f"Cliente {passaporte.nome_cliente} ({formatar_doc_fn(doc_limpo)}) — "
                f"Passaporte {passaporte.codigo_passaporte} com {vencidas_alem_tol} mensalidade(s) "
                f"vencida(s) há mais de {dias_tolerancia} dia(s)."
            ),
            "passaporte": passaporte,
            "faturas_abertas": abertas,
        }

    return {
        "doc_cliente": doc_limpo,
        "tem_passaporte": True,
        "permitido_operar": True,
        "situacao": "REGULAR",
        "motivo": (
            f"Passaporte {passaporte.codigo_passaporte} ({formatar_doc_fn(doc_limpo)}) REGULAR "
            f"({abertas} mensalidade(s) no prazo)."
        ),
        "passaporte": passaporte,
        "faturas_abertas": abertas,
    }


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
    tabela_class_trib: Optional[List[Dict[str, Any]]] = None,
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
            if hasattr(documento_model, "cnpj_destinatario"):
                from sqlalchemy import or_
                query = query.filter(
                    or_(
                        documento_model.cnpj_emitente == doc_alvo,
                        documento_model.cnpj_destinatario == doc_alvo,
                    )
                )
            else:
                query = query.filter(documento_model.cnpj_emitente == doc_alvo)

        docs = query.all()
        if not docs:
            return 0, []

        mapa_passaportes: Dict[str, Any] = {}
        mapa_faturas: Dict[int, List[Any]] = {}
        validar_passaporte_lote = bool(verificar_passaporte_fn and licenca_model is not None)
        if validar_passaporte_lote:
            cnpjs_unicos = sorted(
                {
                    somente_digitos(getattr(d, "cnpj_emitente", "")) or doc_alvo
                    for d in docs
                    if (somente_digitos(getattr(d, "cnpj_emitente", "")) or doc_alvo)
                }
            )
            if cnpjs_unicos:
                q_lic = db.query(licenca_model).filter(licenca_model.doc_cliente.in_(cnpjs_unicos))
                if hasattr(licenca_model, "escritorio_id"):
                    q_lic = q_lic.filter(licenca_model.escritorio_id == int(escritorio_id))
                for lic in q_lic.order_by(licenca_model.id.asc()).all():
                    mapa_passaportes[somente_digitos(lic.doc_cliente)] = lic

                if mapa_passaportes and fatura_model is not None:
                    pass_ids = [int(p.id) for p in mapa_passaportes.values()]
                    for fat in db.query(fatura_model).filter(fatura_model.passaporte_id.in_(pass_ids)).all():
                        mapa_faturas.setdefault(int(fat.passaporte_id), []).append(fat)

        alterados = 0
        bloqueios: List[str] = []
        cache_check_doc: Dict[str, Dict[str, Any]] = {}
        docs_atualizados_ids: List[int] = []
        novos_itens_lote: List[Any] = []

        for d in docs:
            if not getattr(d, "xml_raw", None):
                continue
            cnpj_doc = somente_digitos(getattr(d, "cnpj_emitente", "")) or doc_alvo
            if validar_passaporte_lote:
                if cnpj_doc not in cache_check_doc:
                    cache_check_doc[cnpj_doc] = _avaliar_passaporte_em_memoria(
                        doc_limpo=cnpj_doc,
                        mapa_passaportes=mapa_passaportes,
                        mapa_faturas_por_passaporte=mapa_faturas,
                        formatar_doc_fn=fmt_fn,
                        dias_tolerancia=5,
                        exigir_cadastro=False,
                    )
                check_p = cache_check_doc[cnpj_doc]
                if check_p.get("tem_passaporte") and not check_p.get("permitido_operar", True):
                    bloqueios.append(check_p.get("motivo", "Acesso bloqueado por licença/passaporte."))
                    continue

            p = parsear_xml_nfe(d.xml_raw.encode("utf-8"), regras, tabela_class_trib=tabela_class_trib)
            if not p:
                continue

            d.numero_nf = p.get("numero_nf", d.numero_nf)
            d.serie_nf = p.get("serie_nf", d.serie_nf)
            d.data_emissao = p.get("data_emissao", d.data_emissao)
            d.competencia = p.get("competencia", d.competencia)
            d.cnpj_emitente = p.get("cnpj_emitente", d.cnpj_emitente)
            if hasattr(d, "cnpj_destinatario"):
                d.cnpj_destinatario = p.get("cnpj_destinatario", getattr(d, "cnpj_destinatario", ""))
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

            docs_atualizados_ids.append(d.id)
            for it in p.get("itens", []):
                novos_itens_lote.append(
                    item_model(
                        escritorio_id=escritorio_id,
                        documento_id=d.id,
                        usuario_id=usuario_id,
                        **it,
                    )
                )
            alterados += 1

        if docs_atualizados_ids:
            db.query(item_model).filter(item_model.documento_id.in_(docs_atualizados_ids)).delete(synchronize_session=False)
            if novos_itens_lote:
                db.add_all(novos_itens_lote)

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
    doc_cliente_restrito: str = "",
) -> None:
    doc_alvo = somente_digitos(doc_cliente_restrito)
    db = session_factory()
    try:
        if doc_alvo:
            q_docs = db.query(documento_model.id).filter(
                documento_model.escritorio_id == escritorio_id,
                documento_model.lote_id == lote_id,
            )
            if hasattr(documento_model, "cnpj_destinatario"):
                from sqlalchemy import or_
                q_docs = q_docs.filter(
                    or_(
                        documento_model.cnpj_emitente == doc_alvo,
                        documento_model.cnpj_destinatario == doc_alvo,
                    )
                )
            else:
                q_docs = q_docs.filter(documento_model.cnpj_emitente == doc_alvo)

            doc_ids = [r[0] for r in q_docs.all()]
            if doc_ids:
                db.query(item_model).filter(
                    item_model.escritorio_id == escritorio_id,
                    item_model.documento_id.in_(doc_ids),
                ).delete(synchronize_session=False)
                db.query(documento_model).filter(
                    documento_model.escritorio_id == escritorio_id,
                    documento_model.id.in_(doc_ids),
                ).delete(synchronize_session=False)
            restantes = (
                db.query(documento_model)
                .filter(
                    documento_model.escritorio_id == escritorio_id,
                    documento_model.lote_id == lote_id,
                )
                .count()
            )
            if restantes == 0:
                db.query(lote_model).filter(
                    lote_model.escritorio_id == escritorio_id,
                    lote_model.id == lote_id,
                ).delete(synchronize_session=False)
            db.commit()
            return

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
            db.query(item_model).filter(
                item_model.escritorio_id == escritorio_id,
                item_model.documento_id.in_(doc_ids),
            ).delete(synchronize_session=False)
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
            q_docs = db.query(documento_model.id, documento_model.lote_id).filter(
                documento_model.escritorio_id == escritorio_id
            )
            if hasattr(documento_model, "cnpj_destinatario"):
                from sqlalchemy import or_
                q_docs = q_docs.filter(
                    or_(
                        documento_model.cnpj_emitente == cnpj_limpo,
                        documento_model.cnpj_destinatario == cnpj_limpo,
                    )
                )
            else:
                q_docs = q_docs.filter(documento_model.cnpj_emitente == cnpj_limpo)

            rows = q_docs.all()
            doc_ids = [r[0] for r in rows]
            lote_ids = sorted({r[1] for r in rows if r[1]})
            if doc_ids:
                db.query(item_model).filter(item_model.documento_id.in_(doc_ids)).delete(synchronize_session=False)
                db.query(documento_model).filter(documento_model.id.in_(doc_ids)).delete(synchronize_session=False)
            if lote_ids:
                lotes_com_docs = {
                    r[0]
                    for r in db.query(documento_model.lote_id)
                    .filter(documento_model.lote_id.in_(lote_ids))
                    .distinct()
                    .all()
                }
                lotes_vazios = [lid for lid in lote_ids if lid not in lotes_com_docs]
                if lotes_vazios:
                    db.query(lote_model).filter(lote_model.id.in_(lotes_vazios)).delete(synchronize_session=False)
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


TABELA_CLASS_TRIB_PADRAO: List[Dict[str, Any]] = [
    {
        "codigo": "000001",
        "cst": "000",
        "descricao": "Tributação integral IBS e CBS",
        "aliq_ibs_uf_ref": None,
        "aliq_ibs_mun_ref": None,
        "aliq_cbs_ref": None,
        "vigencia_inicio": "2026-01-01",
        "vigencia_fim": "",
        "origem": "padrao_rtc",
    },
    {
        "codigo": "200001",
        "cst": "200",
        "descricao": "Alíquota reduzida (alíquota reduzida prevista na legislação)",
        "aliq_ibs_uf_ref": None,
        "aliq_ibs_mun_ref": None,
        "aliq_cbs_ref": None,
        "vigencia_inicio": "2026-01-01",
        "vigencia_fim": "",
        "origem": "padrao_rtc",
    },
    {
        "codigo": "410001",
        "cst": "410",
        "descricao": "Imunidade / Não incidência / Operação sem tributação IBS e CBS",
        "aliq_ibs_uf_ref": "0.00",
        "aliq_ibs_mun_ref": "0.00",
        "aliq_cbs_ref": "0.00",
        "vigencia_inicio": "2026-01-01",
        "vigencia_fim": "",
        "origem": "padrao_rtc",
    },
]


def _competencia_na_vigencia(competencia: str, ini: str, fim: str) -> bool:
    comp_norm = re.sub(r"[^0-9-]", "", str(competencia or "").strip())[:7]
    if not comp_norm:
        return True
    comp_data = comp_norm + "-01" if len(comp_norm) == 7 else comp_norm
    ini_s = (ini or "").strip()
    fim_s = (fim or "").strip()
    if ini_s and comp_data < ini_s:
        return False
    if fim_s and comp_data > fim_s:
        return False
    return True


def consultar_classificacao_ibs_cbs(
    c_class_trib: str,
    cst_ibscbs: str = "",
    competencia: str = "",
    tabela_custom: Optional[List[Dict[str, Any]]] = None,
) -> Optional[Dict[str, Any]]:
    cod = re.sub(r"[^A-Za-z0-9]", "", str(c_class_trib or "").strip()).upper()
    cst = re.sub(r"[^A-Za-z0-9]", "", str(cst_ibscbs or "").strip())
    base_tab = list(tabela_custom) if tabela_custom else list(TABELA_CLASS_TRIB_PADRAO)

    if cod:
        for item in base_tab:
            if str(item.get("codigo", "")).strip().upper() == cod:
                if _competencia_na_vigencia(
                    competencia,
                    str(item.get("vigencia_inicio", "")),
                    str(item.get("vigencia_fim", "")),
                ):
                    return item

    if cst:
        for item in base_tab:
            if str(item.get("cst", "")).strip() == cst:
                if _competencia_na_vigencia(
                    competencia,
                    str(item.get("vigencia_inicio", "")),
                    str(item.get("vigencia_fim", "")),
                ):
                    return item
    return None


def sincronizar_fonte_tributaria_url(
    url: str,
    timeout_seg: int = 5,
) -> Dict[str, Any]:
    url_limpa = (url or "").strip()
    if not url_limpa.lower().startswith(("https://", "http://")):
        return {
            "ok": False,
            "status": "URL_INVALIDA",
            "mensagem": "Informe uma URL HTTP ou HTTPS válida.",
            "registros": [],
            "resumo_bruto": "",
        }
    try:
        req = urllib.request.Request(
            url_limpa,
            headers={
                "User-Agent": "GADFISCAL-IBSCBS-Sync/4.18",
                "Accept": "application/json, text/csv, text/plain, */*",
            },
        )
        with urllib.request.urlopen(req, timeout=max(2, min(int(timeout_seg or 5), 15))) as resp:
            raw_bytes = resp.read(262144)
            code = getattr(resp, "status", 200)
        texto = raw_bytes.decode("utf-8-sig", errors="replace").strip()
        registros_extraidos: List[Dict[str, Any]] = []

        try:
            parsed_json = json.loads(texto)
            candidatos = []
            if isinstance(parsed_json, list):
                candidatos = parsed_json
            elif isinstance(parsed_json, dict):
                for chave_lista in ("dados", "items", "itens", "classificacoes", "resultados", "records"):
                    if isinstance(parsed_json.get(chave_lista), list):
                        candidatos = parsed_json[chave_lista]
                        break
                if not candidatos:
                    candidatos = [parsed_json]
            for row in candidatos[:500]:
                if isinstance(row, dict):
                    cod = (
                        row.get("cClassTrib")
                        or row.get("c_class_trib")
                        or row.get("codigo")
                        or row.get("id")
                        or ""
                    )
                    cst = row.get("CST") or row.get("cst") or row.get("cst_ibscbs") or ""
                    desc = (
                        row.get("descricao")
                        or row.get("denominacao")
                        or row.get("nome")
                        or row.get("titulo")
                        or ""
                    )
                    if cod or cst or desc:
                        registros_extraidos.append(
                            {
                                "codigo": str(cod).strip(),
                                "cst": str(cst).strip(),
                                "descricao": str(desc).strip()[:300],
                                "vigencia_inicio": str(row.get("vigencia_inicio") or row.get("dtIni") or "").strip(),
                                "vigencia_fim": str(row.get("vigencia_fim") or row.get("dtFim") or "").strip(),
                                "origem": url_limpa,
                            }
                        )
        except Exception:
            linhas = [ln.strip() for ln in texto.splitlines() if ln.strip()]
            if len(linhas) >= 2 and ((";" in linhas[0]) or ("," in linhas[0])):
                import csv
                delim = ";" if linhas[0].count(";") >= linhas[0].count(",") else ","
                reader = csv.DictReader(io.StringIO(texto), delimiter=delim)
                for idx_r, row in enumerate(reader):
                    if idx_r >= 500:
                        break
                    cod = row.get("cClassTrib") or row.get("c_class_trib") or row.get("codigo") or ""
                    cst = row.get("CST") or row.get("cst") or ""
                    desc = row.get("descricao") or row.get("denominacao") or row.get("nome") or ""
                    if cod or cst or desc:
                        registros_extraidos.append(
                            {
                                "codigo": str(cod).strip(),
                                "cst": str(cst).strip(),
                                "descricao": str(desc).strip()[:300],
                                "vigencia_inicio": str(row.get("vigencia_inicio") or "").strip(),
                                "vigencia_fim": str(row.get("vigencia_fim") or "").strip(),
                                "origem": url_limpa,
                            }
                        )

        return {
            "ok": True,
            "status": f"HTTP_{code}",
            "mensagem": f"Consulta concluída ({code}) — {len(registros_extraidos)} registro(s) estruturado(s) identificado(s).",
            "registros": registros_extraidos,
            "resumo_bruto": texto[:1200],
        }
    except urllib.error.HTTPError as e:
        return {
            "ok": False,
            "status": f"HTTP_{e.code}",
            "mensagem": f"Servidor retornou HTTP {e.code} ao consultar {url_limpa}.",
            "registros": [],
            "resumo_bruto": "",
        }
    except urllib.error.URLError as e:
        return {
            "ok": False,
            "status": "ERRO_REDE",
            "mensagem": f"Falha de rede/conexão ao acessar {url_limpa}: {e.reason}",
            "registros": [],
            "resumo_bruto": "",
        }
    except Exception as e:
        return {
            "ok": False,
            "status": "ERRO_CONSULTA",
            "mensagem": f"Erro ao consultar {url_limpa}: {e}",
            "registros": [],
            "resumo_bruto": "",
        }


INTERVALO_VERIFICACAO_HORAS: int = 48
TIMEOUT_VERIFICACAO_SEG: int = 4

URLS_PADRAO_IBSCBS: List[Dict[str, Any]] = [
    {
        "nome": "Receita Federal — Reforma Tributária (Portal Oficial IBS/CBS)",
        "tipo_dado": "cClassTrib",
        "url": "https://www.gov.br/receitafederal/pt-br/assuntos/reforma-tributaria",
        "intervalo_horas": INTERVALO_VERIFICACAO_HORAS,
        "ativa": True,
    },
    {
        "nome": "Calculadora de Tributos sobre Consumo — Reforma Tributária (Gov.br)",
        "tipo_dado": "cClassTrib",
        "url": "https://consumo.tributos.gov.br/servico/calcular-tributos-consumo",
        "intervalo_horas": INTERVALO_VERIFICACAO_HORAS,
        "ativa": True,
    },
    {
        "nome": "Classificação Tributária (cClassTrib) — Conformidade Fácil / SVRS",
        "tipo_dado": "cClassTrib",
        "url": "https://dfe-portal.svrs.rs.gov.br/Cff/ClassificacaoTributaria",
        "intervalo_horas": INTERVALO_VERIFICACAO_HORAS,
        "ativa": True,
    },
    {
        "nome": "Tabela de Classificação Tributária (CST / cClassTrib) — SVRS",
        "tipo_dado": "cClassTrib",
        "url": "https://dfe-portal.svrs.rs.gov.br/DFE/TabelaClassificacaoTributaria",
        "intervalo_horas": INTERVALO_VERIFICACAO_HORAS,
        "ativa": True,
    },
    {
        "nome": "Portal Nacional NF-e / Notas Técnicas IBS/CBS (Fazenda)",
        "tipo_dado": "Notas_Tecnicas",
        "url": "https://www.nfe.fazenda.gov.br/portal/listaConteudo.aspx?tipoConteudo=04BIflQt1aY=",
        "intervalo_horas": INTERVALO_VERIFICACAO_HORAS,
        "ativa": True,
    },
    {
        "nome": "Portal Nacional NFS-e — Padrão Nacional e Reforma Tributária",
        "tipo_dado": "Notas_Tecnicas",
        "url": "https://www.gov.br/nfse/pt-br",
        "intervalo_horas": INTERVALO_VERIFICACAO_HORAS,
        "ativa": True,
    },
    {
        "nome": "Receita Federal — Legislação Tributária (LC 214/2025 e Regulamentação)",
        "tipo_dado": "Dados_Abertos",
        "url": "https://www.gov.br/receitafederal/pt-br/acesso-a-informacao/legislacao",
        "intervalo_horas": INTERVALO_VERIFICACAO_HORAS,
        "ativa": True,
    },
]

_CACHE_VERIFICACAO_IBSCBS: Dict[str, Dict[str, Any]] = {}
_CACHE_VERIFICACAO_LOCK = threading.Lock()


def deve_verificar_fonte_ibscbs(
    ultima_verificacao: Optional[datetime],
    intervalo_horas: int = INTERVALO_VERIFICACAO_HORAS,
    agora: Optional[datetime] = None,
) -> bool:
    limite_h = max(1, int(intervalo_horas or INTERVALO_VERIFICACAO_HORAS))
    if ultima_verificacao is None:
        return True
    ref_agora = agora or _utcnow()
    if getattr(ultima_verificacao, "tzinfo", None) is not None:
        ultima_verificacao = ultima_verificacao.astimezone(timezone.utc).replace(tzinfo=None)
    if getattr(ref_agora, "tzinfo", None) is not None:
        ref_agora = ref_agora.astimezone(timezone.utc).replace(tzinfo=None)
    decorrido_seg = (ref_agora - ultima_verificacao).total_seconds()
    return decorrido_seg >= (limite_h * 3600)


def verificar_url_ibscbs_com_cache(
    url: str,
    ultima_verificacao: Optional[datetime] = None,
    intervalo_horas: int = INTERVALO_VERIFICACAO_HORAS,
    timeout_seg: int = TIMEOUT_VERIFICACAO_SEG,
    forcar: bool = False,
) -> Dict[str, Any]:
    url_limpa = (url or "").strip()
    limite_h = max(1, int(intervalo_horas or INTERVALO_VERIFICACAO_HORAS))
    timeout_efetivo = max(2, min(int(timeout_seg or TIMEOUT_VERIFICACAO_SEG), 10))
    agora = _utcnow()

    with _CACHE_VERIFICACAO_LOCK:
        cached = dict(_CACHE_VERIFICACAO_IBSCBS[url_limpa]) if url_limpa in _CACHE_VERIFICACAO_IBSCBS else None

    if not forcar and not deve_verificar_fonte_ibscbs(ultima_verificacao, limite_h, agora):
        if cached:
            return {**cached, "cache_hit": True, "executou_rede": False, "verificado_em": agora}
        return {
            "ok": False,
            "status": "AGUARDANDO_JANELA_48H",
            "mensagem": f"Verificação automática configurada a cada {limite_h}h; aguardando próxima janela.",
            "registros": [],
            "resumo_bruto": "",
            "cache_hit": False,
            "executou_rede": False,
            "verificado_em": agora,
        }

    if not forcar and cached and isinstance(cached.get("verificado_em"), datetime):
        if not deve_verificar_fonte_ibscbs(cached["verificado_em"], limite_h, agora):
            return {**cached, "cache_hit": True, "executou_rede": False, "verificado_em": agora}

    if not url_limpa.lower().startswith(("https://", "http://")):
        return {
            "ok": False,
            "status": "URL_INVALIDA",
            "mensagem": "URL inválida (deve iniciar com http:// ou https://).",
            "registros": [],
            "resumo_bruto": "",
            "cache_hit": False,
            "executou_rede": False,
            "verificado_em": agora,
        }

    try:
        req = urllib.request.Request(
            url_limpa,
            headers={
                "User-Agent": "GADFISCAL-IBSCBS-Monitor-48h/4.18",
                "Accept": "application/json, text/csv, text/html, application/xhtml+xml, */*",
            },
        )
        with urllib.request.urlopen(req, timeout=timeout_efetivo) as resp:
            raw_bytes = resp.read(131072)
            code = getattr(resp, "status", 200)
        texto = raw_bytes.decode("utf-8-sig", errors="replace").strip()
        registros: List[Dict[str, Any]] = []
        try:
            parsed = json.loads(texto)
            itens = parsed if isinstance(parsed, list) else (
                parsed.get("dados")
                or parsed.get("items")
                or parsed.get("itens")
                or parsed.get("classificacoes")
                or ([parsed] if isinstance(parsed, dict) else [])
            )
            if isinstance(itens, list):
                for row in itens[:200]:
                    if isinstance(row, dict):
                        cod = row.get("cClassTrib") or row.get("c_class_trib") or row.get("codigo") or ""
                        cst = row.get("CST") or row.get("cst") or row.get("cst_ibscbs") or ""
                        desc = row.get("descricao") or row.get("denominacao") or row.get("nome") or ""
                        if cod or cst or desc:
                            registros.append(
                                {
                                    "codigo": str(cod).strip(),
                                    "cst": str(cst).strip(),
                                    "descricao": str(desc).strip()[:300],
                                    "origem": url_limpa,
                                }
                            )
        except Exception:
            pass

        resultado = {
            "ok": True,
            "status": f"HTTP_{code}",
            "mensagem": f"Verificação OK ({code}) — {len(registros)} registro(s) estruturado(s) (janela {limite_h}h).",
            "registros": registros,
            "resumo_bruto": texto[:1500],
            "cache_hit": False,
            "executou_rede": True,
            "verificado_em": agora,
        }
    except urllib.error.HTTPError as e:
        resultado = {
            "ok": False,
            "status": f"HTTP_{e.code}",
            "mensagem": f"Portal respondeu HTTP {e.code} (janela {limite_h}h; cache/regras locais preservados).",
            "registros": [],
            "resumo_bruto": "",
            "cache_hit": False,
            "executou_rede": True,
            "verificado_em": agora,
        }
    except urllib.error.URLError as e:
        resultado = {
            "ok": False,
            "status": "INDISPONIVEL_OU_BLOQUEADO",
            "mensagem": f"Sem acesso direto no momento ({e.reason}) — janela {limite_h}h; cache/regras locais preservados.",
            "registros": [],
            "resumo_bruto": "",
            "cache_hit": False,
            "executou_rede": True,
            "verificado_em": agora,
        }
    except Exception as e:
        resultado = {
            "ok": False,
            "status": "TIMEOUT_OU_ERRO",
            "mensagem": f"Verificação interrompida com segurança ({e}) — janela {limite_h}h; sem travar a interface.",
            "registros": [],
            "resumo_bruto": "",
            "cache_hit": False,
            "executou_rede": True,
            "verificado_em": agora,
        }

    with _CACHE_VERIFICACAO_LOCK:
        _CACHE_VERIFICACAO_IBSCBS[url_limpa] = dict(resultado)
    return resultado


def executar_verificacao_automatica_48h(
    fontes: Optional[List[Dict[str, Any]]] = None,
    intervalo_horas: int = INTERVALO_VERIFICACAO_HORAS,
    timeout_seg: int = TIMEOUT_VERIFICACAO_SEG,
    forcar: bool = False,
) -> Dict[str, Any]:
    lista_fontes = fontes if fontes is not None else URLS_PADRAO_IBSCBS
    limite_h = max(1, int(intervalo_horas or INTERVALO_VERIFICACAO_HORAS))
    detalhes: List[Dict[str, Any]] = []
    executadas = 0
    ignoradas_janela = 0

    for fnt in lista_fontes:
        if fnt.get("ativa", True) is False:
            continue
        url = str(fnt.get("url") or fnt.get("url_endpoint") or "").strip()
        nome = str(fnt.get("nome") or fnt.get("nome_fonte") or url).strip()
        ult_ver = fnt.get("ultima_verificacao") or fnt.get("ultima_sync_em")
        f_int = int(fnt.get("intervalo_horas") or limite_h)

        res = verificar_url_ibscbs_com_cache(
            url=url,
            ultima_verificacao=ult_ver,
            intervalo_horas=f_int,
            timeout_seg=timeout_seg,
            forcar=forcar,
        )
        if res.get("executou_rede"):
            executadas += 1
        elif res.get("status") == "AGUARDANDO_JANELA_48H":
            ignoradas_janela += 1

        detalhes.append(
            {
                "id": fnt.get("id"),
                "nome": nome,
                "url": url,
                "intervalo_horas": f_int,
                "ok": bool(res.get("ok")),
                "status": res.get("status", ""),
                "mensagem": res.get("mensagem", ""),
                "executou_rede": bool(res.get("executou_rede")),
                "cache_hit": bool(res.get("cache_hit")),
                "verificado_em": res.get("verificado_em"),
            }
        )

    return {
        "intervalo_horas": limite_h,
        "executadas": executadas,
        "ignoradas_janela": ignoradas_janela,
        "detalhes": detalhes,
    }
