from datetime import datetime, timezone
from decimal import Decimal, ROUND_HALF_UP
import csv
import hashlib
import io
import json
import re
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

INTERVALO_VERIFICACAO_HORAS: int = 48
TIMEOUT_VERIFICACAO_SEG: int = 5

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

URLS_PADRAO_IBSCBS: List[Dict[str, Any]] = [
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
        "nome": "Calculadora de Tributos sobre Consumo — Reforma Tributária (Gov.br)",
        "tipo_dado": "cClassTrib",
        "url": "https://consumo.tributos.gov.br/servico/calcular-tributos-consumo",
        "intervalo_horas": INTERVALO_VERIFICACAO_HORAS,
        "ativa": True,
    },
    {
        "nome": "Documentos e Notas Técnicas NF-e / RTC (Fazenda)",
        "tipo_dado": "Notas_Tecnicas",
        "url": "https://www.nfe.fazenda.gov.br/portal/listaConteudo.aspx?tipoConteudo=04BIflQt1aY=",
        "intervalo_horas": INTERVALO_VERIFICACAO_HORAS,
        "ativa": True,
    },
]

_CACHE_VERIFICACAO_IBSCBS: Dict[str, Dict[str, Any]] = {}


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _normalizar_dt_naive(dt_val: Any) -> Optional[datetime]:
    if dt_val is None:
        return None
    if isinstance(dt_val, datetime):
        if dt_val.tzinfo is not None:
            return dt_val.astimezone(timezone.utc).replace(tzinfo=None)
        return dt_val
    if isinstance(dt_val, str):
        s = dt_val.strip()
        if not s:
            return None
        try:
            parsed = datetime.fromisoformat(s)
            if parsed.tzinfo is not None:
                return parsed.astimezone(timezone.utc).replace(tzinfo=None)
            return parsed
        except Exception:
            return None
    return None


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
            if isinstance(val, float) and (val != val or val in (float("inf"), float("-inf"))):
                return default
            d = Decimal(str(val))
            return d if d.is_finite() else default
        except Exception:
            return default
    s = str(val).strip()
    if not s or s.lower() in {"nan", "none", "null"}:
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

    cnpj_alvo = somente_digitos(cnpj_emit)
    crt_alvo = somente_digitos(crt_emit)
    cfop_alvo = somente_digitos(cfop)
    ncm_alvo = somente_digitos(ncm)

    for r in ativas:
        r_cnpj = somente_digitos(getattr(r, "cnpj_emitente", ""))
        r_crt = somente_digitos(getattr(r, "crt_emitente", ""))
        r_cfop = somente_digitos(getattr(r, "cfop", ""))
        r_ncm = somente_digitos(getattr(r, "ncm_prefixo", ""))

        if r_cnpj and r_cnpj != cnpj_alvo:
            continue
        if r_crt and r_crt != crt_alvo:
            continue
        if r_cfop and r_cfop != cfop_alvo:
            continue
        if r_ncm and not ncm_alvo.startswith(r_ncm):
            continue

        if _es_regra_generica_padrao(r):
            if regra_generica_fallback is None:
                regra_generica_fallback = r
        else:
            return r

    return regra_generica_fallback


def _normalizar_data_iso(val: str) -> str:
    s = (val or "").strip()
    if not s:
        return ""
    m_br = re.match(r"^(\d{2})/(\d{2})/(\d{4})$", s)
    if m_br:
        return f"{m_br.group(3)}-{m_br.group(2)}-{m_br.group(1)}"
    dig = somente_digitos(s)
    if len(dig) == 8:
        return f"{dig[:4]}-{dig[4:6]}-{dig[6:8]}"
    if len(dig) == 6:
        return f"{dig[:4]}-{dig[4:6]}-01"
    m_iso = re.match(r"^(\d{4}-\d{2}-\d{2})", s)
    if m_iso:
        return m_iso.group(1)
    m_ym = re.match(r"^(\d{4}-\d{2})$", s)
    if m_ym:
        return f"{m_ym.group(1)}-01"
    return s


def _competencia_na_vigencia(competencia: str, ini: str, fim: str) -> bool:
    comp_norm = _normalizar_data_iso(competencia)
    if not comp_norm:
        return True
    ini_s = _normalizar_data_iso(ini)
    fim_s = _normalizar_data_iso(fim)
    if ini_s and comp_norm < ini_s:
        return False
    if fim_s and comp_norm > fim_s:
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


def avaliar_classificacao_item_ibs_cbs(
    cst_ibscbs: str,
    c_class_trib: str,
    competencia: str = "",
    tabela_custom: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    cst_limpo = re.sub(r"[^A-Za-z0-9]", "", str(cst_ibscbs or "").strip())
    cod_limpo = re.sub(r"[^A-Za-z0-9]", "", str(c_class_trib or "").strip()).upper()
    if not (cst_limpo or cod_limpo):
        return {
            "status_class": "NAO_INFORMADO",
            "valida": True,
            "classificacao": None,
            "motivo": "",
        }

    reg_by_cod = (
        consultar_classificacao_ibs_cbs(
            c_class_trib=cod_limpo,
            cst_ibscbs="",
            competencia=competencia,
            tabela_custom=tabela_custom,
        )
        if cod_limpo
        else None
    )
    reg_by_cst = (
        consultar_classificacao_ibs_cbs(
            c_class_trib="",
            cst_ibscbs=cst_limpo,
            competencia=competencia,
            tabela_custom=tabela_custom,
        )
        if cst_limpo
        else None
    )

    if cod_limpo and not reg_by_cod:
        return {
            "status_class": "CCLASS_DESCONHECIDO",
            "valida": False,
            "classificacao": reg_by_cst,
            "motivo": f"cClassTrib '{cod_limpo}' não encontrado ou fora de vigência para '{competencia or 'atual'}'",
        }

    if reg_by_cod and cst_limpo:
        cst_esp = re.sub(r"[^A-Za-z0-9]", "", str(reg_by_cod.get("cst", "")).strip())
        if cst_esp and cst_esp != cst_limpo:
            return {
                "status_class": "CST_CCLASS_INCOMPATIVEL",
                "valida": False,
                "classificacao": reg_by_cod,
                "motivo": f"CST IBS/CBS '{cst_limpo}' incompatível com cClassTrib '{cod_limpo}' (esperado CST '{cst_esp}')",
            }

    if cst_limpo and not cod_limpo and not reg_by_cst:
        return {
            "status_class": "CST_DESCONHECIDO",
            "valida": False,
            "classificacao": None,
            "motivo": f"CST IBS/CBS '{cst_limpo}' não reconhecido na tabela de referência",
        }

    return {
        "status_class": "VALIDA",
        "valida": True,
        "classificacao": reg_by_cod or reg_by_cst,
        "motivo": "",
    }


def explicar_diferencas_documento(
    doc: Any,
    itens_doc: List[Any],
    regras: Optional[List[Any]] = None,
) -> List[Dict[str, str]]:
    explicacoes: List[Dict[str, str]] = []
    regras_ativas = regras or []

    for it in itens_doc or []:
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
        v_xml_tot = q2(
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


def parsear_xml_nfe(
    xml_bytes: bytes,
    regras: List[Any],
    tabela_class_trib: Optional[List[Dict[str, Any]]] = None,
) -> Optional[Dict[str, Any]]:
    if not xml_bytes:
        return None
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

    v_prod_tot = q2(_decimal_of(icms_tot, "vProd") or ZERO)
    v_pis_tot = q2(_decimal_of(icms_tot, "vPIS") or ZERO)
    v_cofins_tot = q2(_decimal_of(icms_tot, "vCOFINS") or ZERO)
    v_nf_tot = q2(_decimal_of(icms_tot, "vNF") or ZERO)

    v_ibs_uf_doc = q2(_decimal_of(_find_descendant(ibscbs_tot, "gIBSUF"), "vIBSUF") or ZERO)
    v_ibs_mun_doc = q2(_decimal_of(_find_descendant(ibscbs_tot, "gIBSMun"), "vIBSMun") or ZERO)
    v_cbs_doc = q2(_decimal_of(_find_descendant(ibscbs_tot, "gCBS"), "vCBS") or ZERO)

    itens_out: List[Dict[str, Any]] = []
    divergencias_doc: List[str] = []
    ibs_cbs_esp_doc = ZERO
    ibs_cbs_xml_itens = ZERO

    for idx, det in enumerate(_find_children(inf_nfe, "det"), start=1):
        n_item = det.attrib.get("nItem") or str(idx)
        prod = _find_child(det, "prod")
        imposto = _find_child(det, "imposto")

        c_prod = _text_of(prod, "cProd")
        x_prod = _text_of(prod, "xProd")
        ncm = somente_digitos(_text_of(prod, "NCM"))
        cfop = somente_digitos(_text_of(prod, "CFOP"))
        v_bruto = q2(_decimal_of(prod, "vProd") or ZERO)

        pis_elem = _find_child(imposto, "PIS")
        pis_sub = next((ch for ch in pis_elem), None) if pis_elem is not None else None
        cst_pis = _text_of(pis_sub, "CST")
        aliq_pis_x = q2(_decimal_of(pis_sub, "pPIS") or ZERO)
        v_pis_x = q2(_decimal_of(pis_sub, "vPIS") or ZERO)

        cofins_elem = _find_child(imposto, "COFINS")
        cofins_sub = next((ch for ch in cofins_elem), None) if cofins_elem is not None else None
        cst_cofins = _text_of(cofins_sub, "CST")
        aliq_cofins_x = q2(_decimal_of(cofins_sub, "pCOFINS") or ZERO)
        v_cofins_x = q2(_decimal_of(cofins_sub, "vCOFINS") or ZERO)

        ibscbs_elem = _find_descendant(imposto, "IBSCBS") or _find_descendant(imposto, "gIBSCBS")
        cst_ibs = _text_of(ibscbs_elem, "CST")
        c_class = _text_of(ibscbs_elem, "cClassTrib")
        aliq_ibs_uf_x = q2(_decimal_of(_find_descendant(ibscbs_elem, "gIBSUF"), "pIBSUF") or ZERO)
        v_ibs_uf_x = q2(_decimal_of(_find_descendant(ibscbs_elem, "gIBSUF"), "vIBSUF") or ZERO)
        v_ibs_mun_x = q2(_decimal_of(_find_descendant(ibscbs_elem, "gIBSMun"), "vIBSMun") or ZERO)
        aliq_cbs_x = q2(_decimal_of(_find_descendant(ibscbs_elem, "gCBS"), "pCBS") or ZERO)
        v_cbs_x = q2(_decimal_of(_find_descendant(ibscbs_elem, "gCBS"), "vCBS") or ZERO)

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
        ibs_cbs_xml_itens = q2(ibs_cbs_xml_itens + v_ibs_uf_x + v_ibs_mun_x + v_cbs_x)

        motivos_it: List[str] = []
        av_class_item = avaliar_classificacao_item_ibs_cbs(
            cst_ibscbs=cst_ibs,
            c_class_trib=c_class,
            competencia=comp,
            tabela_custom=tabela_class_trib,
        )
        if not av_class_item["valida"] and av_class_item.get("motivo"):
            motivos_it.append(av_class_item["motivo"])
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
        detalhe_it = f"Item {n_item} ({c_prod or ncm or '--'}): " + " | ".join(motivos_it) if motivos_it else ""
        if detalhe_it:
            divergencias_doc.append(detalhe_it)

        itens_out.append(
            {
                "n_item": n_item,
                "codigo_produto": c_prod,
                "descricao": x_prod,
                "ncm": ncm,
                "cfop": cfop,
                "valor_bruto": float(v_bruto),
                "base_calculo_esperada": float(v_bruto),
                "cst_pis": cst_pis,
                "aliq_pis_xml": float(aliq_pis_x),
                "valor_pis_xml": float(v_pis_x),
                "valor_pis_esperado": float(v_pis_e),
                "cst_cofins": cst_cofins,
                "aliq_cofins_xml": float(aliq_cofins_x),
                "valor_cofins_xml": float(v_cofins_x),
                "valor_cofins_esperado": float(v_cof_e),
                "cst_ibscbs": cst_ibs,
                "c_class_trib": c_class,
                "aliq_ibs_uf_xml": float(aliq_ibs_uf_x),
                "valor_ibs_uf_xml": float(v_ibs_uf_x),
                "valor_ibs_uf_esperado": float(v_ibs_uf_e),
                "valor_ibs_mun_xml": float(v_ibs_mun_x),
                "valor_ibs_mun_esperado": float(v_ibs_mun_e),
                "aliq_cbs_xml": float(aliq_cbs_x),
                "valor_cbs_xml": float(v_cbs_x),
                "valor_cbs_esperado": float(v_cbs_e),
                "status_item": status_it,
                "detalhe_divergencia": detalhe_it,
            }
        )

    ibs_cbs_xml_doc = q2(v_ibs_uf_doc + v_ibs_mun_doc + v_cbs_doc)
    if ibs_cbs_xml_doc == ZERO and itens_out:
        ibs_cbs_xml_doc = ibs_cbs_xml_itens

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
        "valor_produtos": float(v_prod_tot),
        "valor_pis": float(v_pis_tot),
        "valor_cofins": float(v_cofins_tot),
        "valor_ibs_uf": float(v_ibs_uf_doc),
        "valor_ibs_mun": float(v_ibs_mun_doc),
        "valor_cbs": float(v_cbs_doc),
        "valor_total_nf": float(v_nf_tot),
        "valor_ibs_cbs_esperado": float(ibs_cbs_esp_doc),
        "diferenca_ibs_cbs": float(q2(ibs_cbs_xml_doc - ibs_cbs_esp_doc)),
        "status_auditoria": status_doc,
        "qtd_divergencias": len(divergencias_doc),
        "resumo_auditoria": resumo_doc,
        "xml_raw": texto_xml,
        "itens": itens_out,
    }


def parsear_sped_efd_contribuicoes(txt_bytes: bytes) -> Dict[str, Any]:
    texto = (txt_bytes or b"").decode("latin-1", errors="replace")
    cnpj_0000 = ""
    nome_0000 = ""
    comp_0000 = ""
    cred_pis_m200 = ZERO
    cred_cofins_m600 = ZERO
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
            cred_cofins_m600 = q2(
                cred_cofins_m600
                + to_decimal(partes[12] if len(partes) > 12 else (partes[2] if len(partes) > 2 else 0), ZERO)
            )

    return {
        "cnpj": cnpj_0000,
        "nome_empresa": nome_0000,
        "competencia": comp_0000,
        "credito_pis_sped": float(cred_pis_m200),
        "credito_cofins_sped": float(cred_cofins_m600),
        "qtd_c100": qtd_c100,
        "valor_c100": float(valor_c100),
    }


def extrair_xmls_upload(uploaded_files: List[Any]) -> List[Tuple[str, bytes]]:
    extraidos: List[Tuple[str, bytes]] = []

    def _ler_zip(nome_z: str, zbytes: bytes, profundidade: int = 0) -> None:
        if profundidade > 3:
            return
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
                        _ler_zip(f"{nome_z}::{fname}", data, profundidade + 1)
        except zipfile.BadZipFile:
            pass

    for up in uploaded_files or []:
        nome = getattr(up, "name", "arquivo")
        dados = up.getvalue() if hasattr(up, "getvalue") else (up.read() if hasattr(up, "read") else b"")
        if not dados:
            continue
        if nome.lower().endswith(".xml"):
            extraidos.append((nome, dados))
        elif nome.lower().endswith(".zip"):
            _ler_zip(nome, dados)
    return extraidos


def _filtrar_campos_modelo(model_cls: Any, payload: Dict[str, Any]) -> Dict[str, Any]:
    cols = getattr(getattr(model_cls, "__table__", None), "columns", None)
    if not cols:
        return payload
    nomes_validos = {c.name for c in cols}
    return {k: v for k, v in payload.items() if k in nomes_validos}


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
        if doc_ctx and doc_ctx not in {emit_doc, dest_doc}:
            ignorados_contexto += 1
            continue
        docs_validos.append(d)

    db = session_factory()
    try:
        comps_doc = sorted({d["competencia"] for d in docs_validos if d.get("competencia")})
        chaves_ordenadas = sorted(str(d.get("chave_acesso") or "") for d in docs_validos if d.get("chave_acesso"))
        assinatura_lote = hashlib.sha256(
            f"{escritorio_id}:{nome_lote}:{doc_ctx}:{','.join(chaves_ordenadas)}".encode("utf-8")
        ).hexdigest()

        total_itens_lote = sum(len(d.get("itens", [])) for d in docs_validos)
        total_div_lote = sum(int(d.get("qtd_divergencias", 0) or 0) for d in docs_validos)
        valor_tot_lote = ZERO
        for d in docs_validos:
            valor_tot_lote = q2(valor_tot_lote + to_decimal(d.get("valor_total_nf", 0), ZERO))

        lote_existente = (
            db.query(lote_model)
            .filter(
                lote_model.escritorio_id == escritorio_id,
                lote_model.hash_lote == assinatura_lote,
            )
            .order_by(lote_model.id.desc())
            .first()
        )

        inseridos = 0
        atualizados = 0
        lote_payload_base = {
            "escritorio_id": escritorio_id,
            "usuario_id": usuario_id,
            "nome_arquivo": (nome_lote or "lote")[:255],
            "hash_lote": assinatura_lote,
            "competencia_alvo": comps_doc[0] if len(comps_doc) == 1 else None,
            "total_arquivos_xml": len(docs_validos),
            "total_documentos": len(docs_validos),
            "total_itens": total_itens_lote,
            "total_divergencias": total_div_lote,
            "valor_total_nf": float(valor_tot_lote),
            "status": "CONCLUIDO",
        }

        if lote_existente and docs_validos:
            lote = lote_existente
            for k, v in _filtrar_campos_modelo(lote_model, lote_payload_base).items():
                setattr(lote, k, v)
        else:
            lote = lote_model(**_filtrar_campos_modelo(lote_model, lote_payload_base))
            db.add(lote)
            db.flush()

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
                    **_filtrar_campos_modelo(
                        documento_model,
                        {
                            "escritorio_id": escritorio_id,
                            "usuario_id": usuario_id,
                            "chave_acesso": d["chave_acesso"],
                        },
                    )
                )
                db.add(doc_orm)
                db.flush()
                inseridos += 1

            doc_campos = _filtrar_campos_modelo(
                documento_model,
                {
                    "usuario_id": usuario_id,
                    "lote_id": lote.id,
                    "numero_nf": d.get("numero_nf", ""),
                    "serie_nf": d.get("serie_nf", ""),
                    "data_emissao": d.get("data_emissao"),
                    "competencia": d.get("competencia", ""),
                    "cnpj_emitente": d.get("cnpj_emitente", ""),
                    "nome_emitente": d.get("nome_emitente", ""),
                    "uf_emitente": d.get("uf_emitente", ""),
                    "crt_emitente": d.get("crt_emitente", ""),
                    "uf_destinatario": d.get("uf_destinatario", ""),
                    "valor_produtos": d.get("valor_produtos", 0.0),
                    "valor_pis": d.get("valor_pis", 0.0),
                    "valor_cofins": d.get("valor_cofins", 0.0),
                    "valor_ibs_uf": d.get("valor_ibs_uf", 0.0),
                    "valor_ibs_mun": d.get("valor_ibs_mun", 0.0),
                    "valor_cbs": d.get("valor_cbs", 0.0),
                    "valor_total_nf": d.get("valor_total_nf", 0.0),
                    "valor_ibs_cbs_esperado": d.get("valor_ibs_cbs_esperado", 0.0),
                    "diferenca_ibs_cbs": d.get("diferenca_ibs_cbs", 0.0),
                    "status_auditoria": d.get("status_auditoria", ""),
                    "qtd_divergencias": d.get("qtd_divergencias", 0),
                    "resumo_auditoria": d.get("resumo_auditoria", ""),
                    "xml_raw": d.get("xml_raw", ""),
                },
            )
            for k, v in doc_campos.items():
                setattr(doc_orm, k, v)

            for it in d.get("itens", []):
                item_campos = _filtrar_campos_modelo(
                    item_model,
                    {
                        "escritorio_id": escritorio_id,
                        "documento_id": doc_orm.id,
                        "usuario_id": usuario_id,
                        **it,
                    },
                )
                db.add(item_model(**item_campos))

        db.commit()
        return {
            "lote_id": getattr(lote, "id", None),
            "inseridos": inseridos,
            "atualizados": atualizados,
            "ignorados": ignorados_contexto,
            "competencias": comps_doc,
            "lote_reaproveitado": bool(lote_existente and docs_validos),
        }
    except Exception:
        db.rollback()
        raise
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
            query = query.filter(documento_model.cnpj_emitente == doc_alvo)

        docs = query.all()
        alterados = 0
        bloqueios: List[str] = []
        cache_passaporte: Dict[str, Dict[str, Any]] = {}

        for d in docs:
            xml_raw_val = getattr(d, "xml_raw", None)
            if not xml_raw_val:
                continue
            cnpj_doc = somente_digitos(getattr(d, "cnpj_emitente", "")) or doc_alvo
            if verificar_passaporte_fn and licenca_model is not None:
                chave_cache = f"{escritorio_id}:{cnpj_doc}"
                if chave_cache not in cache_passaporte:
                    cache_passaporte[chave_cache] = verificar_passaporte_fn(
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
                check_p = cache_passaporte[chave_cache] or {}
                if not check_p.get("permitido_operar", True):
                    bloqueios.append(check_p.get("motivo", "Acesso bloqueado por licença/passaporte."))
                    continue

            xml_bytes = xml_raw_val.encode("utf-8") if isinstance(xml_raw_val, str) else bytes(xml_raw_val)
            p = parsear_xml_nfe(xml_bytes, regras, tabela_class_trib=tabela_class_trib)
            if not p:
                continue

            campos_atualizaveis = _filtrar_campos_modelo(
                documento_model,
                {
                    "numero_nf": p.get("numero_nf", getattr(d, "numero_nf", "")),
                    "serie_nf": p.get("serie_nf", getattr(d, "serie_nf", "")),
                    "data_emissao": p.get("data_emissao", getattr(d, "data_emissao", None)),
                    "competencia": p.get("competencia", getattr(d, "competencia", "")),
                    "cnpj_emitente": p.get("cnpj_emitente", getattr(d, "cnpj_emitente", "")),
                    "nome_emitente": p.get("nome_emitente", getattr(d, "nome_emitente", "")),
                    "uf_emitente": p.get("uf_emitente", getattr(d, "uf_emitente", "")),
                    "crt_emitente": p.get("crt_emitente", getattr(d, "crt_emitente", "")),
                    "uf_destinatario": p.get("uf_destinatario", getattr(d, "uf_destinatario", "")),
                    "valor_produtos": p.get("valor_produtos", getattr(d, "valor_produtos", 0.0)),
                    "valor_pis": p.get("valor_pis", getattr(d, "valor_pis", 0.0)),
                    "valor_cofins": p.get("valor_cofins", getattr(d, "valor_cofins", 0.0)),
                    "valor_ibs_uf": p.get("valor_ibs_uf", getattr(d, "valor_ibs_uf", 0.0)),
                    "valor_ibs_mun": p.get("valor_ibs_mun", getattr(d, "valor_ibs_mun", 0.0)),
                    "valor_cbs": p.get("valor_cbs", getattr(d, "valor_cbs", 0.0)),
                    "valor_total_nf": p.get("valor_total_nf", getattr(d, "valor_total_nf", 0.0)),
                    "valor_ibs_cbs_esperado": p["valor_ibs_cbs_esperado"],
                    "diferenca_ibs_cbs": p["diferenca_ibs_cbs"],
                    "status_auditoria": p["status_auditoria"],
                    "qtd_divergencias": p["qtd_divergencias"],
                    "resumo_auditoria": p["resumo_auditoria"],
                },
            )
            for k, v in campos_atualizaveis.items():
                setattr(d, k, v)

            db.query(item_model).filter(item_model.documento_id == d.id).delete(synchronize_session=False)
            for it in p.get("itens", []):
                item_campos = _filtrar_campos_modelo(
                    item_model,
                    {
                        "escritorio_id": escritorio_id,
                        "documento_id": d.id,
                        "usuario_id": usuario_id,
                        **it,
                    },
                )
                db.add(item_model(**item_campos))
            alterados += 1

        db.commit()
        return alterados, list(dict.fromkeys(bloqueios))
    except Exception:
        db.rollback()
        raise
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
    except Exception:
        db.rollback()
        raise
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
    except Exception:
        db.rollback()
        raise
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
            v_pis_x = q2(to_decimal(it.get("valor_pis_xml", 0.0), ZERO))
            v_pis_e = q2(to_decimal(it.get("valor_pis_esperado", 0.0), ZERO))
            v_cof_x = q2(to_decimal(it.get("valor_cofins_xml", 0.0), ZERO))
            v_cof_e = q2(to_decimal(it.get("valor_cofins_esperado", 0.0), ZERO))
            dif_pis = q2(v_pis_x - v_pis_e)
            dif_cof = q2(v_cof_x - v_cof_e)

            v_ibs_uf_x = q2(to_decimal(it.get("valor_ibs_uf_xml", 0.0), ZERO))
            v_ibs_uf_e = q2(to_decimal(it.get("valor_ibs_uf_esperado", 0.0), ZERO))
            v_ibs_mun_x = q2(to_decimal(it.get("valor_ibs_mun_xml", 0.0), ZERO))
            v_ibs_mun_e = q2(to_decimal(it.get("valor_ibs_mun_esperado", 0.0), ZERO))
            v_cbs_x = q2(to_decimal(it.get("valor_cbs_xml", 0.0), ZERO))
            v_cbs_e = q2(to_decimal(it.get("valor_cbs_esperado", 0.0), ZERO))

            dif_ibs = q2((v_ibs_uf_x - v_ibs_uf_e) + (v_ibs_mun_x - v_ibs_mun_e))
            dif_cbs = q2(v_cbs_x - v_cbs_e)

            impacto = q2(abs(dif_pis) + abs(dif_cof) + abs(dif_ibs) + abs(dif_cbs))

            motivos: List[str] = []
            if abs(dif_pis) > tol or (v_pis_e == ZERO and v_pis_x > ZERO):
                motivos.append("PIS")
            if abs(dif_cof) > tol or (v_cof_e == ZERO and v_cof_x > ZERO):
                motivos.append("COFINS")
            if abs(dif_ibs) > tol or ((v_ibs_uf_e + v_ibs_mun_e) == ZERO and (v_ibs_uf_x + v_ibs_mun_x) > ZERO):
                motivos.append("IBS")
            if abs(dif_cbs) > tol or (v_cbs_e == ZERO and v_cbs_x > ZERO):
                motivos.append("CBS")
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
                    "Dif. IBS/CBS (R$)": ZERO,
                    "Impacto Total (R$)": ZERO,
                }
            g = grupos[chave]
            g["Qtd. Ocorrências"] += 1
            g["Dif. PIS (R$)"] = q2(g["Dif. PIS (R$)"] + dif_pis)
            g["Dif. COFINS (R$)"] = q2(g["Dif. COFINS (R$)"] + dif_cof)
            g["Dif. IBS/CBS (R$)"] = q2(g["Dif. IBS/CBS (R$)"] + dif_ibs + dif_cbs)
            g["Impacto Total (R$)"] = q2(g["Impacto Total (R$)"] + impacto)

    df_agrup = (
        pd.DataFrame(
            [
                {
                    **{k: v for k, v in val.items() if not isinstance(v, Decimal)},
                    "Dif. PIS (R$)": float(val["Dif. PIS (R$)"]),
                    "Dif. COFINS (R$)": float(val["Dif. COFINS (R$)"]),
                    "Dif. IBS/CBS (R$)": float(val["Dif. IBS/CBS (R$)"]),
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
            df_cruz["Abs. Dif. (R$)"] = df_cruz["Dif. (SPED - XML)"].apply(lambda x: abs(float(q2(to_decimal(x, ZERO)))))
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
    impacto_total = ZERO
    if "impacto_rs" in df_pendencias.columns:
        for v in df_pendencias["impacto_rs"].tolist():
            impacto_total = q2(impacto_total + to_decimal(v, ZERO))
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


def sincronizar_fonte_tributaria_url(
    url: str,
    timeout_seg: int = 8,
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
        with urllib.request.urlopen(req, timeout=max(2, min(int(timeout_seg or 8), 25))) as resp:
            raw_bytes = resp.read()
            code = getattr(resp, "status", 200)
        texto = raw_bytes.decode("utf-8-sig", errors="replace").strip()
        registros_extraidos: List[Dict[str, Any]] = []

        try:
            parsed_json = json.loads(texto)
            candidatos: List[Any] = []
            if isinstance(parsed_json, list):
                candidatos = parsed_json
            elif isinstance(parsed_json, dict):
                for chave_lista in ("dados", "items", "itens", "classificacoes", "resultados", "records"):
                    if isinstance(parsed_json.get(chave_lista), list):
                        candidatos = parsed_json[chave_lista]
                        break
                if not candidatos:
                    candidatos = [parsed_json]
            for row in candidatos:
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
                delim = ";" if linhas[0].count(";") >= linhas[0].count(",") else ","
                reader = csv.DictReader(io.StringIO(texto), delimiter=delim)
                for row in reader:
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


def deve_verificar_fonte_ibscbs(
    ultima_verificacao: Optional[datetime],
    intervalo_horas: int = INTERVALO_VERIFICACAO_HORAS,
    agora: Optional[datetime] = None,
) -> bool:
    limite_h = max(1, int(intervalo_horas or INTERVALO_VERIFICACAO_HORAS))
    ult_norm = _normalizar_dt_naive(ultima_verificacao)
    if ult_norm is None:
        return True
    ref_agora = _normalizar_dt_naive(agora) or _utcnow()
    decorrido_seg = (ref_agora - ult_norm).total_seconds()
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
    timeout_efetivo = max(2, min(int(timeout_seg or TIMEOUT_VERIFICACAO_SEG), 15))
    agora = _utcnow()

    cached = _CACHE_VERIFICACAO_IBSCBS.get(url_limpa)
    ult_cache = _normalizar_dt_naive(cached.get("verificado_em")) if cached else None
    ult_param = _normalizar_dt_naive(ultima_verificacao)

    if not forcar:
        if cached and ult_cache is not None and not deve_verificar_fonte_ibscbs(ult_cache, limite_h, agora):
            return {**cached, "cache_hit": True, "executou_rede": False, "verificado_em": agora}
        if ult_param is not None and not deve_verificar_fonte_ibscbs(ult_param, limite_h, agora):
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
            raw_bytes = resp.read(262144)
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

    _CACHE_VERIFICACAO_IBSCBS[url_limpa] = resultado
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
