from __future__ import annotations

import io
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from enum import Enum
from typing import Optional
from zoneinfo import ZoneInfo
import xml.etree.ElementTree as ET

import pandas as pd
import streamlit as st

TZ_SP = ZoneInfo("America/Sao_Paulo")
CENT = Decimal("0.01")

FINALIDADE_MAP: dict[str, str] = {
    "1": "1 - Normal",
    "2": "2 - Complementar",
    "3": "3 - Ajuste",
    "4": "4 - Devolucao",
}

REGIME_MAP: dict[str, str] = {
    "1": "Simples Nacional",
    "2": "Simples Nacional (Excesso Sublimite)",
    "3": "Regime Normal (Lucro Real / Presumido)",
}


class StatusTagXML(str, Enum):
    INFORMADO = "INFORMADO"
    INFORMADO_ZERO = "INFORMADO_ZERO"
    AUSENTE = "AUSENTE"
    INVALIDO = "INVALIDO"


class StatusComparacao(str, Enum):
    OK = "OK"
    OK_TOLERANCIA = "OK_TOLERANCIA"
    DIVERGENCIA = "DIVERGENCIA"
    AUSENTE_NO_XML = "AUSENTE_NO_XML"
    ZERO_NO_XML_COM_VALOR = "ZERO_NO_XML_COM_VALOR"
    VALOR_NO_XML_SEM_ESPERADO = "VALOR_NO_XML_SEM_ESPERADO"
    SEM_SIMULACAO = "SEM_SIMULACAO"
    INVALIDO_XML = "INVALIDO_XML"


@dataclass
class CampoTributoAuditado:
    valor_xml: Optional[Decimal] = None
    status_xml: StatusTagXML = StatusTagXML.AUSENTE
    valor_simulado: Optional[Decimal] = None
    origem_simulacao: Optional[str] = None
    diferenca: Optional[Decimal] = None
    tolerancia_aplicada: Decimal = Decimal("0.01")
    status_comparacao: StatusComparacao = StatusComparacao.SEM_SIMULACAO
    observacao: Optional[str] = None


@dataclass
class RegistroAuditoriaIBSCBS:
    chave_nfe: str
    numero_nfe: Optional[str] = None
    numero_item: Optional[int] = None
    dh_emi: Optional[datetime] = None
    competencia: Optional[str] = None
    uf_emitente: Optional[str] = None
    uf_destinatario: Optional[str] = None
    regime_emitente: Optional[str] = None
    regime_destinatario: Optional[str] = None
    tipo_operacao: Optional[str] = None
    status_documento: str = "PROCESSADO"
    finalidade_nfe: Optional[str] = None
    alerta_lote: Optional[str] = None

    base_calculo_xml: Optional[Decimal] = None
    base_calculo_calculada: Optional[Decimal] = None
    diferenca_base: Optional[Decimal] = None

    cbs: CampoTributoAuditado = field(default_factory=CampoTributoAuditado)
    ibs_uf: CampoTributoAuditado = field(default_factory=CampoTributoAuditado)
    ibs_mun: CampoTributoAuditado = field(default_factory=CampoTributoAuditado)
    ibs_total: CampoTributoAuditado = field(default_factory=CampoTributoAuditado)

    def to_flat_dict(self) -> dict:
        return {
            "chave_nfe": self.chave_nfe,
            "numero_nfe": self.numero_nfe,
            "numero_item": self.numero_item,
            "dh_emi": self.dh_emi.isoformat() if self.dh_emi else None,
            "competencia": self.competencia,
            "uf_emitente": self.uf_emitente,
            "uf_destinatario": self.uf_destinatario,
            "regime_emitente": self.regime_emitente,
            "regime_destinatario": self.regime_destinatario,
            "tipo_operacao": self.tipo_operacao,
            "status_documento": self.status_documento,
            "finalidade_nfe": self.finalidade_nfe,
            "alerta_lote": self.alerta_lote,
            "base_calculo_xml": self.base_calculo_xml,
            "base_calculo_calculada": self.base_calculo_calculada,
            "diferenca_base": self.diferenca_base,
            "cbs_xml": self.cbs.valor_xml,
            "cbs_status_xml": self.cbs.status_xml.value,
            "cbs_simulado": self.cbs.valor_simulado,
            "divergencia_cbs": self.cbs.diferenca,
            "cbs_status_comparacao": self.cbs.status_comparacao.value,
            "ibs_uf_xml": self.ibs_uf.valor_xml,
            "ibs_uf_status_xml": self.ibs_uf.status_xml.value,
            "ibs_uf_simulado": self.ibs_uf.valor_simulado,
            "divergencia_ibs_uf": self.ibs_uf.diferenca,
            "ibs_uf_status_comparacao": self.ibs_uf.status_comparacao.value,
            "ibs_mun_xml": self.ibs_mun.valor_xml,
            "ibs_mun_status_xml": self.ibs_mun.status_xml.value,
            "ibs_mun_simulado": self.ibs_mun.valor_simulado,
            "divergencia_ibs_mun": self.ibs_mun.diferenca,
            "ibs_mun_status_comparacao": self.ibs_mun.status_comparacao.value,
            "ibs_total_xml": self.ibs_total.valor_xml,
            "ibs_total_status_xml": self.ibs_total.status_xml.value,
            "ibs_total_simulado": self.ibs_total.valor_simulado,
            "divergencia_ibs_total": self.ibs_total.diferenca,
            "ibs_total_status_comparacao": self.ibs_total.status_comparacao.value,
        }


def r2(val: Decimal) -> Decimal:
    return val.quantize(CENT, rounding=ROUND_HALF_UP)


def parse_decimal_opcional(texto: Optional[str]) -> tuple[Optional[Decimal], StatusTagXML]:
    if texto is None:
        return None, StatusTagXML.AUSENTE
    limpo = texto.strip().replace(",", ".")
    if limpo == "":
        return None, StatusTagXML.AUSENTE
    try:
        val = Decimal(limpo)
    except InvalidOperation:
        return None, StatusTagXML.INVALIDO
    if val == Decimal("0"):
        return Decimal("0.00"), StatusTagXML.INFORMADO_ZERO
    return val, StatusTagXML.INFORMADO


def _local_name(tag: str) -> str:
    return tag.split("}", 1)[1] if "}" in tag else tag


def _find_first_text(root: ET.Element, path_names: list[str]) -> Optional[str]:
    curr: list[ET.Element] = [root]
    for name in path_names:
        nxt: list[ET.Element] = []
        for el in curr:
            for ch in el:
                if _local_name(ch.tag) == name:
                    nxt.append(ch)
        if not nxt:
            return None
        curr = nxt
    return curr[0].text


def _find_descendant_text(parent: ET.Element, target_names: set[str]) -> Optional[str]:
    for el in parent.iter():
        if _local_name(el.tag) in target_names and el.text is not None:
            return el.text
    return None


def parse_dh_emi(raw: Optional[str]) -> tuple[Optional[datetime], Optional[str]]:
    if not raw or not raw.strip():
        return None, None
    s = raw.strip()
    try:
        dt = datetime.fromisoformat(s)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=TZ_SP)
        dt_sp = dt.astimezone(TZ_SP)
        return dt_sp, dt_sp.strftime("%Y-%m")
    except ValueError:
        return None, None


def avaliar_componente_tributo(
    valor_xml: Optional[Decimal],
    status_xml: StatusTagXML,
    valor_simulado: Optional[Decimal],
    tolerancia: Decimal = Decimal("0.01"),
    origem_simulacao: Optional[str] = None,
) -> CampoTributoAuditado:
    zero = Decimal("0.00")

    if status_xml == StatusTagXML.INVALIDO:
        return CampoTributoAuditado(
            valor_xml=valor_xml,
            status_xml=status_xml,
            valor_simulado=valor_simulado,
            origem_simulacao=origem_simulacao,
            diferenca=None,
            tolerancia_aplicada=tolerancia,
            status_comparacao=StatusComparacao.INVALIDO_XML,
            observacao="Conteudo invalido no XML para conversao decimal.",
        )

    if status_xml == StatusTagXML.AUSENTE or valor_xml is None:
        status_comp = (
            StatusComparacao.SEM_SIMULACAO
            if valor_simulado is None
            else StatusComparacao.AUSENTE_NO_XML
        )
        obs = (
            "Tag ausente no XML e sem simulacao."
            if valor_simulado is None
            else f"Tag ausente no XML; simulacao aponta {valor_simulado}."
        )
        return CampoTributoAuditado(
            valor_xml=None,
            status_xml=StatusTagXML.AUSENTE,
            valor_simulado=valor_simulado,
            origem_simulacao=origem_simulacao,
            diferenca=None,
            tolerancia_aplicada=tolerancia,
            status_comparacao=status_comp,
            observacao=obs,
        )

    if valor_simulado is None:
        return CampoTributoAuditado(
            valor_xml=valor_xml,
            status_xml=status_xml,
            valor_simulado=None,
            origem_simulacao=origem_simulacao,
            diferenca=None,
            tolerancia_aplicada=tolerancia,
            status_comparacao=StatusComparacao.SEM_SIMULACAO,
            observacao="Valor presente no XML, mas simulacao indisponivel.",
        )

    diff = valor_xml - valor_simulado

    if valor_xml == zero and valor_simulado > zero:
        status_comp = StatusComparacao.ZERO_NO_XML_COM_VALOR
        obs = f"XML informou 0.00, mas simulacao apontou {valor_simulado}."
    elif valor_xml > zero and valor_simulado == zero:
        status_comp = StatusComparacao.VALOR_NO_XML_SEM_ESPERADO
        obs = f"XML informou {valor_xml}, mas simulacao esperava 0.00."
    elif diff == zero:
        status_comp = StatusComparacao.OK
        obs = "Valor XML identico ao simulado."
    elif abs(diff) <= tolerancia:
        status_comp = StatusComparacao.OK_TOLERANCIA
        obs = f"Diferenca de {diff} dentro da tolerancia ({tolerancia})."
    else:
        status_comp = StatusComparacao.DIVERGENCIA
        obs = f"Divergencia de {diff} acima da tolerancia ({tolerancia})."

    return CampoTributoAuditado(
        valor_xml=valor_xml,
        status_xml=status_xml,
        valor_simulado=valor_simulado,
        origem_simulacao=origem_simulacao,
        diferenca=diff,
        tolerancia_aplicada=tolerancia,
        status_comparacao=status_comp,
        observacao=obs,
    )


def calcular_base_esperada_item(
    v_prod: Optional[Decimal],
    v_desc: Optional[Decimal],
    v_frete: Optional[Decimal],
    v_seg: Optional[Decimal],
    v_outro: Optional[Decimal],
    incluir_frete: bool = True,
    incluir_seguro: bool = True,
    incluir_outros: bool = True,
    deduzir_desconto: bool = True,
) -> Optional[Decimal]:
    if v_prod is None:
        return None
    base = v_prod
    if deduzir_desconto and v_desc is not None:
        base -= v_desc
    if incluir_frete and v_frete is not None:
        base += v_frete
    if incluir_seguro and v_seg is not None:
        base += v_seg
    if incluir_outros and v_outro is not None:
        base += v_outro
    return r2(base)


def _simular_tributos(
    base: Optional[Decimal],
    aliq_cbs: Decimal,
    aliq_ibs_uf: Decimal,
    aliq_ibs_mun: Decimal,
    tolerancia: Decimal,
    origem: str,
) -> tuple[Optional[Decimal], Optional[Decimal], Optional[Decimal], Optional[Decimal]]:
    if base is None:
        return None, None, None, None
    sim_cbs = r2(base * aliq_cbs)
    sim_uf = r2(base * aliq_ibs_uf)
    sim_mun = r2(base * aliq_ibs_mun)
    sim_ibs_tot = r2(sim_uf + sim_mun)
    return sim_cbs, sim_uf, sim_mun, sim_ibs_tot


def processar_xml_nfe(
    xml_bytes: bytes,
    nome_arquivo: str,
    aliq_cbs: Decimal,
    aliq_ibs_uf: Decimal,
    aliq_ibs_mun: Decimal,
    tolerancia_item: Decimal,
    tolerancia_nota: Decimal,
    regra_base: dict[str, bool],
) -> list[RegistroAuditoriaIBSCBS]:
    root = ET.fromstring(xml_bytes)

    chave = None
    for el in root.iter():
        if _local_name(el.tag) == "infNFe" and el.attrib.get("Id"):
            chave = el.attrib["Id"].replace("NFe", "").strip()
            break
    if not chave:
        chave = _find_descendant_text(root, {"chNFe"}) or nome_arquivo

    n_nf = _find_descendant_text(root, {"nNF"})
    dh_raw = _find_descendant_text(root, {"dhEmi", "dEmi"})
    dh_emi, competencia = parse_dh_emi(dh_raw)

    fin_raw = _find_descendant_text(root, {"finNFe"})
    finalidade = fin_raw.strip() if fin_raw and fin_raw.strip() else "Nao informado"

    crt_raw = _find_descendant_text(root, {"CRT"})
    regime_emit = REGIME_MAP.get(crt_raw.strip(), f"CRT {crt_raw.strip()}") if crt_raw and crt_raw.strip() else "Nao informado"

    # UF emitente e destinatario
    uf_emit = None
    uf_dest = None
    for el in root.iter():
        lname = _local_name(el.tag)
        if lname == "emit" and uf_emit is None:
            uf_emit = _find_descendant_text(el, {"UF"})
        elif lname == "dest" and uf_dest is None:
            uf_dest = _find_descendant_text(el, {"UF"})

    uf_emit = uf_emit.strip() if uf_emit else None
    uf_dest = uf_dest.strip() if uf_dest else None
    if uf_emit and uf_dest:
        tipo_op = "INTERNA" if uf_emit == uf_dest else "INTERESTADUAL"
    else:
        tipo_op = "NAO_IDENTIFICADA"

    registros: list[RegistroAuditoriaIBSCBS] = []
    dets = [el for el in root.iter() if _local_name(el.tag) == "det"]

    soma_base_calc = Decimal("0.00")
    soma_cbs_sim = Decimal("0.00")
    soma_uf_sim = Decimal("0.00")
    soma_mun_sim = Decimal("0.00")
    soma_ibs_tot_sim = Decimal("0.00")

    for det in dets:
        n_item_str = det.attrib.get("nItem")
        try:
            n_item = int(n_item_str) if n_item_str else None
        except ValueError:
            n_item = None

        v_prod, _ = parse_decimal_opcional(_find_descendant_text(det, {"vProd"}))
        v_desc, _ = parse_decimal_opcional(_find_descendant_text(det, {"vDesc"}))
        v_frete, _ = parse_decimal_opcional(_find_descendant_text(det, {"vFrete"}))
        v_seg, _ = parse_decimal_opcional(_find_descendant_text(det, {"vSeg"}))
        v_outro, _ = parse_decimal_opcional(_find_descendant_text(det, {"vOutro"}))

        base_esp = calcular_base_esperada_item(
            v_prod,
            v_desc,
            v_frete,
            v_seg,
            v_outro,
            incluir_frete=regra_base["incluir_frete"],
            incluir_seguro=regra_base["incluir_seguro"],
            incluir_outros=regra_base["incluir_outros"],
            deduzir_desconto=regra_base["deduzir_desconto"],
        )

        # Busca defensiva de tags IBS/CBS no item
        base_xml, _ = parse_decimal_opcional(_find_descendant_text(det, {"vBCIBSCBS", "vBC"}))
        cbs_xml, cbs_st = parse_decimal_opcional(_find_descendant_text(det, {"vCBS"}))
        uf_xml, uf_st = parse_decimal_opcional(_find_descendant_text(det, {"vIBSUF"}))
        mun_xml, mun_st = parse_decimal_opcional(_find_descendant_text(det, {"vIBSMun"}))
        ibs_tot_xml, ibs_tot_st = parse_decimal_opcional(_find_descendant_text(det, {"vIBS"}))

        base_ref = base_esp if base_esp is not None else base_xml
        sim_cbs, sim_uf, sim_mun, sim_ibs_tot = _simular_tributos(
            base_ref, aliq_cbs, aliq_ibs_uf, aliq_ibs_mun, tolerancia_item, "SIMULACAO_PARAMETRIZADA"
        )

        if base_esp is not None:
            soma_base_calc += base_esp
        if sim_cbs is not None:
            soma_cbs_sim += sim_cbs
        if sim_uf is not None:
            soma_uf_sim += sim_uf
        if sim_mun is not None:
            soma_mun_sim += sim_mun
        if sim_ibs_tot is not None:
            soma_ibs_tot_sim += sim_ibs_tot

        diff_base = (base_xml - base_esp) if (base_xml is not None and base_esp is not None) else None

        reg_item = RegistroAuditoriaIBSCBS(
            chave_nfe=chave,
            numero_nfe=n_nf,
            numero_item=n_item,
            dh_emi=dh_emi,
            competencia=competencia,
            uf_emitente=uf_emit,
            uf_destinatario=uf_dest,
            regime_emitente=regime_emit,
            regime_destinatario="Nao informado",
            tipo_operacao=tipo_op,
            status_documento="ITEM_AUDITADO",
            finalidade_nfe=finalidade,
            base_calculo_xml=base_xml,
            base_calculo_calculada=base_esp,
            diferenca_base=diff_base,
            cbs=avaliar_componente_tributo(cbs_xml, cbs_st, sim_cbs, tolerancia_item, "SIMULACAO_ITEM"),
            ibs_uf=avaliar_componente_tributo(uf_xml, uf_st, sim_uf, tolerancia_item, "SIMULACAO_ITEM"),
            ibs_mun=avaliar_componente_tributo(mun_xml, mun_st, sim_mun, tolerancia_item, "SIMULACAO_ITEM"),
            ibs_total=avaliar_componente_tributo(ibs_tot_xml, ibs_tot_st, sim_ibs_tot, tolerancia_item, "SIMULACAO_ITEM"),
        )
        registros.append(reg_item)

    # Linha de total da NF-e (se houver itens ou bloco de totais)
    total_el = next((el for el in root.iter() if _local_name(el.tag) == "total"), None)
    if dets or total_el is not None:
        tot_base_xml, _ = parse_decimal_opcional(
            _find_descendant_text(total_el, {"vBCIBSCBS"}) if total_el is not None else None
        )
        tot_cbs_xml, tot_cbs_st = parse_decimal_opcional(
            _find_descendant_text(total_el, {"vCBS"}) if total_el is not None else None
        )
        tot_uf_xml, tot_uf_st = parse_decimal_opcional(
            _find_descendant_text(total_el, {"vIBSUF"}) if total_el is not None else None
        )
        tot_mun_xml, tot_mun_st = parse_decimal_opcional(
            _find_descendant_text(total_el, {"vIBSMun"}) if total_el is not None else None
        )
        tot_ibs_xml, tot_ibs_st = parse_decimal_opcional(
            _find_descendant_text(total_el, {"vIBS"}) if total_el is not None else None
        )

        base_tot_esp = r2(soma_base_calc) if dets else tot_base_xml
        sim_tot_cbs = r2(soma_cbs_sim) if dets else None
        sim_tot_uf = r2(soma_uf_sim) if dets else None
        sim_tot_mun = r2(soma_mun_sim) if dets else None
        sim_tot_ibs = r2(soma_ibs_tot_sim) if dets else None

        diff_tot_base = (
            (tot_base_xml - base_tot_esp)
            if (tot_base_xml is not None and base_tot_esp is not None)
            else None
        )

        reg_total = RegistroAuditoriaIBSCBS(
            chave_nfe=chave,
            numero_nfe=n_nf,
            numero_item=None,
            dh_emi=dh_emi,
            competencia=competencia,
            uf_emitente=uf_emit,
            uf_destinatario=uf_dest,
            regime_emitente=regime_emit,
            regime_destinatario="Nao informado",
            tipo_operacao=tipo_op,
            status_documento="TOTAL_NFE",
            finalidade_nfe=finalidade,
            base_calculo_xml=tot_base_xml,
            base_calculo_calculada=base_tot_esp,
            diferenca_base=diff_tot_base,
            cbs=avaliar_componente_tributo(tot_cbs_xml, tot_cbs_st, sim_tot_cbs, tolerancia_nota, "SOMA_ITENS_SIMULADA"),
            ibs_uf=avaliar_componente_tributo(tot_uf_xml, tot_uf_st, sim_tot_uf, tolerancia_nota, "SOMA_ITENS_SIMULADA"),
            ibs_mun=avaliar_componente_tributo(tot_mun_xml, tot_mun_st, sim_tot_mun, tolerancia_nota, "SOMA_ITENS_SIMULADA"),
            ibs_total=avaliar_componente_tributo(tot_ibs_xml, tot_ibs_st, sim_tot_ibs, tolerancia_nota, "SOMA_ITENS_SIMULADA"),
        )
        registros.append(reg_total)

    return registros


def extrair_xmls_de_uploads(uploaded_files: list) -> list[tuple[str, bytes]]:
    xmls: list[tuple[str, bytes]] = []
    for up in uploaded_files:
        data = up.getvalue()
        nome = up.name
        if nome.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                for info in zf.infolist():
                    if not info.is_dir() and info.filename.lower().endswith(".xml"):
                        xmls.append((info.filename, zf.read(info.filename)))
        elif nome.lower().endswith(".xml"):
            xmls.append((nome, data))
    return xmls


def validar_competencia_lote(
    df: pd.DataFrame,
    competencia_esperada: str,
    politica_lote: str,
) -> tuple[bool, list[str]]:
    """
    Valida competencias (YYYY-MM) presentes no lote.
    Retorna (pode_prosseguir, mensagens_alerta).
    """
    if df.empty or "competencia" not in df.columns:
        return True, []

    comps = sorted(
        {
            str(c)
            for c in df["competencia"].dropna().unique()
            if str(c).strip() and str(c) != "None"
        }
    )
    mensagens: list[str] = []

    if len(comps) > 1:
        mensagens.append(
            f"Lote contem multiplas competencias (dhEmi): {', '.join(comps)}."
        )

    if competencia_esperada and competencia_esperada != "TODAS":
        fora = [c for c in comps if c != competencia_esperada]
        if fora:
            mensagens.append(
                f"Documentos fora da competencia esperada ({competencia_esperada}): {', '.join(fora)}."
            )

    if mensagens and politica_lote == "BLOQUEAR":
        return False, mensagens

    return True, mensagens


def aplicar_filtros_documentos(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df.copy()

    df_work = df.copy()
    status_series = (
        df_work["status_documento"]
        .fillna("Nao informado")
        .astype(str)
        .str.strip()
        .replace("", "Nao informado")
    )
    finalidade_raw = (
        df_work["finalidade_nfe"]
        .fillna("Nao informado")
        .astype(str)
        .str.strip()
        .replace("", "Nao informado")
    )

    df_work["_status_filtro"] = status_series
    df_work["_finalidade_label"] = finalidade_raw.map(
        lambda v: FINALIDADE_MAP.get(v, v)
    )

    col1, col2 = st.columns(2)
    with col1:
        opcoes_status = sorted(df_work["_status_filtro"].unique().tolist())
        status_sel = st.multiselect(
            "Status do documento (`status_documento`)",
            options=opcoes_status,
            default=opcoes_status,
            key="filtro_status_documento",
        )
    with col2:
        opcoes_fin = sorted(df_work["_finalidade_label"].unique().tolist())
        fin_sel = st.multiselect(
            "Finalidade da NF-e (`finalidade_nfe`)",
            options=opcoes_fin,
            default=opcoes_fin,
            key="filtro_finalidade_nfe",
        )

    mask = df_work["_status_filtro"].isin(status_sel) & df_work["_finalidade_label"].isin(fin_sel)
    filtrado = df_work.loc[mask].drop(columns=["_status_filtro", "_finalidade_label"])
    st.caption(f"Exibindo **{len(filtrado)}** de **{len(df)}** registro(s).")
    return filtrado


def construir_linhas_rodape(df_export: pd.DataFrame, colunas_soma: list[str]) -> list[dict]:
    if df_export.empty:
        return [
            {
                "status_documento": "RESUMO GERAL",
                "finalidade_nfe": "SEM REGISTROS",
                "qtd_registros": 0,
            }
        ]

    linhas: list[dict] = [{}]

    grouped = df_export.assign(
        _status=df_export["status_documento"].fillna("Nao informado").astype(str),
        _fin=df_export["finalidade_nfe"].fillna("Nao informado").astype(str),
    ).groupby(["_status", "_fin"], dropna=False)

    for (st_doc, fin_nfe), grp in grouped:
        fin_label = FINALIDADE_MAP.get(fin_nfe, fin_nfe)
        linha: dict = {
            "status_documento": f"RESUMO | {st_doc}",
            "finalidade_nfe": fin_label,
            "qtd_registros": len(grp),
        }
        for col in colunas_soma:
            if col in grp.columns:
                soma = sum(
                    (Decimal(str(v)) for v in grp[col].dropna()),
                    Decimal("0.00"),
                )
                linha[col] = float(r2(soma))
        linhas.append(linha)

    total_geral: dict = {
        "status_documento": "TOTAL GERAL (EXPORTADO)",
        "finalidade_nfe": "TODAS SELECIONADAS",
        "qtd_registros": len(df_export),
    }
    for col in colunas_soma:
        if col in df_export.columns:
            soma_total = sum(
                (Decimal(str(v)) for v in df_export[col].dropna()),
                Decimal("0.00"),
            )
            total_geral[col] = float(r2(soma_total))

    linhas.append(total_geral)
    return linhas


def gerar_csv_com_rodape(df_export: pd.DataFrame, colunas_soma: list[str]) -> bytes:
    rodape_df = pd.DataFrame(construir_linhas_rodape(df_export, colunas_soma))
    combinado = pd.concat([df_export, rodape_df], ignore_index=True)
    return combinado.to_csv(index=False, sep=";").encode("utf-8-sig")


def gerar_xlsx_com_rodape(df_export: pd.DataFrame, colunas_soma: list[str]) -> bytes:
    rodape_df = pd.DataFrame(construir_linhas_rodape(df_export, colunas_soma))
    combinado = pd.concat([df_export, rodape_df], ignore_index=True)
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        combinado.to_excel(writer, sheet_name="Auditoria_IBSCBS", index=False)
    buffer.seek(0)
    return buffer.getvalue()


def main() -> None:
    st.set_page_config(page_title="GADFISCAL — Auditoria IBS/CBS", layout="wide")
    st.title("GADFISCAL — Conferencia e Simulacao IBS/CBS (NF-e)")

    with st.sidebar:
        st.header("Parametros de Competencia e Lote")
        competencia_esperada = st.text_input(
            "Competencia esperada (YYYY-MM ou TODAS)",
            value="TODAS",
        ).strip()
        politica_lote = st.selectbox(
            "Acao em lote com datas fora da regra",
            options=["SINALIZAR", "BLOQUEAR"],
            index=0,
        )

        st.header("Composicao da Base de Calculo")
        regra_base = {
            "deduzir_desconto": st.checkbox("Deduzir desconto (vDesc)", value=True),
            "incluir_frete": st.checkbox("Somar frete (vFrete)", value=True),
            "incluir_seguro": st.checkbox("Somar seguro (vSeg)", value=True),
            "incluir_outros": st.checkbox("Somar outras despesas (vOutro)", value=True),
        }

        st.header("Tolerancia de Arredondamento")
        tol_item = Decimal(
            str(st.number_input("Tolerancia por item (R$)", min_value=0.0, max_value=1.0, value=0.01, step=0.01))
        )
        tol_nota = Decimal(
            str(st.number_input("Tolerancia no total da NF-e (R$)", min_value=0.0, max_value=5.0, value=0.02, step=0.01))
        )

        st.header("Aliquotas de Simulacao (%)")
        aliq_cbs = Decimal(str(st.number_input("CBS (%)", min_value=0.0, max_value=50.0, value=0.90, step=0.05))) / Decimal("100")
        aliq_ibs_uf = Decimal(str(st.number_input("IBS UF (%)", min_value=0.0, max_value=50.0, value=0.05, step=0.05))) / Decimal("100")
        aliq_ibs_mun = Decimal(str(st.number_input("IBS Mun (%)", min_value=0.0, max_value=50.0, value=0.05, step=0.05))) / Decimal("100")

    uploads = st.file_uploader(
        "Envie arquivos XML de NF-e ou pacotes ZIP",
        type=["xml", "zip"],
        accept_multiple_files=True,
    )

    if not uploads:
        st.info("Envie um ou mais arquivos `.xml` ou `.zip` para iniciar a auditoria IBS/CBS.")
        return

    xmls = extrair_xmls_de_uploads(uploads)
    if not xmls:
        st.warning("Nenhum arquivo `.xml` encontrado nos arquivos enviados.")
        return

    registros: list[RegistroAuditoriaIBSCBS] = []
    for nome_arq, conteudo in xmls:
        try:
            registros.extend(
                processar_xml_nfe(
                    xml_bytes=conteudo,
                    nome_arquivo=nome_arq,
                    aliq_cbs=aliq_cbs,
                    aliq_ibs_uf=aliq_ibs_uf,
                    aliq_ibs_mun=aliq_ibs_mun,
                    tolerancia_item=tol_item,
                    tolerancia_nota=tol_nota,
                    regra_base=regra_base,
                )
            )
        except ET.ParseError as exc:
            registros.append(
                RegistroAuditoriaIBSCBS(
                    chave_nfe=nome_arq,
                    status_documento="ERRO_PARSE_XML",
                    alerta_lote=str(exc),
                )
            )

    df_raw = pd.DataFrame([r.to_flat_dict() for r in registros])

    pode_prosseguir, alertas_lote = validar_competencia_lote(
        df_raw, competencia_esperada, politica_lote
    )
    for msg in alertas_lote:
        if politica_lote == "BLOQUEAR":
            st.error(msg)
        else:
            st.warning(msg)

    if not pode_prosseguir:
        st.stop()

    df_filtrado = aplicar_filtros_documentos(df_raw)
    st.dataframe(df_filtrado, use_container_width=True)

    colunas_soma = [
        "base_calculo_xml",
        "base_calculo_calculada",
        "diferenca_base",
        "cbs_xml",
        "cbs_simulado",
        "divergencia_cbs",
        "ibs_uf_xml",
        "ibs_uf_simulado",
        "divergencia_ibs_uf",
        "ibs_mun_xml",
        "ibs_mun_simulado",
        "divergencia_ibs_mun",
        "ibs_total_xml",
        "ibs_total_simulado",
        "divergencia_ibs_total",
    ]

    c_exp1, c_exp2 = st.columns(2)
    with c_exp1:
        st.download_button(
            label="Exportar CSV com rodape de resumo",
            data=gerar_csv_com_rodape(df_filtrado, colunas_soma),
            file_name="auditoria_ibscbs_resumo.csv",
            mime="text/csv",
        )
    with c_exp2:
        st.download_button(
            label="Exportar XLSX com rodape de resumo",
            data=gerar_xlsx_com_rodape(df_filtrado, colunas_soma),
            file_name="auditoria_ibscbs_resumo.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


if __name__ == "__main__":
    main()
