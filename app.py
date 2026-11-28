from datetime import datetime
import io
import os
import re
import tarfile
from typing import Any
import xml.etree.ElementTree as ET
import zipfile
import pandas as pd
import psycopg
import streamlit as st

st.set_page_config(
    page_title="Auditoria Fiscal NF-e (IBS/CBS)",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.6rem;
            padding-bottom: 2rem;
        }
        [data-testid="stMetric"] {
            background-color: rgba(128, 128, 128, 0.06);
            border: 1px solid rgba(128, 128, 128, 0.16);
            border-radius: 10px;
            padding: 12px 16px;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.45rem;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
        }
        .stTabs [data-baseweb="tab"] {
            padding: 8px 16px;
            border-radius: 8px 8px 0 0;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

OPCOES_LINHAS = [10, 20, 30, 40, 50, 60, 70, 80, 90, 100]
EXTENSOES_UPLOAD = ["xml", "zip", "rar", "7z", "tar", "gz", "tgz", "bz2"]


def formatar_moeda_br(valor: float) -> str:
    return f"R$ {float(valor or 0):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def formatar_inteiro_br(valor: int | float) -> str:
    return f"{int(valor or 0):,}".replace(",", ".")


def get_database_url() -> str:
    if "DATABASE_URL" in st.secrets:
        return str(st.secrets["DATABASE_URL"]).strip()
    return os.environ.get("DATABASE_URL", "").strip()


@st.cache_data(ttl=60)
def carregar_dados(db_url: str) -> dict[str, pd.DataFrame]:
    consultas = {
        "resumo": "SELECT * FROM vw_auditoria_resumo_executivo;",
        "divergencias": "SELECT * FROM vw_auditoria_divergencias_reais ORDER BY documento_id, n_item, achado_id;",
        "itens_ibscbs": "SELECT * FROM vw_auditoria_itens_ibscbs ORDER BY documento_id, n_item;",
        "por_uf": "SELECT * FROM vw_totais_por_uf_nfe ORDER BY total_documentos DESC;",
        "por_regra": "SELECT * FROM vw_totais_por_regra_nfe ORDER BY qtd_ocorrencias DESC;",
    }
    dados = {}
    with psycopg.connect(db_url) as conn:
        for chave, sql in consultas.items():
            df = pd.read_sql_query(sql, conn)
            for col in df.select_dtypes(include=["datetimetz"]).columns:
                df[col] = df[col].dt.tz_localize(None)
            dados[chave] = df
    return dados


def gerar_excel_bytes(dados: dict[str, pd.DataFrame]) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for nome_aba, df in dados.items():
            df.to_excel(writer, sheet_name=nome_aba[:31], index=False)
    buffer.seek(0)
    return buffer.getvalue()


def _tag_sem_ns(elem: ET.Element) -> str:
    return elem.tag.split("}", 1)[-1] if "}" in elem.tag else elem.tag


def _texto_filho(pai: ET.Element | None, caminho: list[str]) -> str | None:
    atual = pai
    for nome in caminho:
        if atual is None:
            return None
        encontrado = None
        for filho in atual:
            if _tag_sem_ns(filho) == nome:
                encontrado = filho
                break
        atual = encontrado
    if atual is not None and atual.text is not None:
        txt = atual.text.strip()
        return txt if txt != "" else None
    return None


def _para_float(valor: str | None) -> float:
    if valor is None:
        return 0.0
    try:
        return float(valor.replace(",", "."))
    except ValueError:
        return 0.0


def _para_int(valor: str | None) -> int:
    if valor is None:
        return 0
    try:
        return int(float(valor.replace(",", ".")))
    except ValueError:
        return 0


def _buscar_primeiro_bloco_ibscbs(imposto_elem: ET.Element | None) -> ET.Element | None:
    if imposto_elem is None:
        return None
    candidatos = {"IBSCBS", "gIBSCBS", "IBS_CBS", "IBSCBSMono"}
    for elem in imposto_elem.iter():
        if _tag_sem_ns(elem) in candidatos:
            return elem
    for elem in imposto_elem.iter():
        tag = _tag_sem_ns(elem).upper()
        if "IBS" in tag or "CBS" in tag:
            return elem
    return None


def _extrair_xmls_de_bytes(
    nome_origem: str,
    conteudo: bytes,
    erros: list[str],
    profundidade: int = 0,
) -> list[tuple[str, bytes]]:
    if profundidade > 5:
        erros.append(f"{nome_origem}: limite de compactação aninhada atingido.")
        return []

    nome_lower = nome_origem.lower()

    if nome_lower.endswith(".xml"):
        return [(nome_origem, conteudo)]

    if nome_lower.endswith(".zip"):
        xmls: list[tuple[str, bytes]] = []
        try:
            with zipfile.ZipFile(io.BytesIO(conteudo)) as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    caminho_interno = f"{nome_origem} -> {info.filename}"
                    dados_membro = zf.read(info.filename)
                    xmls.extend(
                        _extrair_xmls_de_bytes(
                            caminho_interno, dados_membro, erros, profundidade + 1
                        )
                    )
        except Exception as exc:
            erros.append(f"{nome_origem}: erro ao abrir ZIP ({exc}).")
        return xmls

    if nome_lower.endswith((".tar", ".tar.gz", ".tgz", ".tar.bz2", ".gz", ".bz2")):
        xmls = []
        try:
            if nome_lower.endswith((".tar", ".tar.gz", ".tgz", ".tar.bz2")):
                modo = "r:*"
                with tarfile.open(fileobj=io.BytesIO(conteudo), mode=modo) as tf:
                    for membro in tf.getmembers():
                        if not membro.isfile():
                            continue
                        extraido = tf.extractfile(membro)
                        if extraido is not None:
                            caminho_interno = f"{nome_origem} -> {membro.name}"
                            xmls.extend(
                                _extrair_xmls_de_bytes(
                                    caminho_interno, extraido.read(), erros, profundidade + 1
                                )
                            )
            elif nome_lower.endswith(".gz"):
                import gzip

                desc = gzip.decompress(conteudo)
                novo_nome = nome_origem[:-3] or f"{nome_origem}.xml"
                if not novo_nome.lower().endswith((".xml", ".zip", ".tar")):
                    novo_nome = f"{novo_nome}.xml"
                xmls.extend(
                    _extrair_xmls_de_bytes(novo_nome, desc, erros, profundidade + 1)
                )
            elif nome_lower.endswith(".bz2"):
                import bz2

                desc = bz2.decompress(conteudo)
                novo_nome = nome_origem[:-4] or f"{nome_origem}.xml"
                if not novo_nome.lower().endswith((".xml", ".zip", ".tar")):
                    novo_nome = f"{novo_nome}.xml"
                xmls.extend(
                    _extrair_xmls_de_bytes(novo_nome, desc, erros, profundidade + 1)
                )
        except Exception as exc:
            erros.append(f"{nome_origem}: erro ao extrair pacote ({exc}).")
        return xmls

    if nome_lower.endswith(".rar"):
        xmls = []
        try:
            import rarfile  # type: ignore

            with rarfile.RarFile(io.BytesIO(conteudo)) as rf:
                for info in rf.infolist():
                    if info.isdir():
                        continue
                    caminho_interno = f"{nome_origem} -> {info.filename}"
                    xmls.extend(
                        _extrair_xmls_de_bytes(
                            caminho_interno, rf.read(info.filename), erros, profundidade + 1
                        )
                    )
        except ImportError:
            erros.append(
                f"{nome_origem}: formato .rar requer 'rarfile' instalado no ambiente (prefira .zip)."
            )
        except Exception as exc:
            erros.append(f"{nome_origem}: erro ao abrir RAR ({exc}).")
        return xmls

    if nome_lower.endswith(".7z"):
        xmls = []
        try:
            import py7zr  # type: ignore

            with py7zr.SevenZipFile(io.BytesIO(conteudo), mode="r") as sz:
                for nome_membro, bio in sz.readall().items():
                    caminho_interno = f"{nome_origem} -> {nome_membro}"
                    xmls.extend(
                        _extrair_xmls_de_bytes(
                            caminho_interno, bio.read(), erros, profundidade + 1
                        )
                    )
        except ImportError:
            erros.append(
                f"{nome_origem}: formato .7z requer 'py7zr' instalado no ambiente (prefira .zip)."
            )
        except Exception as exc:
            erros.append(f"{nome_origem}: erro ao abrir 7z ({exc}).")
        return xmls

    return []


def coletar_xmls_dos_uploads(arquivos_enviados: list[Any]) -> tuple[list[tuple[str, bytes]], list[str]]:
    xmls_extraidos: list[tuple[str, bytes]] = []
    erros: list[str] = []
    for arq in arquivos_enviados:
        nome = getattr(arq, "name", "arquivo")
        xmls_extraidos.extend(_extrair_xmls_de_bytes(nome, arq.getvalue(), erros, profundidade=0))
    return xmls_extraidos, erros


def parsear_xml_nfe(nome_arquivo: str, conteudo_bytes: bytes) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    raiz = ET.fromstring(conteudo_bytes)
    nfe_elem = None
    if _tag_sem_ns(raiz) == "NFe":
        nfe_elem = raiz
    else:
        for elem in raiz.iter():
            if _tag_sem_ns(elem) == "NFe":
                nfe_elem = elem
                break
    if nfe_elem is None:
        raise ValueError("Elemento <NFe> não encontrado no XML.")

    inf_nfe = None
    for elem in nfe_elem:
        if _tag_sem_ns(elem) == "infNFe":
            inf_nfe = elem
            break
    if inf_nfe is None:
        raise ValueError("Elemento <infNFe> não encontrado no XML.")

    chave_raw = inf_nfe.attrib.get("Id", "")
    chave_nfe = re.sub(r"^NFe", "", chave_raw).strip() or None

    ide = next((e for e in inf_nfe if _tag_sem_ns(e) == "ide"), None)
    emit = next((e for e in inf_nfe if _tag_sem_ns(e) == "emit"), None)
    dest = next((e for e in inf_nfe if _tag_sem_ns(e) == "dest"), None)
    total = next((e for e in inf_nfe if _tag_sem_ns(e) == "total"), None)

    n_nf = _para_int(_texto_filho(ide, ["nNF"]))
    data_emissao = _texto_filho(ide, ["dhEmi"]) or _texto_filho(ide, ["dEmi"])
    uf_origem = _texto_filho(emit, ["enderEmit", "UF"])
    uf_destino = _texto_filho(dest, ["enderDest", "UF"])
    cnpj_emit = _texto_filho(emit, ["CNPJ"]) or _texto_filho(emit, ["CPF"])
    nome_emit = _texto_filho(emit, ["xNome"])
    v_nf = _para_float(_texto_filho(total, ["ICMSTot", "vNF"]))
    v_prod_tot = _para_float(_texto_filho(total, ["ICMSTot", "vProd"]))

    doc_id = chave_nfe or (str(n_nf) if n_nf else nome_arquivo)

    cabecalho = {
        "documento_id": doc_id,
        "chave_nfe": chave_nfe,
        "n_nf": n_nf,
        "data_emissao": data_emissao,
        "uf_origem": uf_origem,
        "uf_destino": uf_destino,
        "cnpj_emitente": cnpj_emit,
        "nome_emitente": nome_emit,
        "v_prod_total": v_prod_tot,
        "v_nf": v_nf,
        "arquivo_xml": nome_arquivo,
    }

    itens: list[dict[str, Any]] = []
    for det in inf_nfe:
        if _tag_sem_ns(det) != "det":
            continue
        n_item = _para_int(det.attrib.get("nItem") or _texto_filho(det, ["nItem"]))
        prod = next((e for e in det if _tag_sem_ns(e) == "prod"), None)
        imposto = next((e for e in det if _tag_sem_ns(e) == "imposto"), None)
        bloco_ibscbs = _buscar_primeiro_bloco_ibscbs(imposto)

        cst_ibscbs = (
            _texto_filho(bloco_ibscbs, ["CST"])
            or _texto_filho(bloco_ibscbs, ["cSITTrib"])
            or ""
        )
        c_class_trib = (
            _texto_filho(bloco_ibscbs, ["cClassTrib"])
            or _texto_filho(bloco_ibscbs, ["cClassTribReg"])
            or ""
        )
        v_bc_ibscbs = _para_float(
            _texto_filho(bloco_ibscbs, ["vBC"])
            or _texto_filho(bloco_ibscbs, ["gIBSCBS", "vBC"])
        )
        p_ibs_uf = _para_float(
            _texto_filho(bloco_ibscbs, ["gIBSUF", "pIBSUF"])
            or _texto_filho(bloco_ibscbs, ["pIBSUF"])
        )
        v_ibs_uf = _para_float(
            _texto_filho(bloco_ibscbs, ["gIBSUF", "vIBSUF"])
            or _texto_filho(bloco_ibscbs, ["vIBSUF"])
        )
        p_ibs_mun = _para_float(
            _texto_filho(bloco_ibscbs, ["gIBSMun", "pIBSMun"])
            or _texto_filho(bloco_ibscbs, ["pIBSMun"])
        )
        v_ibs_mun = _para_float(
            _texto_filho(bloco_ibscbs, ["gIBSMun", "vIBSMun"])
            or _texto_filho(bloco_ibscbs, ["vIBSMun"])
        )
        p_cbs = _para_float(
            _texto_filho(bloco_ibscbs, ["gCBS", "pCBS"])
            or _texto_filho(bloco_ibscbs, ["pCBS"])
        )
        v_cbs = _para_float(
            _texto_filho(bloco_ibscbs, ["gCBS", "vCBS"])
            or _texto_filho(bloco_ibscbs, ["vCBS"])
        )

        itens.append({
            "documento_id": doc_id,
            "chave_nfe": chave_nfe,
            "data_emissao": data_emissao,
            "uf_origem": uf_origem,
            "uf_destino": uf_destino,
            "v_nf": v_nf,
            "n_item": n_item,
            "c_prod": _texto_filho(prod, ["cProd"]) or "",
            "x_prod": _texto_filho(prod, ["xProd"]) or "",
            "ncm": _texto_filho(prod, ["NCM"]) or "",
            "cfop": _texto_filho(prod, ["CFOP"]) or "",
            "u_com": _texto_filho(prod, ["uCom"]) or "",
            "q_com": _para_float(_texto_filho(prod, ["qCom"])),
            "v_un_com": _para_float(_texto_filho(prod, ["vUnCom"])),
            "v_prod": _para_float(_texto_filho(prod, ["vProd"])),
            "cst_ibscbs": cst_ibscbs,
            "c_class_trib": c_class_trib,
            "v_bc_ibscbs": v_bc_ibscbs,
