%%writefile app.py
from datetime import datetime
import hashlib
import hmac
import io
import json
import os
import re
import tarfile
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

import pandas as pd
import psycopg
import streamlit as st
from streamlit.runtime.scriptrunner import get_script_run_ctx

EXTENSOES_UPLOAD = ["xml", "zip", "tar", "gz", "tgz", "7z", "rar"]

OPCOES_LINHAS = [10, 25, 50, 100, 200, 500, 1000]

NOMES_ABAS_EXCEL = {
    "resumo": "Resumo_Executivo",
    "divergencias": "Divergencias_Reais",
    "itens_ibscbs": "Itens_IBSCBS",
    "por_uf": "Totais_por_UF",
    "por_regra": "Totais_por_Regra",
}

CHAVES_URI_DB = (
    "SUPABASE_DB_URL",
    "SUPABASE_DATABASE_URL",
    "DATABASE_URL",
    "POSTGRES_URL",
    "POSTGRESQL_URL",
    "DB_URL",
)


def _rodando_no_streamlit() -> bool:
    return get_script_run_ctx() is not None


def formatar_moeda_br(valor: Any) -> str:
    try:
        v = float(valor or 0.0)
    except (TypeError, ValueError):
        v = 0.0
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


def formatar_inteiro_br(valor: Any) -> str:
    try:
        n = int(float(valor or 0))
    except (TypeError, ValueError):
        n = 0
    return f"{n:,}".replace(",", ".")


def _tag_sem_ns(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def _texto_elem(parent: ET.Element | None, *caminhos: str) -> str:
    if parent is None:
        return ""
    for caminho in caminhos:
        partes = caminho.split("/")
        atual: ET.Element | None = parent
        for parte in partes:
            if atual is None:
                break
            encontrado = None
            for filho in list(atual):
                if _tag_sem_ns(filho.tag) == parte:
                    encontrado = filho
                    break
            atual = encontrado
        if atual is not None and atual.text is not None:
            txt = atual.text.strip()
            if txt:
                return txt
    return ""


def _float_elem(parent: ET.Element | None, *caminhos: str) -> float:
    txt = _texto_elem(parent, *caminhos)
    if not txt:
        return 0.0
    txt_limpo = txt.replace(" ", "").replace(",", ".")
    try:
        return float(txt_limpo)
    except ValueError:
        return 0.0


def _ler_dotenv_se_existir(caminho: str = ".env") -> dict[str, str]:
    encontrados: dict[str, str] = {}
    if not os.path.isfile(caminho):
        return encontrados
    try:
        with open(caminho, "r", encoding="utf-8") as f:
            for linha in f:
                s = linha.strip()
                if not s or s.startswith("#") or "=" not in s:
                    continue
                chave, valor = s.split("=", 1)
                chave = chave.strip()
                valor = valor.strip().strip('"').strip("'")
                if chave and valor:
                    encontrados[chave] = valor
    except Exception:
        pass
    return encontrados


def _ler_colab_userdata(chave: str) -> str:
    try:
        from google.colab import userdata  # type: ignore

        val = userdata.get(chave)
        if isinstance(val, str) and val.strip():
            return val.strip()
    except Exception:
        pass
    return ""


def get_database_url() -> str:
    """Resolve automaticamente a URI PostgreSQL/Supabase via secrets, ambiente, .env ou Colab."""
    # 1. st.secrets
    try:
        for chave in CHAVES_URI_DB:
            if chave in st.secrets and str(st.secrets[chave]).strip():
                return str(st.secrets[chave]).strip()
    except Exception:
        pass

    # 2. Variáveis de ambiente
    for chave in CHAVES_URI_DB:
        val = os.environ.get(chave, "").strip()
        if val:
            return val

    # 3. Arquivo .env local
    dotenv_vars = _ler_dotenv_se_existir(".env")
    for chave in CHAVES_URI_DB:
        val = dotenv_vars.get(chave, "").strip()
        if val:
            os.environ.setdefault(chave, val)
            return val

    # 4. Secrets do Google Colab (userdata)
    for chave in CHAVES_URI_DB:
        val = _ler_colab_userdata(chave)
        if val:
            os.environ.setdefault(chave, val)
            return val

    # 5. Sessão ativa do Streamlit
    if _rodando_no_streamlit() and "gadfiscal_db_url" in st.session_state:
        val_sess = str(st.session_state["gadfiscal_db_url"]).strip()
        if val_sess:
            return val_sess

    return ""


def _ler_df_seguro(conn: Any, sql: str, params: tuple[Any, ...] | None = None) -> pd.DataFrame:
    try:
        if params:
            return pd.read_sql_query(sql, conn, params=params)
        return pd.read_sql_query(sql, conn)
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        return pd.DataFrame()


@st.cache_data(ttl=120, show_spinner=False)
def carregar_dados(db_url: str) -> dict[str, pd.DataFrame]:
    vazio = {
        "resumo": pd.DataFrame(),
        "divergencias": pd.DataFrame(),
        "itens_ibscbs": pd.DataFrame(),
        "por_uf": pd.DataFrame(),
        "por_regra": pd.DataFrame(),
        "regras": pd.DataFrame(),
        "logs_importacao": pd.DataFrame(),
    }
    if not db_url:
        return vazio

    try:
        with psycopg.connect(db_url) as conn:
            resumo = _ler_df_seguro(conn, "SELECT * FROM public.vw_gadfiscal_resumo LIMIT 50")
            if resumo.empty:
                resumo = _ler_df_seguro(
                    conn,
                    """
                    SELECT
                        COUNT(DISTINCT d.chave_acesso) AS total_documentos,
                        COUNT(i.id) AS total_itens,
                        COALESCE(SUM(DISTINCT d.v_nf), 0)::numeric(14,2) AS soma_v_nf,
                        0::bigint AS divergencias_reais
                    FROM public.nfe_documentos d
                    LEFT JOIN public.nfe_itens_ibscbs i ON i.documento_id = d.id
                    """,
                )

            divergencias = _ler_df_seguro(
                conn, "SELECT * FROM public.vw_gadfiscal_divergencias_reais LIMIT 5000"
            )
            itens_ibscbs = _ler_df_seguro(
                conn, "SELECT * FROM public.nfe_itens_ibscbs ORDER BY id DESC LIMIT 5000"
            )
            por_uf = _ler_df_seguro(conn, "SELECT * FROM public.vw_gadfiscal_por_uf LIMIT 200")
            por_regra = _ler_df_seguro(conn, "SELECT * FROM public.vw_gadfiscal_por_regra LIMIT 200")
            regras = _ler_df_seguro(
                conn, "SELECT * FROM public.config_regras_fiscais ORDER BY id DESC LIMIT 200"
            )
            logs_imp = _ler_df_seguro(
                conn, "SELECT * FROM public.log_importacoes_nfe ORDER BY id DESC LIMIT 100"
            )

            return {
                "resumo": resumo,
                "divergencias": divergencias,
                "itens_ibscbs": itens_ibscbs,
                "por_uf": por_uf,
                "por_regra": por_regra,
                "regras": regras,
                "logs_importacao": logs_imp,
            }
    except Exception as exc:
        if _rodando_no_streamlit():
            st.warning(f"Aviso ao consultar o banco Supabase: {exc}")
        return vazio


def invalidar_cache_gadfiscal() -> None:
    try:
        carregar_dados.clear()
    except Exception:
        pass
    try:
        st.cache_data.clear()
    except Exception:
        pass


def gerar_excel_gadfiscal(dados: dict[str, pd.DataFrame]) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        escreveu_alguma = False
        for chave, df in dados.items():
            if df is not None and not df.empty:
                df_export = df.copy()
                for col in df_export.select_dtypes(include=["datetimetz"]).columns:
                    df_export[col] = df_export[col].dt.tz_localize(None)
                nome_aba = NOMES_ABAS_EXCEL.get(chave, chave)[:31]
                df_export.to_excel(writer, sheet_name=nome_aba, index=False)
                escreveu_alguma = True
        if not escreveu_alguma:
            pd.DataFrame([{"aviso": "Sem registros para exportar"}]).to_excel(
                writer, sheet_name="Resumo", index=False
            )
    buffer.seek(0)
    return buffer.getvalue()


def botao_exportar_excel_gadfiscal(
    dados: dict[str, pd.DataFrame],
    key: str = "btn_exportar_xlsx_gadfiscal",
) -> None:
    xlsx_bytes = gerar_excel_gadfiscal(dados)
    nome_arquivo = f"gadfiscal_auditoria_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    st.download_button(
        label="📥 Exportar Auditoria (.xlsx)",
        data=xlsx_bytes,
        file_name=nome_arquivo,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=key,
        use_container_width=True,
    )


def renderizar_comparativo_achado(df_div: pd.DataFrame, key_prefix: str = "achado_comp") -> None:
    if df_div is None or df_div.empty:
        st.info("Nenhuma divergência encontrada para os filtros selecionados.")
        return

    st.markdown("### Inspeção do Achado")
    rotulos = [
        f"#{r.get('achado_id', idx + 1)} | Doc {r.get('documento_id', '-')} | Item {r.get('n_item', '-')} | {r.get('regra', '-')}"
        for idx, (_, r) in enumerate(df_div.iterrows())
    ]
    escolha = st.selectbox(
        "Selecione uma divergência para detalhar",
        options=rotulos,
        key=f"{key_prefix}_select",
    )
    row = df_div.iloc[rotulos.index(escolha)]

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Documento", str(row.get("documento_id", "-")))
    m2.metric(
        "Item / NCM / CFOP",
        f"{row.get('n_item', '-')} • {row.get('ncm', '-')} • {row.get('cfop', '-')}",
    )
    m3.metric(
        "UF Origem → Destino",
        f"{row.get('uf_origem', '-')} → {row.get('uf_destino', '-')}",
    )
    m4.metric("Regra", str(row.get("regra", "-")))

    if "emitente" in row and pd.notna(row["emitente"]) and str(row["emitente"]).strip():
        st.caption(f"**Emitente:** {row['emitente']}")
    if "detalhe" in row and pd.notna(row["detalhe"]) and str(row["detalhe"]).strip():
        st.info(str(row["detalhe"]))

    pares_tributos = [
        ("CBS", "v_cbs", "v_cbs_calculado"),
        ("IBS UF", "v_ibs_uf_informado", "v_ibs_uf_calculado"),
        ("IBS Mun", "v_ibs_mun_informado", "v_ibs_mun_calculado"),
        ("Imposto Seletivo (IS)", "v_is", "v_is_calculado"),
    ]

    linhas_comp = []
    for nome_trib, col_inf, col_calc in pares_tributos:
        tem_inf = col_inf in row and pd.notna(row[col_inf])
        tem_calc = col_calc in row and pd.notna(row[col_calc])
        if tem_inf or tem_calc:
            v_inf = float(row[col_inf] or 0.0) if tem_inf else 0.0
            v_calc = float(row[col_calc] or 0.0) if tem_calc else 0.0
            linhas_comp.append({
                "Tributo": nome_trib,
                "Informado no XML": formatar_moeda_br(v_inf),
                "Recalculado / Esperado": formatar_moeda_br(v_calc),
                "Diferença": formatar_moeda_br(v_inf - v_calc),
            })

    if linhas_comp:
        st.dataframe(pd.DataFrame(linhas_comp), use_container_width=True, hide_index=True)
    elif "valor_ref" in row and pd.notna(row["valor_ref"]):
        st.metric("Valor de Referência", formatar_moeda_br(float(row["valor_ref"] or 0.0)))


def aplicar_filtros_e_paginar(
    df: pd.DataFrame,
    chave_prefixo: str,
    uf_origem: str = "TODAS",
    uf_destino: str = "TODAS",
    regra: str = "TODAS",
    busca_doc: str = "",
) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()

    filtrado = df.copy()
    if uf_origem != "TODAS" and "uf_origem" in filtrado.columns:
        filtrado = filtrado[filtrado["uf_origem"].fillna("") == uf_origem]
    if uf_destino != "TODAS" and "uf_destino" in filtrado.columns:
        filtrado = filtrado[filtrado["uf_destino"].fillna("") == uf_destino]
    if regra != "TODAS" and "regra" in filtrado.columns:
        filtrado = filtrado[filtrado["regra"].fillna("") == regra]
    if busca_doc.strip():
        termo = busca_doc.strip().lower()
        cols_busca = [
            c
            for c in ["documento_id", "chave_nfe", "emitente", "x_prod", "ncm"]
            if c in filtrado.columns
        ]
        if cols_busca:
            mascara = pd.Series(False, index=filtrado.index)
            for c in cols_busca:
                mascara = mascara | filtrado[c].astype(str).str.lower().str.contains(termo, na=False)
            filtrado = filtrado[mascara]

    total_linhas = len(filtrado)
    if total_linhas == 0:
        return filtrado

    c_tam, c_pag, c_info = st.columns([0.25, 0.25, 0.5])
    with c_tam:
        tam_pagina = st.selectbox(
            "Linhas por página",
            options=OPCOES_LINHAS,
            index=4,
            key=f"{chave_prefixo}_tam_pag",
        )
    total_paginas = max(1, (total_linhas + tam_pagina - 1) // tam_pagina)
    with c_pag:
        pagina = st.number_input(
            "Página",
            min_value=1,
            max_value=total_paginas,
            value=1,
            step=1,
            key=f"{chave_prefixo}_num_pag",
        )
    inicio = (int(pagina) - 1) * int(tam_pagina)
    fim = inicio + int(tam_pagina)
    with c_info:
        st.markdown(
            f"<div style='padding-top: 1.85rem; font-size: 0.9rem;'>Exibindo <b>{inicio + 1}–{min(fim, total_linhas)}</b> de <b>{formatar_inteiro_br(total_linhas)}</b> registros (pág. {int(pagina)}/{total_paginas})</div>",
            unsafe_allow_html=True,
        )

    return filtrado.iloc[inicio:fim]


def coletar_xmls_dos_uploads(uploads: list[Any]) -> tuple[list[tuple[str, bytes]], list[str]]:
    xmls: list[tuple[str, bytes]] = []
    erros: list[str] = []

    for arq in uploads or []:
        nome = getattr(arq, "name", "arquivo")
        raw = arq.getvalue() if hasattr(arq, "getvalue") else arq.read()
        lower = nome.lower()

        if lower.endswith(".xml"):
            xmls.append((nome, raw))
        elif lower.endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                    for info in zf.infolist():
                        if not info.is_dir() and info.filename.lower().endswith(".xml"):
                            xmls.append((f"{nome}:{info.filename}", zf.read(info.filename)))
            except Exception as exc:
                erros.append(f"Erro ao ler ZIP '{nome}': {exc}")
        elif lower.endswith((".tar", ".tar.gz", ".tgz", ".gz")):
            try:
                modo = "r:gz" if lower.endswith((".tar.gz", ".tgz")) else "r:*"
                with tarfile.open(fileobj=io.BytesIO(raw), mode=modo) as tf:
                    for membro in tf.getmembers():
                        if membro.isfile() and membro.name.lower().endswith(".xml"):
                            f_obj = tf.extractfile(membro)
                            if f_obj is not None:
                                xmls.append((f"{nome}:{membro.name}", f_obj.read()))
            except Exception as exc:
                erros.append(f"Erro ao ler TAR '{nome}': {exc}")
        else:
            erros.append(f"Formato não suportado automaticamente: '{nome}'")

    return xmls, erros


def parsear_xml_nfe(nome_arquivo: str, conteudo_xml: bytes) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    raiz = ET.fromstring(conteudo_xml)

    inf_nfe = None
    for elem in raiz.iter():
        if _tag_sem_ns(elem.tag) == "infNFe":
            inf_nfe = elem
            break
    if inf_nfe is None:
        raise ValueError(f"Tag <infNFe> não encontrada em {nome_arquivo}")

    chave_id = inf_nfe.attrib.get("Id", "").replace("NFe", "").strip()
    chave_nfe = _texto_elem(raiz, "protNFe/infProt/chNFe") or chave_id or nome_arquivo

    tp_nf = _texto_elem(inf_nfe, "ide/tpNF")
    fin_nfe = _texto_elem(inf_nfe, "ide/finNFe")
    data_emissao = _texto_elem(inf_nfe, "ide/dhEmi") or _texto_elem(inf_nfe, "ide/dEmi")

    cnpj_emit = _texto_elem(inf_nfe, "emit/CNPJ") or _texto_elem(inf_nfe, "emit/CPF")
    nome_emit = _texto_elem(inf_nfe, "emit/xNome")
    crt_emit = _texto_elem(inf_nfe, "emit/CRT")
    uf_orig = _texto_elem(inf_nfe, "emit/enderEmit/UF")

    uf_dest = _texto_elem(inf_nfe, "dest/enderDest/UF")
    v_nf = _float_elem(inf_nfe, "total/ICMSTot/vNF")
    v_prod_total_nf = _float_elem(inf_nfe, "total/ICMSTot/vProd")

    cabecalho: dict[str, Any] = {
        "documento_id": chave_nfe,
        "chave_nfe": chave_nfe,
        "tp_nf": tp_nf,
        "fin_nfe": fin_nfe,
        "data_emissao": data_emissao or None,
        "cnpj_emitente": cnpj_emit,
        "nome_emitente": nome_emit,
        "crt_emit": crt_emit,
        "uf_origem": uf_orig,
        "uf_destino": uf_dest,
        "v_nf": v_nf,
        "v_prod_total_nf": v_prod_total_nf,
        "hash_xml": hashlib.sha256(conteudo_xml).hexdigest(),
    }

    itens: list[dict[str, Any]] = []
    for det in inf_nfe.findall("*"):
        if _tag_sem_ns(det.tag) != "det":
            continue
        n_item = det.attrib.get("nItem", str(len(itens) + 1))
        c_prod = _texto_elem(det, "prod/cProd")
        x_prod = _texto_elem(det, "prod/xProd")
        ncm = _texto_elem(det, "prod/NCM")
        cfop = _texto_elem(det, "prod/CFOP")
        u_com = _texto_elem(det, "prod/uCom")
        q_com = _float_elem(det, "prod/qCom")
        v_un_com = _float_elem(det, "prod/vUnCom")
        v_prod = _float_elem(det, "prod/vProd")

        cst_ibscbs = ""
        c_class_trib = ""
        v_bc_ibscbs = 0.0
        p_ibs_uf = 0.0
        v_ibs_uf = 0.0
        p_ibs_mun = 0.0
        v_ibs_mun = 0.0
        p_cbs = 0.0
        v_cbs = 0.0
        v_ibs_mono = 0.0
        v_cbs_mono = 0.0
        c_cred_pres = ""
        v_cred_pres = 0.0
        v_bc_is = 0.0
        p_is = 0.0
        v_is = 0.0
        tem_ibscbs = False

        for sub in det.iter():
            tag = _tag_sem_ns(sub.tag)
            if tag in ("IBSCBS", "gIBSCBS"):
                tem_ibscbs = True
                if not cst_ibscbs:
                    cst_ibscbs = _texto_elem(sub, "CST")
                if not c_class_trib:
                    c_class_trib = _texto_elem(sub, "cClassTrib")
                if v_bc_ibscbs == 0.0:
                    v_bc_ibscbs = _float_elem(sub, "vBC", "gIBSCBS/vBC")
            elif tag == "gIBSUF":
                tem_ibscbs = True
                p_ibs_uf = _float_elem(sub, "pIBSUF")
                v_ibs_uf = _float_elem(sub, "vIBSUF")
            elif tag == "gIBSMun":
                tem_ibscbs = True
                p_ibs_mun = _float_elem(sub, "pIBSMun")
                v_ibs_mun = _float_elem(sub, "vIBSMun")
            elif tag == "gCBS":
                tem_ibscbs = True
                p_cbs = _float_elem(sub, "pCBS")
                v_cbs = _float_elem(sub, "vCBS")
            elif tag in ("gIBSCBSMono", "gMono"):
                tem_ibscbs = True
                v_ibs_mono += _float_elem(sub, "vIBSMono")
                v_cbs_mono += _float_elem(sub, "vCBSMono")
            elif tag in ("gCredPres", "gIBSCredPres", "gCBSCredPres"):
                tem_ibscbs = True
                if not c_cred_pres:
                    c_cred_pres = _texto_elem(sub, "cCredPres")
                v_cred_pres += _float_elem(sub, "vCredPres")
            elif tag in ("IS", "gIS"):
                v_bc_is = _float_elem(sub, "vBCIS", "vBC")
                p_is = _float_elem(sub, "pIS")
                v_is = _float_elem(sub, "vIS")

        itens.append({
            "documento_id": chave_nfe,
            "chave_nfe": chave_nfe,
            "cnpj_emitente": cnpj_emit,
            "nome_emitente": nome_emit,
            "crt_emit": crt_emit,
            "fin_nfe": fin_nfe,
            "data_emissao": data_emissao or None,
            "uf_origem": uf_orig,
            "uf_destino": uf_dest,
            "v_nf": v_nf,
            "v_prod_total_nf": v_prod_total_nf,
            "n_item": int(re.sub(r"\D", "", n_item) or (len(itens) + 1)),
            "c_prod": c_prod,
            "x_prod": x_prod,
            "ncm": ncm,
            "cfop": cfop,
            "u_com": u_com,
            "q_com": q_com,
            "v_un_com": v_un_com,
            "v_prod": v_prod,
            "cst_ibscbs": cst_ibscbs,
            "c_class_trib": c_class_trib,
            "v_bc_ibscbs": v_bc_ibscbs,
            "p_ibs_uf": p_ibs_uf,
            "v_ibs_uf": v_ibs_uf,
            "p_ibs_mun": p_ibs_mun,
            "v_ibs_mun": v_ibs_mun,
            "p_cbs": p_cbs,
            "v_cbs": v_cbs,
            "v_ibs_mono": v_ibs_mono,
            "v_cbs_mono": v_cbs_mono,
            "c_cred_pres": c_cred_pres,
            "v_cred_pres": v_cred_pres,
            "v_bc_is": v_bc_is,
            "p_is": p_is,
            "v_is": v_is,
            "tem_ibscbs": tem_ibscbs,
        })

    return cabecalho, itens


def auditar_nfe_ibscbs(
    cabecalhos: list[dict[str, Any]],
    todos_itens: list[dict[str, Any]],
    cenario_transicao: str = "2026_teste",
) -> pd.DataFrame:
    achados: list[dict[str, Any]] = []

    def add_achado(
        doc_id: str,
        n_item: int | str,
        emitente: str,
        uf_orig: str,
        uf_dest: str,
        cfop: str,
        ncm: str,
        cst: str,
        cclass: str,
        severidade: str,
        regra: str,
        detalhe: str,
        valor_ref: float = 0.0,
        extras: dict[str, Any] | None = None,
    ) -> None:
        base = {
            "achado_id": len(achados) + 1,
            "documento_id": doc_id,
            "n_item": n_item,
            "emitente": emitente,
            "uf_origem": uf_orig,
            "uf_destino": uf_dest,
            "cfop": cfop,
            "ncm": ncm,
            "cst_ibscbs": cst,
            "c_class_trib": cclass,
            "severidade": severidade,
            "regra": regra,
            "detalhe": detalhe,
            "valor_ref": round(float(valor_ref or 0.0), 2),
        }
        if extras:
            base.update(extras)
        achados.append(base)

    itens_por_doc: dict[str, list[dict[str, Any]]] = {}
    for it in todos_itens:
        chave_doc = str(it.get("documento_id") or it.get("chave_nfe") or "")
        itens_por_doc.setdefault(chave_doc, []).append(it)

    for cab in cabecalhos:
        doc_id = str(cab.get("documento_id") or cab.get("chave_nfe") or "")
        v_prod_tot = float(cab.get("v_prod_total_nf") or 0.0)
        lista_it = itens_por_doc.get(doc_id, [])
        soma_itens = sum(float(x.get("v_prod") or 0.0) for x in lista_it)
        emitente_txt = " - ".join(
            [p for p in [str(cab.get("cnpj_emitente") or "").strip(), str(cab.get("nome_emitente") or "").strip()] if p]
        )
        uf_o = str(cab.get("uf_origem") or "").strip().upper()
        uf_d = str(cab.get("uf_destino") or "").strip().upper()

        if v_prod_tot > 0 and abs(v_prod_tot - soma_itens) > 0.05:
            add_achado(
                doc_id=doc_id,
                n_item=0,
                emitente=emitente_txt,
                uf_orig=uf_o,
                uf_dest=uf_d,
                cfop="",
                ncm="",
                cst="",
                cclass="",
                severidade="MEDIO",
                regra="TOTAL_PRODUTOS_VS_ITENS",
                detalhe=f"vProd total da NF ({v_prod_tot:.2f}) difere da soma dos itens ({soma_itens:.2f}).",
                valor_ref=abs(v_prod_tot - soma_itens),
            )

    tolerancia = 0.03 if cenario_transicao == "2026_teste" else 0.02

    for it in todos_itens:
        doc_id = str(it.get("documento_id") or it.get("chave_nfe") or "")
        n_item = it.get("n_item", 0)
        emitente_txt = " - ".join(
            [p for p in [str(it.get("cnpj_emitente") or "").strip(), str(it.get("nome_emitente") or "").strip()] if p]
        )
        uf_o = str(it.get("uf_origem") or "").strip().upper()
        uf_d = str(it.get("uf_destino") or "").strip().upper()
        cfop = str(it.get("cfop") or "").strip()
        ncm = str(it.get("ncm") or "").strip()
        cst = str(it.get("cst_ibscbs") or "").strip()
        cclass = str(it.get("c_class_trib") or "").strip()
        v_prod = float(it.get("v_prod") or 0.0)

        if cfop.startswith("5") and uf_o and uf_d and uf_o != uf_d:
            add_achado(
                doc_id, n_item, emitente_txt, uf_o, uf_d, cfop, ncm, cst, cclass,
                "ALTO", "CFOP_UF_INTERESTADUAL",
                f"CFOP interno ({cfop}) utilizado em operação interestadual ({uf_o} -> {uf_d}).",
                v_prod,
            )
        elif cfop.startswith("6") and uf_o and uf_d and uf_o == uf_d:
            add_achado(
                doc_id, n_item, emitente_txt, uf_o, uf_d, cfop, ncm, cst, cclass,
                "ALTO", "CFOP_UF_INTERNA",
                f"CFOP interestadual ({cfop}) utilizado em operação interna ({uf_o} -> {uf_d}).",
                v_prod,
            )

        cst_dig = re.sub(r"\D", "", cst).zfill(3)[:3] if cst else ""
        cclass_dig = re.sub(r"\D", "", cclass)[:3] if cclass else ""
        if cst_dig and cclass_dig and cst_dig != cclass_dig:
            add_achado(
                doc_id, n_item, emitente_txt, uf_o, uf_d, cfop, ncm, cst, cclass,
                "MEDIO", "DIVERGENCIA_CST_VS_CCLASSTRIB",
                f"CST ({cst}) diverge do prefixo de cClassTrib ({cclass}).",
                v_prod,
            )

        v_ibs_mono = float(it.get("v_ibs_mono") or 0.0)
        v_cbs_mono = float(it.get("v_cbs_mono") or 0.0)
        v_cred_pres = float(it.get("v_cred_pres") or 0.0)
        isento_padrao = (v_ibs_mono > 0 or v_cbs_mono > 0) or (v_cred_pres > 0)

        v_bc = float(it.get("v_bc_ibscbs") or 0.0)
        p_cbs = float(it.get("p_cbs") or 0.0)
        v_cbs_inf = float(it.get("v_cbs") or 0.0)
        v_cbs_calc = round(v_bc * (p_cbs / 100.0), 2)

        p_ibs_uf = float(it.get("p_ibs_uf") or 0.0)
        v_ibs_uf_inf = float(it.get("v_ibs_uf") or 0.0)
        v_ibs_uf_calc = round(v_bc * (p_ibs_uf / 100.0), 2)

        p_ibs_mun = float(it.get("p_ibs_mun") or 0.0)
        v_ibs_mun_inf = float(it.get("v_ibs_mun") or 0.0)
        v_ibs_mun_calc = round(v_bc * (p_ibs_mun / 100.0), 2)

        if not isento_padrao:
            if abs(v_cbs_inf - v_cbs_calc) > tolerancia:
                add_achado(
                    doc_id, n_item, emitente_txt, uf_o, uf_d, cfop, ncm, cst, cclass,
                    "ALTO", "RECALCULO_CBS",
                    f"CBS informado ({v_cbs_inf:.2f}) difere do calculado ({v_cbs_calc:.2f}) sobre BC {v_bc:.2f} a {p_cbs:.4f}%.",
                    abs(v_cbs_inf - v_cbs_calc),
                    extras={"v_cbs": v_cbs_inf, "v_cbs_calculado": v_cbs_calc},
                )
            if abs(v_ibs_uf_inf - v_ibs_uf_calc) > tolerancia:
                add_achado(
                    doc_id, n_item, emitente_txt, uf_o, uf_d, cfop, ncm, cst, cclass,
                    "ALTO", "RECALCULO_IBS_UF",
                    f"IBS UF informado ({v_ibs_uf_inf:.2f}) difere do calculado ({v_ibs_uf_calc:.2f}) sobre BC {v_bc:.2f} a {p_ibs_uf:.4f}%.",
                    abs(v_ibs_uf_inf - v_ibs_uf_calc),
                    extras={"v_ibs_uf_informado": v_ibs_uf_inf, "v_ibs_uf_calculado": v_ibs_uf_calc},
                )
            if abs(v_ibs_mun_inf - v_ibs_mun_calc) > tolerancia:
                add_achado(
                    doc_id, n_item, emitente_txt, uf_o, uf_d, cfop, ncm, cst, cclass,
                    "ALTO", "RECALCULO_IBS_MUN",
                    f"IBS Mun informado ({v_ibs_mun_inf:.2f}) difere do calculado ({v_ibs_mun_calc:.2f}) sobre BC {v_bc:.2f} a {p_ibs_mun:.4f}%.",
                    abs(v_ibs_mun_inf - v_ibs_mun_calc),
                    extras={"v_ibs_mun_informado": v_ibs_mun_inf, "v_ibs_mun_calculado": v_ibs_mun_calc},
                )

        v_bc_is = float(it.get("v_bc_is") or 0.0)
        p_is = float(it.get("p_is") or 0.0)
        v_is_inf = float(it.get("v_is") or 0.0)
        v_is_calc = round(v_bc_is * (p_is / 100.0), 2)
        if (v_bc_is > 0 or p_is > 0 or v_is_inf > 0) and abs(v_is_inf - v_is_calc) > tolerancia:
            add_achado(
                doc_id, n_item, emitente_txt, uf_o, uf_d, cfop, ncm, cst, cclass,
                "ALTO", "RECALCULO_IMPOSTO_SELETIVO",
                f"IS informado ({v_is_inf:.2f}) difere do calculado ({v_is_calc:.2f}) sobre BC IS {v_bc_is:.2f} a {p_is:.4f}%.",
                abs(v_is_inf - v_is_calc),
                extras={"v_is": v_is_inf, "v_is_calculado": v_is_calc},
            )

    return pd.DataFrame(achados)


def salvar_importacao_nfe_supabase(
    db_url: str,
    cabecalhos: list[dict[str, Any]],
    todos_itens: list[dict[str, Any]],
    nome_origem: str = "upload_xml",
    tipo_origem: str = "xml",
    usuario_responsavel: str = "master",
) -> dict[str, int]:
    lote_raw = f"{nome_origem}|{usuario_responsavel}|{datetime.now().isoformat()}|{len(cabecalhos)}".encode("utf-8")
    hash_lote = hashlib.sha256(lote_raw).hexdigest()

    docs_lidos = len(cabecalhos)
    docs_inseridos = 0
    docs_ignorados = 0
    itens_inseridos = 0

    itens_por_chave: dict[str, list[dict[str, Any]]] = {}
    for it in todos_itens:
        chave_doc = str(it.get("chave_nfe") or it.get("documento_id") or "")
        itens_por_chave.setdefault(chave_doc, []).append(it)

    with psycopg.connect(db_url) as conn:
        with conn.cursor() as cur:
            for cab in cabecalhos:
                chave_nfe = str(cab.get("chave_nfe") or cab.get("documento_id") or "").strip()
                if not chave_nfe:
                    docs_ignorados += 1
                    continue

                hash_chave = hashlib.sha256(chave_nfe.encode("utf-8")).hexdigest()
                hash_xml = str(cab.get("hash_xml") or hash_chave)

                cur.execute(
                    """
                    SELECT id FROM public.nfe_documentos
                    WHERE hash_chave_acesso = %s OR hash_xml = %s OR chave_acesso = %s
                    LIMIT 1
                    """,
                    (hash_chave, hash_xml, chave_nfe),
                )
                if cur.fetchone():
                    docs_ignorados += 1
                    continue

                try:
                    cur.execute(
                        """
                        INSERT INTO public.nfe_documentos (
                            chave_acesso, tp_nf, fin_nfe, data_emissao,
                            uf_origem, uf_destino, emitente_cnpj, v_nf,
                            hash_xml, hash_chave_acesso, importado_por
                        )
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                        ON CONFLICT DO NOTHING
                        RETURNING id
                        """,
                        (
                            chave_nfe,
                            cab.get("tp_nf"),
                            cab.get("fin_nfe"),
                            cab.get("data_emissao"),
                            cab.get("uf_origem"),
                            cab.get("uf_destino"),
                            cab.get("cnpj_emitente"),
                            cab.get("v_nf", 0.0),
                            hash_xml,
                            hash_chave,
                            usuario_responsavel,
                        ),
                    )
                    doc_row = cur.fetchone()
                except Exception:
                    conn.rollback()
                    cur.execute(
                        """
                        INSERT INTO public.nfe_documentos (
                            chave_acesso, tp_nf, fin_nfe, data_emissao,
                            uf_origem, uf_destino, emitente_cnpj, v_nf,
                            hash_xml, hash_chave_acesso, importado_por
                        )
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                        RETURNING id
                        """,
                        (
                            chave_nfe,
                            cab.get("tp_nf"),
                            cab.get("fin_nfe"),
                            cab.get("data_emissao"),
                            cab.get("uf_origem"),
                            cab.get("uf_destino"),
                            cab.get("cnpj_emitente"),
                            cab.get("v_nf", 0.0),
                            hash_xml,
                            hash_chave,
                            usuario_responsavel,
                        ),
                    )
                    doc_row = cur.fetchone()

                if not doc_row:
                    docs_ignorados += 1
                    continue

                doc_db_id = doc_row[0]
                docs_inseridos += 1

                for it in itens_por_chave.get(chave_nfe, []):
                    cur.execute(
                        """
                        INSERT INTO public.nfe_itens_ibscbs (
                            documento_id, cnpj_emitente, nome_emitente, crt_emit, fin_nfe,
                            data_emissao, uf_origem, uf_destino, v_nf, v_prod_total_nf,
                            n_item, c_prod, x_prod, ncm, cfop, u_com, q_com, v_un_com, v_prod,
                            cst_ibscbs, c_class_trib, v_bc_ibscbs,
                            p_ibs_uf, v_ibs_uf, p_ibs_mun, v_ibs_mun, p_cbs, v_cbs,
                            v_ibs_mono, v_cbs_mono, c_cred_pres, v_cred_pres,
                            v_bc_is, p_is, v_is, tem_ibscbs
                        )
                        VALUES (
                            %s, %s, %s, %s, %s,
                            %s, %s, %s, %s, %s,
                            %s, %s, %s, %s, %s, %s, %s, %s, %s,
                            %s, %s, %s,
                            %s, %s, %s, %s, %s, %s,
                            %s, %s, %s, %s,
                            %s, %s, %s, %s
                        )
                        """,
                        (
                            doc_db_id,
                            it.get("cnpj_emitente"),
                            it.get("nome_emitente"),
                            it.get("crt_emit"),
                            it.get("fin_nfe"),
                            it.get("data_emissao"),
                            it.get("uf_origem"),
                            it.get("uf_destino"),
                            it.get("v_nf"),
                            it.get("v_prod_total_nf"),
                            it.get("n_item"),
                            it.get("c_prod"),
                            it.get("x_prod"),
                            it.get("ncm"),
                            it.get("cfop"),
                            it.get("u_com"),
                            it.get("q_com"),
                            it.get("v_un_com"),
                            it.get("v_prod"),
                            it.get("cst_ibscbs"),
                            it.get("c_class_trib"),
                            it.get("v_bc_ibscbs"),
                            it.get("p_ibs_uf"),
                            it.get("v_ibs_uf"),
                            it.get("p_ibs_mun"),
                            it.get("v_ibs_mun"),
                            it.get("p_cbs"),
                            it.get("v_cbs"),
                            it.get("v_ibs_mono"),
                            it.get("v_cbs_mono"),
                            it.get("c_cred_pres"),
                            it.get("v_cred_pres"),
                            it.get("v_bc_is"),
                            it.get("p_is"),
                            it.get("v_is"),
                            it.get("tem_ibscbs", False),
                        ),
                    )
                    itens_inseridos += 1

            cur.execute(
                """
                INSERT INTO public.log_importacoes_nfe (
                    nome_origem, tipo_origem, hash_lote, usuario_responsavel,
                    total_documentos_lidos, documentos_inseridos, documentos_ignorados,
                    itens_inseridos, status_execucao, mensagem_detalhe
                )
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    nome_origem,
                    tipo_origem,
                    hash_lote,
                    usuario_responsavel,
                    docs_lidos,
                    docs_inseridos,
                    docs_ignorados,
                    itens_inseridos,
                    "SUCESSO",
                    f"Lote processado: {docs_inseridos} inseridos, {docs_ignorados} ignorados, {itens_inseridos} itens.",
                ),
            )
        conn.commit()

    invalidar_cache_gadfiscal()
    return {
        "documentos_lidos": docs_lidos,
        "documentos_inseridos": docs_inseridos,
        "documentos_ignorados": docs_ignorados,
        "itens_inseridos": itens_inseridos,
    }


def registrar_acao_master(
    db_url: str,
    usuario_master: str,
    acao: str,
    alvo_tipo: str = "sistema",
    alvo_identificador: str = "",
    detalhes: dict[str, Any] | None = None,
) -> None:
    if not db_url:
        return
    with psycopg.connect(db_url) as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO public.auditoria_acoes_master (
                    usuario_master, acao, alvo_tipo, alvo_identificador, detalhes
                )
                VALUES (%s, %s, %s, %s, %s::jsonb)
                """,
                (
                    usuario_master,
                    acao,
                    alvo_tipo,
                    alvo_identificador,
                    json.dumps(detalhes or {}, ensure_ascii=False),
                ),
            )
        conn.commit()
    invalidar_cache_gadfiscal()


def _verificar_senha(senha_digitada: str, senha_esperada: str) -> bool:
    if not senha_esperada:
        return False
    return hmac.compare_digest(senha_digitada.encode("utf-8"), senha_esperada.encode("utf-8"))


def exigir_login() -> tuple[str, str]:
    if not _rodando_no_streamlit():
        return ("master", "master")

    if "gadfiscal_auth" in st.session_state:
        auth = st.session_state["gadfiscal_auth"]
        return auth.get("usuario", "operador"), auth.get("perfil", "operador")

    senha_master = (
        os.environ.get("GADFISCAL_MASTER_SENHA")
        or os.environ.get("GADFICAL_MASTER_SENHA")
        or "master123"
    )
    senha_operador = os.environ.get("GADFISCAL_OP_SENHA") or "auditor123"

    st.markdown("## 🔐 GADFISCAL — Acesso ao Sistema")
    with st.form("form_login_gadfiscal"):
        usuario = st.text_input("Usuário", value="auditor")
        senha = st.text_input("Senha", type="password")
        enviar = st.form_submit_button("Entrar", type="primary")
        if enviar:
            u_clean = (usuario or "").strip()
            if u_clean.lower() == "master" and _verificar_senha(senha, senha_master):
                st.session_state["gadfiscal_auth"] = {"usuario": u_clean, "perfil": "master"}
                st.rerun()
            elif _verificar_senha(senha, senha_operador) or _verificar_senha(senha, senha_master):
                perfil = "master" if _verificar_senha(senha, senha_master) else "operador"
                st.session_state["gadfiscal_auth"] = {"usuario": u_clean or "operador", "perfil": perfil}
                st.rerun()
            else:
                st.error("Credenciais inválidas.")
    st.stop()
    return ("operador", "operador")


def renderizar_logo_menu_sistema(usuario: str, eh_master: bool) -> None:
    if not _rodando_no_streamlit():
        return
    with st.sidebar:
        st.markdown("### 🛡️ GADFISCAL")
        st.caption(f"Usuário: **{usuario}** | Perfil: **{'MASTER' if eh_master else 'OPERADOR'}**")
        db_atual = get_database_url()
        if db_atual:
            st.success("URI Supabase conectada automaticamente.")
        else:
            url_input = st.text_input(
                "Conexão PostgreSQL / Supabase (URI)",
                value="",
                type="password",
                key="sidebar_db_uri",
                help="Opcional se já estiver configurada em secrets, variável de ambiente ou .env.",
            )
            if url_input.strip():
                st.session_state["gadfiscal_db_url"] = url_input.strip()
                invalidar_cache_gadfiscal()
                st.rerun()
        if st.button("🚪 Sair", key="btn_logout_gadfiscal", use_container_width=True):
            st.session_state.pop("gadfiscal_auth", None)
            st.rerun()


def renderizar_painel_gadfiscal() -> None:
    if not _rodando_no_streamlit():
        print("GADFISCAL carregado com sucesso no ambiente Colab.")
        print("Para abrir a interface visual Streamlit, rode com `streamlit run app.py`.")
        return

    usuario_logado, perfil_usuario = exigir_login()
    eh_master = perfil_usuario == "master"
    renderizar_logo_menu_sistema(usuario_logado, eh_master)

    badge_master = (
        '<span style="background:#b91c1c;color:#fff;padding:2px 8px;border-radius:6px;font-size:0.75rem;margin-left:8px;">MODO MASTER</span>'
        if eh_master
        else ""
    )
    st.markdown(
        f"""
        <div style="padding: 1rem 1.25rem; border-radius: 10px; background: #0f172a; color: #f8fafc; margin-bottom: 1rem;">
            <div style="font-size: 0.78rem; letter-spacing: 0.04em; color: #93c5fd;">
                REFORMA TRIBUTÁRIA • IBS / CBS / IS {badge_master}
            </div>
            <h1 style="margin: 0.25rem 0 0 0; font-size: 1.6rem;">GADFISCAL — Auditoria Fiscal NF-e</h1>
            <p style="margin: 0.25rem 0 0 0; color: #cbd5e1; font-size: 0.92rem;">
                Validação de XMLs, recálculo de tributos, rastreabilidade de achados e exportação multi-aba.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    db_url = get_database_url()
    col_acao1, col_acao2, _ = st.columns([0.22, 0.25, 0.53])
    with col_acao1:
        if st.button("🔄 Atualizar dados", key="btn_atualizar_painel", use_container_width=True):
            invalidar_cache_gadfiscal()
            st.rerun()

    dados = carregar_dados(db_url) if db_url else {}
    with col_acao2:
        botao_exportar_excel_gadfiscal(dados, key="btn_exportar_topo")

    tab_resumo, tab_div, tab_itens, tab_import, tab_logs = st.tabs([
        "📊 Resumo Executivo",
        "🚨 Divergências Reais",
        "🧾 Itens IBS/CBS",
        "📤 Importar XML / Pacotes",
        "📜 Logs e Regras",
    ])

    with tab_resumo:
        df_res = dados.get("resumo", pd.DataFrame())
        if not df_res.empty:
            r0 = df_res.iloc[0]
            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Documentos", formatar_inteiro_br(r0.get("total_documentos", 0)))
            k2.metric("Itens", formatar_inteiro_br(r0.get("total_itens", 0)))
            k3.metric("Valor NF", formatar_moeda_br(r0.get("soma_v_nf", 0.0)))
            k4.metric("Divergências Reais", formatar_inteiro_br(r0.get("divergencias_reais", 0)))
            st.dataframe(df_res, use_container_width=True, hide_index=True)
        else:
            st.info("Nenhum dado de resumo encontrado no banco (configure SUPABASE_DB_URL / DATABASE_URL ou informe a URI na barra lateral).")

    with tab_div:
        df_div = dados.get("divergencias", pd.DataFrame())
        f1, f2, f3, f4 = st.columns(4)
        ufs_o = (
            ["TODAS"] + sorted(df_div["uf_origem"].dropna().astype(str).unique().tolist())
            if (not df_div.empty and "uf_origem" in df_div.columns)
            else ["TODAS"]
        )
        ufs_d = (
            ["TODAS"] + sorted(df_div["uf_destino"].dropna().astype(str).unique().tolist())
            if (not df_div.empty and "uf_destino" in df_div.columns)
            else ["TODAS"]
        )
        regras = (
            ["TODAS"] + sorted(df_div["regra"].dropna().astype(str).unique().tolist())
            if (not df_div.empty and "regra" in df_div.columns)
            else ["TODAS"]
        )

        uf_o_sel = f1.selectbox("UF Origem", ufs_o, key="div_uf_o")
        uf_d_sel = f2.selectbox("UF Destino", ufs_d, key="div_uf_d")
        regra_sel = f3.selectbox("Regra", regras, key="div_regra")
        busca_sel = f4.text_input("Buscar doc / emitente / NCM", key="div_busca")

        df_div_pag = aplicar_filtros_e_paginar(
            df_div, "tab_div_pag", uf_o_sel, uf_d_sel, regra_sel, busca_sel
        )
        st.dataframe(df_div_pag, use_container_width=True, hide_index=True)
        renderizar_comparativo_achado(
            df_div_pag if not df_div_pag.empty else df_div,
            key_prefix="comp_div",
        )

    with tab_itens:
        df_itens = dados.get("itens_ibscbs", pd.DataFrame())
        df_itens_pag = aplicar_filtros_e_paginar(df_itens, "tab_itens_pag")
        st.dataframe(df_itens_pag, use_container_width=True, hide_index=True)

    with tab_import:
        cenario = st.selectbox(
            "Cenário de tolerância na auditoria prévia",
            options=["2026_teste", "producao_estrita"],
            index=0,
            key="cenario_auditoria_xml",
        )
        uploads = st.file_uploader(
            "Envie arquivos XML ou pacotes compactados",
            type=EXTENSOES_UPLOAD,
            accept_multiple_files=True,
            key="uploader_xml_gadfiscal",
        )
        if uploads:
            xmls, erros = coletar_xmls_dos_uploads(uploads)
            for err in erros:
                st.warning(err)

            cabs, todos_it = [], []
            for nome_xml, conteudo_xml in xmls:
                try:
                    cab, itens = parsear_xml_nfe(nome_xml, conteudo_xml)
                    cabs.append(cab)
                    todos_it.extend(itens)
                except Exception as exc:
                    st.error(f"Falha ao ler {nome_xml}: {exc}")

            if cabs:
                df_previa_achados = auditar_nfe_ibscbs(cabs, todos_it, cenario_transicao=cenario)
                st.caption(
                    f"Prévia da auditoria: {len(cabs)} NF-e(s), {len(todos_it)} item(ns) e "
                    f"{len(df_previa_achados)} achado(s) detectado(s)."
                )
                if not df_previa_achados.empty:
                    st.dataframe(df_previa_achados, use_container_width=True, hide_index=True)

            if st.button("💾 Processar e Salvar no Supabase", type="primary", key="btn_salvar_xml"):
                if not db_url:
                    st.error("Informe a conexão PostgreSQL / Supabase antes de salvar.")
                else:
                    nomes_arq = ", ".join(getattr(u, "name", "arquivo") for u in uploads)
                    res_imp = salvar_importacao_nfe_supabase(
                        db_url=db_url,
                        cabecalhos=cabs,
                        todos_itens=todos_it,
                        nome_origem=nomes_arq,
                        tipo_origem="upload",
                        usuario_responsavel=usuario_logado,
                    )
                    if eh_master:
                        registrar_acao_master(
                            db_url=db_url,
                            usuario_master=usuario_logado,
                            acao="IMPORTACAO_NFE_XML",
                            alvo_tipo="lote_nfe",
                            alvo_identificador=f"{res_imp['documentos_inseridos']} docs",
                            detalhes=res_imp,
                        )
                    st.success(
                        f"Importação concluída: {res_imp['documentos_inseridos']} inseridos, "
                        f"{res_imp['documentos_ignorados']} ignorados, {res_imp['itens_inseridos']} itens."
                    )
                    st.rerun()

    with tab_logs:
        st.markdown("#### Histórico de Importações")
        df_logs = dados.get("logs_importacao", pd.DataFrame())
        if not df_logs.empty:
            st.dataframe(df_logs, use_container_width=True, hide_index=True)
        else:
            st.info("Nenhum log de importação carregado.")

        st.markdown("#### Regras Fiscais Configuradas")
        df_regras = dados.get("regras", pd.DataFrame())
        if not df_regras.empty:
            st.dataframe(df_regras, use_container_width=True, hide_index=True)
        else:
            st.info("Nenhuma regra fiscal carregada.")


if __name__ == "__main__":
    renderizar_painel_gadfiscal()
