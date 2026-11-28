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

st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal NF-e (IBS/CBS)",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.2rem;
            padding-bottom: 2.4rem;
        }
        /* Estiliza o botão popover do topo esquerdo como logo GADFISCAL */
        [data-testid="stPopover"] > button {
            background: linear-gradient(135deg, #0f172a 0%, #1d4ed8 55%, #0284c7 100%) !important;
            color: #ffffff !important;
            border: 1px solid rgba(125, 211, 252, 0.55) !important;
            border-radius: 12px !important;
            padding: 8px 16px !important;
            font-weight: 800 !important;
            letter-spacing: 0.08em !important;
            font-size: 0.95rem !important;
            box-shadow: 0 8px 20px rgba(2, 132, 199, 0.25) !important;
            transition: transform 0.15s ease, box-shadow 0.15s ease !important;
        }
        [data-testid="stPopover"] > button:hover {
            transform: translateY(-1px) !important;
            box-shadow: 0 10px 24px rgba(2, 132, 199, 0.38) !important;
            border-color: #7dd3fc !important;
        }
        .brand-tagline {
            font-size: 0.78rem;
            color: #94a3b8;
            font-weight: 600;
            letter-spacing: 0.03em;
            margin-top: 6px;
        }
        .hero-banner {
            background: linear-gradient(120deg, rgba(15, 23, 42, 0.94) 0%, rgba(30, 58, 138, 0.92) 55%, rgba(14, 116, 144, 0.88) 100%);
            border: 1px solid rgba(148, 163, 184, 0.25);
            border-radius: 16px;
            padding: 20px 24px;
            color: #f8fafc;
            box-shadow: 0 10px 25px -5px rgba(15, 23, 42, 0.25);
            margin-bottom: 14px;
        }
        .hero-badge {
            display: inline-block;
            background: rgba(56, 189, 248, 0.18);
            border: 1px solid rgba(125, 211, 252, 0.45);
            color: #e0f2fe;
            font-size: 0.78rem;
            font-weight: 600;
            letter-spacing: 0.04em;
            padding: 4px 10px;
            border-radius: 999px;
            margin-bottom: 8px;
            margin-right: 6px;
        }
        .hero-badge-master {
            display: inline-block;
            background: rgba(245, 158, 11, 0.22);
            border: 1px solid rgba(251, 191, 36, 0.65);
            color: #fef3c7;
            font-size: 0.78rem;
            font-weight: 700;
            letter-spacing: 0.04em;
            padding: 4px 10px;
            border-radius: 999px;
            margin-bottom: 8px;
        }
        .hero-title {
            font-size: 1.75rem;
            font-weight: 700;
            line-height: 1.2;
            margin: 0 0 6px 0;
            color: #ffffff;
        }
        .hero-sub {
            font-size: 0.92rem;
            color: #cbd5e1;
            margin: 0;
        }
        .login-card {
            max-width: 460px;
            margin: 2.5rem auto 1rem auto;
            background: linear-gradient(180deg, rgba(15, 23, 42, 0.95) 0%, rgba(30, 41, 59, 0.95) 100%);
            border: 1px solid rgba(148, 163, 184, 0.28);
            border-radius: 16px;
            padding: 26px 28px;
            color: #f8fafc;
            box-shadow: 0 14px 32px rgba(2, 6, 23, 0.35);
        }
        [data-testid="stMetric"] {
            background: linear-gradient(180deg, rgba(255, 255, 255, 0.04) 0%, rgba(128, 128, 128, 0.05) 100%);
            border: 1px solid rgba(148, 163, 184, 0.22);
            border-top: 4px solid #38bdf8;
            border-radius: 12px;
            padding: 14px 16px;
            box-shadow: 0 4px 12px rgba(0, 0, 0, 0.06);
            transition: transform 0.15s ease, border-color 0.15s ease;
        }
        [data-testid="stMetric"]:hover {
            transform: translateY(-2px);
            border-color: rgba(56, 189, 248, 0.55);
        }
        [data-testid="stMetricLabel"] {
            font-weight: 600;
            opacity: 0.85;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.45rem;
            font-weight: 700;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
            border-bottom: 1px solid rgba(148, 163, 184, 0.25);
            padding-bottom: 4px;
        }
        .stTabs [data-baseweb="tab"] {
            height: 42px;
            padding: 8px 18px;
            border-radius: 10px 10px 0 0;
            font-weight: 600;
            background-color: rgba(148, 163, 184, 0.08);
            border: 1px solid transparent;
        }
        .stTabs [aria-selected="true"] {
            background-color: rgba(56, 189, 248, 0.16) !important;
            border-color: rgba(56, 189, 248, 0.45) !important;
        }
        .stButton > button, .stDownloadButton > button {
            border-radius: 10px;
            font-weight: 600;
            transition: all 0.15s ease;
        }
        .resumo-faixa {
            background: rgba(56, 189, 248, 0.07);
            border: 1px solid rgba(56, 189, 248, 0.22);
            border-radius: 10px;
            padding: 10px 14px;
            margin: 8px 0 12px 0;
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


def _hash_senha(senha: str, salt: bytes = b"gadfiscal_salt_2026") -> str:
    dk = hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), salt, 120_000)
    return dk.hex()


def _verificar_senha(senha_digitada: str, senha_esperada: str) -> bool:
    if not senha_digitada or not senha_esperada:
        return False
    hash_digitado = _hash_senha(senha_digitada)
    hash_esperado = _hash_senha(senha_esperada)
    return hmac.compare_digest(hash_digitado, hash_esperado)


def validar_senha_usuario(senha: str) -> tuple[bool, str]:
    if not senha:
        return False, "Informe uma senha."
    if len(senha) < 4 or len(senha) > 6:
        return False, "A senha deve ter de 4 a 6 caracteres."
    if not re.search(r"[A-Z]", senha):
        return False, "A senha deve conter ao menos uma letra maiúscula."
    if not re.search(r"[a-z]", senha):
        return False, "A senha deve conter ao menos uma letra minúscula."
    if not re.search(r"[0-9]", senha):
        return False, "A senha deve conter ao menos um número."
    if not re.search(r"[^A-Za-z0-9]", senha):
        return False, "A senha deve conter ao menos um caractere especial."
    return True, "Senha válida."


def _carregar_credenciais_base() -> tuple[str, str, dict[str, str]]:
    master_user = "master"
    master_pass = "M@s1"
    usuarios: dict[str, str] = {}

    if "auth" in st.secrets:
        secao_auth = st.secrets["auth"]
        if "master_user" in secao_auth and str(secao_auth["master_user"]).strip():
            master_user = str(secao_auth["master_user"]).strip()
        if "master_password" in secao_auth and str(secao_auth["master_password"]).strip():
            master_pass = str(secao_auth["master_password"]).strip()
        if "users" in secao_auth:
            for k, v in dict(secao_auth["users"]).items():
                if str(k).strip() and str(v).strip():
                    usuarios[str(k).strip().lower()] = str(v).strip()

    env_master_user = os.environ.get("AUTH_MASTER_USER", "").strip()
    env_master_pass = os.environ.get("AUTH_MASTER_PASSWORD", "").strip()
    env_users_json = os.environ.get("AUTH_USERS_JSON", "").strip()

    if env_master_user:
        master_user = env_master_user
    if env_master_pass:
        master_pass = env_master_pass
    if env_users_json:
        try:
            parsed = json.loads(env_users_json)
            if isinstance(parsed, dict):
                for k, v in parsed.items():
                    if str(k).strip() and str(v).strip():
                        usuarios[str(k).strip().lower()] = str(v).strip()
        except Exception:
            pass

    return master_user, master_pass, usuarios


def _obter_usuarios_ativos() -> tuple[str, str, dict[str, str]]:
    master_user, master_pass, usuarios_base = _carregar_credenciais_base()
    if "usuarios_cadastrados" not in st.session_state:
        st.session_state["usuarios_cadastrados"] = dict(usuarios_base)
    return master_user, master_pass, st.session_state["usuarios_cadastrados"]


def cadastrar_novo_usuario(novo_usuario: str, nova_senha: str, confirmar_senha: str) -> tuple[bool, str]:
    master_user, _, _ = _obter_usuarios_ativos()
    login_limpo = novo_usuario.strip().lower()

    if not login_limpo:
        return False, "Informe um nome de usuário válido."
    if login_limpo == master_user.lower():
        return False, "Este nome pertence ao usuário master."
    if nova_senha != confirmar_senha:
        return False, "A senha e a confirmação de senha não coincidem."

    senha_ok, msg_senha = validar_senha_usuario(nova_senha)
    if not senha_ok:
        return False, msg_senha

    st.session_state["usuarios_cadastrados"][login_limpo] = nova_senha
    return True, f"Usuário '{login_limpo}' cadastrado com sucesso."


def autenticar_usuario(usuario_input: str, senha_input: str) -> tuple[bool, str, str]:
    usuario_limpo = usuario_input.strip().lower()
    master_user, master_pass, usuarios = _obter_usuarios_ativos()

    if usuario_limpo == master_user.lower():
        if _verificar_senha(senha_input, master_pass):
            return True, master_user, "master"
        return False, "", ""

    if usuario_limpo in usuarios and _verificar_senha(senha_input, usuarios[usuario_limpo]):
        return True, usuario_limpo, "usuario"

    return False, "", ""


def renderizar_logo_menu_topo(usuario_logado: str | None = None, eh_master: bool = False) -> None:
    col_logo, col_espaco = st.columns([0.28, 0.72], vertical_alignment="center")
    with col_logo:
        with st.popover("◈ GADFISCAL", use_container_width=False):
            st.markdown("### GADFISCAL")
            st.caption("Auditoria Fiscal NF-e • Reforma IBS / CBS")

            if usuario_logado:
                perfil_label = "Usuário Master" if eh_master else "Usuário Padrão"
                st.markdown(f"**Conectado:** `{usuario_logado}` ({perfil_label})")
                st.divider()

                if eh_master:
                    st.markdown("**Cadastrar novo usuário**")
                    st.caption(
                        "Senha de **4 a 6 caracteres** com **maiúscula**, **minúscula**, **número** e **caractere especial** (ex.: `A@b1c`)."
                    )
                    with st.form("form_menu_logo_cadastro_usuario", clear_on_submit=True):
                        u_novo = st.text_input("Usuário", placeholder="Ex.: maria.fiscal")
                        s_nova = st.text_input(
                            "Senha (4 a 6 chars)",
                            type="password",
                            max_chars=6,
                            placeholder="Ex.: A@b1c",
                        )
                        s_conf = st.text_input(
                            "Confirmar senha",
                            type="password",
                            max_chars=6,
                            placeholder="Repita a senha...",
                        )
                        btn_cad = st.form_submit_button(
                            "Cadastrar usuário",
                            type="primary",
                            use_container_width=True,
                        )

                    if btn_cad:
                        ok, msg = cadastrar_novo_usuario(u_novo, s_nova, s_conf)
                        if ok:
                            st.success(msg)
                            st.rerun()
                        else:
                            st.error(msg)

                    _, _, usuarios_ativos = _obter_usuarios_ativos()
                    st.markdown(f"**Usuários cadastrados:** {len(usuarios_ativos)}")
                    if usuarios_ativos:
                        st.caption(", ".join(sorted(usuarios_ativos.keys())))
                else:
                    st.info("Apenas o **Usuário Master** pode cadastrar novos usuários.")

                st.divider()
                if st.button("🚪 Sair da conta", key="btn_sair_logo_menu", use_container_width=True):
                    st.session_state["usuario_autenticado"] = None
                    st.session_state["perfil_usuario"] = None
                    st.rerun()
            else:
                st.caption("Faça login ao lado para acessar o sistema ou cadastrar usuários.")

    with col_espaco:
        st.markdown(
            '<div class="brand-tagline">Clique na logo GADFISCAL para abrir o menu e cadastrar usuários</div>',
            unsafe_allow_html=True,
        )


def exigir_login() -> tuple[str, str]:
    _obter_usuarios_ativos()

    if "usuario_autenticado" not in st.session_state:
        st.session_state["usuario_autenticado"] = None
        st.session_state["perfil_usuario"] = None

    if st.session_state["usuario_autenticado"]:
        return (
            str(st.session_state["usuario_autenticado"]),
            str(st.session_state["perfil_usuario"] or "usuario"),
        )

    renderizar_logo_menu_topo(usuario_logado=None, eh_master=False)

    st.markdown(
        """
        <div class="login-card">
            <div class="hero-badge">GADFISCAL • ACESSO RESTRITO</div>
            <h2 style="margin: 0 0 6px 0; color: #ffffff;">Auditoria Fiscal NF-e</h2>
            <p style="margin: 0; color: #cbd5e1; font-size: 0.9rem;">
                Entre com seu usuário e senha para acessar o painel fiscal.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _, col_form, _ = st.columns([0.3, 0.4, 0.3])
    with col_form:
        with st.form("form_login_gadfiscal", clear_on_submit=False):
            usuario_dig = st.text_input("Usuário", placeholder="Digite seu usuário...")
            senha_dig = st.text_input("Senha", type="password", placeholder="Digite sua senha...")
            entrar = st.form_submit_button("Entrar no sistema", type="primary", use_container_width=True)

        if entrar:
            ok, nome_auth, perfil_auth = autenticar_usuario(usuario_dig, senha_dig)
            if ok:
                st.session_state["usuario_autenticado"] = nome_auth
                st.session_state["perfil_usuario"] = perfil_auth
                st.rerun()
            else:
                st.error("Usuário ou senha inválidos.")

    st.stop()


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
            _texto_filho(bloco_ibscbs
