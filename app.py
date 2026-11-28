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
            padding-top: 4.2rem;
            padding-bottom: 2.4rem;
        }
        .gadfiscal-logo-box {
            display: inline-flex;
            align-items: center;
            gap: 10px;
            background: linear-gradient(135deg, #0f172a 0%, #1d4ed8 60%, #0284c7 100%);
            color: #ffffff;
            border: 1.5px solid #38bdf8;
            border-radius: 12px;
            padding: 8px 16px;
            box-shadow: 0 6px 18px rgba(2, 132, 199, 0.25);
            margin-top: 4px;
            margin-bottom: 8px;
        }
        .gadfiscal-logo-mark {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            width: 28px;
            height: 28px;
            border-radius: 8px;
            background: rgba(255, 255, 255, 0.16);
            font-weight: 900;
            font-size: 0.95rem;
            color: #7dd3fc;
        }
        .gadfiscal-logo-text {
            font-weight: 800;
            font-size: 1rem;
            letter-spacing: 0.08em;
            color: #ffffff;
        }
        .brand-tagline {
            font-size: 0.84rem;
            color: #475569;
            font-weight: 600;
            margin-top: 8px;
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
            margin: 1.5rem auto 1rem auto;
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


def renderizar_logo_menu_sistema(usuario_logado: str, eh_master: bool) -> None:
    col_logo, col_espaco = st.columns([0.34, 0.66], vertical_alignment="center")
    with col_logo:
        st.markdown(
            """
            <div class="gadfiscal-logo-box">
                <span class="gadfiscal-logo-mark">G</span>
                <span class="gadfiscal-logo-text">GADFISCAL</span>
            </div>
            """,
            unsafe_allow_html=True,
        )
        with st.popover("Menu GADFISCAL • Cadastro de Usuários", use_container_width=False):
            st.markdown("### GADFISCAL")
            st.caption("Auditoria Fiscal NF-e • Reforma IBS / CBS")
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

    with col_espaco:
        st.markdown(
            '<div class="brand-tagline">Abra o menu GADFISCAL ao lado para gerenciar e cadastrar usuários</div>',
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

    st.markdown(
        """
        <div class="login-card">
            <div class="gadfiscal-logo-box" style="margin-bottom: 14px;">
                <span class="gadfiscal-logo-mark">G</span>
                <span class="gadfiscal-logo-text">GADFISCAL</span>
            </div>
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
            try:
                df = pd.read_sql_query(sql, conn)
                for col in df.select_dtypes(include=["datetimetz"]).columns:
                    df[col] = df[col].dt.tz_localize(None)
                dados[chave] = df
            except Exception:
                dados[chave] = pd.DataFrame()
    return dados


def gerar_excel_bytes(dados: dict[str, pd.DataFrame]) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for nome_aba, df in dados.items():
            if df is not None and not df.empty:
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


def _buscar_bloco_is(imposto_elem: ET.Element | None) -> ET.Element | None:
    if imposto_elem is None:
        return None
    for elem in imposto_elem.iter():
        tag = _tag_sem_ns(elem)
        if tag in {"IS", "gIS"} or tag.upper() == "IS":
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
    tp_nf = _texto_filho(ide, ["tpNF"]) or ""
    fin_nfe = _texto_filho(ide, ["finNFe"]) or ""
    crt_emit = _texto_filho(emit, ["CRT"]) or ""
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
        "tp_nf": tp_nf,
        "fin_nfe": fin_nfe,
        "crt_emit": crt_emit,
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
        bloco_is = _buscar_bloco_is(imposto)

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
        v_ibs_mono = _para_float(
            _texto_filho(bloco_ibscbs, ["gIBSMono", "vIBSMono"])
            or _texto_filho(bloco_ibscbs, ["vIBSMono"])
        )
        v_cbs_mono = _para_float(
            _texto_filho(bloco_ibscbs, ["gCBSMono", "vCBSMono"])
            or _texto_filho(bloco_ibscbs, ["vCBSMono"])
        )
        c_cred_pres = (
            _texto_filho(bloco_ibscbs, ["gCredPres", "cCredPres"])
            or _texto_filho(bloco_ibscbs, ["cCredPres"])
            or ""
        )
        v_cred_pres = _para_float(
            _texto_filho(bloco_ibscbs, ["gCredPres", "vCredPres"])
            or _texto_filho(bloco_ibscbs, ["vCredPres"])
        )
        v_bc_is = _para_float(_texto_filho(bloco_is, ["vBCIS"]) or _texto_filho(bloco_is, ["vBC"]))
        p_is = _para_float(_texto_filho(bloco_is, ["pIS"]))
        v_is = _para_float(_texto_filho(bloco_is, ["vIS"]))

        itens.append({
            "documento_id": doc_id,
            "chave_nfe": chave_nfe,
            "cnpj_emitente": cnpj_emit or "",
            "nome_emitente": nome_emit or "",
            "crt_emit": crt_emit,
            "fin_nfe": fin_nfe,
            "data_emissao": data_emissao,
            "uf_origem": uf_origem,
            "uf_destino": uf_destino,
            "v_nf": v_nf,
            "v_prod_total_nf": v_prod_tot,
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
            "tem_ibscbs": bloco_ibscbs is not None,
        })

    return cabecalho, itens


def auditar_nfe_ibscbs(
    cabecalhos: list[dict[str, Any]],
    todos_itens: list[dict[str, Any]],
    cenario_transicao: str = "2026_teste",
) -> pd.DataFrame:
    """
    Executa auditoria prática de IBS, CBS, Imposto Seletivo (IS), monofasia,
    crédito presumido, consistência de cálculo e coerência CFOP x UF.
    """
    achados: list[dict[str, Any]] = []
    seq = 1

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
    ) -> None:
        nonlocal seq
        achados.append({
            "achado_id": seq,
            "documento_id": doc_id,
            "n_item": n_item,
            "emitente": emitente,
            "uf_origem": uf_orig or "",
            "uf_destino": uf_dest or "",
            "cfop": cfop or "",
            "ncm": ncm or "",
            "cst_ibscbs": cst or "",
            "c_class_trib": cclass or "",
            "severidade": severidade,
            "regra": regra,
            "detalhe": detalhe,
            "valor_ref": round(float(valor_ref or 0.0), 2),
        })
        seq += 1

    # 1. Auditoria por nota (totais vs soma dos itens)
    itens_por_doc: dict[str, list[dict[str, Any]]] = {}
    for it in todos_itens:
        itens_por_doc.setdefault(str(it.get("documento_id", "")), []).append(it)

    for cab in cabecalhos:
        doc_id = str(cab.get("documento_id", ""))
        v_prod_tot = float(cab.get("v_prod_total") or 0.0)
        lista_it = itens_por_doc.get(doc_id, [])
        soma_itens = sum(float(x.get("v_prod") or 0.0) for x in lista_it)
        if lista_it and v_prod_tot > 0 and abs(v_prod_tot - soma_itens) > 0.05:
            add_achado(
                doc_id=doc_id,
                n_item=0,
                emitente=f"{cab.get('cnpj_emitente') or ''} - {cab.get('nome_emitente') or ''}".strip(" -"),
                uf_orig=str(cab.get("uf_origem") or ""),
                uf_dest=str(cab.get("uf_destino") or ""),
                cfop="",
                ncm="",
                cst="",
                cclass="",
                severidade="Alerta",
                regra="TOTAL_ITENS_VS_VPROD",
                detalhe=f"vProd total da nota ({v_prod_tot:.2f}) difere da soma dos itens ({soma_itens:.2f}).",
                valor_ref=abs(v_prod_tot - soma_itens),
            )

    # 2. Auditoria por item
    for it in todos_itens:
        doc_id = str(it.get("documento_id", ""))
        n_item = int(it.get("n_item") or 0)
        emitente = f"{it.get('cnpj_emitente') or ''} - {it.get('nome_emitente') or ''}".strip(" -")
        uf_orig = str(it.get("uf_origem") or "").strip().upper()
        uf_dest = str(it.get("uf_destino") or "").strip().upper()
        cfop = str(it.get("cfop") or "").strip()
        ncm = str(it.get("ncm") or "").strip()
        cst = str(it.get("cst_ibscbs") or "").strip()
        cclass = str(it.get("c_class_trib") or "").strip()
        crt = str(it.get("crt_emit") or "").strip()
        v_prod = float(it.get("v_prod") or 0.0)
        v_bc = float(it.get("v_bc_ibscbs") or 0.0)
        p_ibs_uf = float(it.get("p_ibs_uf") or 0.0)
        v_ibs_uf = float(it.get("v_ibs_uf") or 0.0)
        p_ibs_mun = float(it.get("p_ibs_mun") or 0.0)
        v_ibs_mun = float(it.get("v_ibs_mun") or 0.0)
        p_cbs = float(it.get("p_cbs") or 0.0)
        v_cbs = float(it.get("v_cbs") or 0.0)
        v_ibs_mono = float(it.get("v_ibs_mono") or 0.0)
        v_cbs_mono = float(it.get("v_cbs_mono") or 0.0)
        c_cred_pres = str(it.get("c_cred_pres") or "").strip()
        v_cred_pres = float(it.get("v_cred_pres") or 0.0)
        v_is = float(it.get("v_is") or 0.0)
        tem_ibs = bool(it.get("tem_ibscbs"))

        # Coerência CFOP x UF
        if cfop and uf_orig and uf_dest:
            if cfop.startswith("5") and uf_orig != uf_dest:
                add_achado(
                    doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                    "Crítico", "CFOP_UF_INTERESTADUAL",
                    f"CFOP interno ({cfop}) utilizado em operação com UF diferente ({uf_orig} -> {uf_dest}).",
                    v_prod,
                )
            elif cfop.startswith("6") and uf_orig == uf_dest:
                add_achado(
                    doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                    "Crítico", "CFOP_UF_INTERNA",
                    f"CFOP interestadual ({cfop}) utilizado na mesma UF ({uf_orig}).",
                    v_prod,
                )

        # Presença de bloco IBS/CBS
        if not tem_ibs and crt != "1":
            add_achado(
                doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                "Alerta" if cenario_transicao == "2026_teste" else "Crítico",
                "AUSENCIA_BLOCO_IBSCBS",
                "Item sem grupo IBS/CBS preenchido no XML.",
                v_prod,
            )
            continue

        if tem_ibs:
            if not cst or not cclass:
                add_achado(
                    doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                    "Crítico", "CST_OU_CCLASSTRIB_VAZIO",
                    "Grupo IBS/CBS presente, mas CST ou cClassTrib não foi informado.",
                    v_prod,
                )

            # Prefixos de cClassTrib vs CST
            if cst and cclass:
                cst_3 = cst.zfill(3)[:3]
                cclass_3 = re.sub(r"\D", "", cclass)[:3]
                if cclass_3 and cst_3 != cclass_3:
                    add_achado(
                        doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                        "Crítico", "DIVERGENCIA_CST_VS_CCLASSTRIB",
                        f"CST '{cst}' diverge do prefixo do cClassTrib '{cclass}'.",
                        v_prod,
                    )

            # Recálculo IBS UF, IBS Mun e CBS
            ibs_uf_calc = round(v_bc * (p_ibs_uf / 100.0), 2)
            ibs_mun_calc = round(v_bc * (p_ibs_mun / 100.0), 2)
            cbs_calc = round(v_bc * (p_cbs / 100.0), 2)

            if abs(v_ibs_uf - ibs_uf_calc) > 0.03:
                add_achado(
                    doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                    "Crítico", "RECALCULO_IBS_UF",
                    f"vIBSUF destacado ({v_ibs_uf:.2f}) difere do calculado ({ibs_uf_calc:.2f}) para BC {v_bc:.2f} e alíquota {p_ibs_uf:.4f}%.",
                    abs(v_ibs_uf - ibs_uf_calc),
                )
            if abs(v_ibs_mun - ibs_mun_calc) > 0.03:
                add_achado(
                    doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                    "Crítico", "RECALCULO_IBS_MUN",
                    f"vIBSMun destacado ({v_ibs_mun:.2f}) difere do calculado ({ibs_mun_calc:.2f}) para BC {v_bc:.2f} e alíquota {p_ibs_mun:.4f}%.",
                    abs(v_ibs_mun - ibs_mun_calc),
                )
            if abs(v_cbs - cbs_calc) > 0.03:
                add_achado(
                    doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                    "Crítico", "RECALCULO_CBS",
                    f"vCBS destacado ({v_cbs:.2f}) difere do calculado ({cbs_calc:.2f}) para BC {v_bc:.2f} e alíquota {p_cbs:.4f}%.",
                    abs(v_cbs - cbs_calc),
                )

            # Referência de alíquotas na fase de teste (2026: IBS ~0,1% e CBS ~0,9%)
            p_ibs_total = p_ibs_uf + p_ibs_mun
            if cenario_transicao == "2026_teste" and cst == "000":
                if p_ibs_total > 0 and abs(p_ibs_total - 0.1) > 0.02:
                    add_achado(
                        doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                        "Alerta", "ALIQUOTA_IBS_TESTE_2026",
                        f"Em cenário de teste 2026, alíquota total IBS ({p_ibs_total:.4f}%) difere da referência de 0,10%.",
                        v_ibs_uf + v_ibs_mun,
                    )
                if p_cbs > 0 and abs(p_cbs - 0.9) > 0.05:
                    add_achado(
                        doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                        "Alerta", "ALIQUOTA_CBS_TESTE_2026",
                        f"Em cenário de teste 2026, alíquota CBS ({p_cbs:.4f}%) difere da referência de 0,90%.",
                        v_cbs,
                    )

            # Base de cálculo maior que valor do produto
            if v_bc > v_prod + 0.05 and v_prod > 0:
                add_achado(
                    doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                    "Alerta", "BC_MAIOR_QUE_VPROD",
                    f"Base de cálculo IBS/CBS ({v_bc:.2f}) supera o valor do item vProd ({v_prod:.2f}).",
                    v_bc - v_prod,
                )

        # Imposto Seletivo, Monofasia e Crédito Presumido
        if v_is > 0:
            add_achado(
                doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                "Info", "IMPOSTO_SELETIVO_DESTACADO",
                f"Item possui destaque de Imposto Seletivo (vIS = {v_is:.2f}); conferir NCM e enquadramento na LC 214/2025.",
                v_is,
            )
        if v_ibs_mono > 0 or v_cbs_mono > 0:
            add_achado(
                doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                "Info", "TRIBUTACAO_MONOFASICA_IBSCBS",
                f"Operação monofásica detectada (IBS Mono: {v_ibs_mono:.2f} | CBS Mono: {v_cbs_mono:.2f}); verificar regra de crédito.",
                v_ibs_mono + v_cbs_mono,
            )
        if c_cred_pres or v_cred_pres > 0:
            add_achado(
                doc_id, n_item, emitente, uf_orig, uf_dest, cfop, ncm, cst, cclass,
                "Info", "CREDITO_PRESUMIDO_INFORMADO",
                f"Crédito presumido informado (cCredPres='{c_cred_pres}', vCredPres={v_cred_pres:.2f}); validar código e lastro.",
                v_cred_pres,
            )

    return pd.DataFrame(achados)


def _colunas_tabela_pg(conn: psycopg.Connection, nome_tabela: str) -> list[str]:
    with conn.cursor() as cur:
        cur.execute(
            """
            SELECT column_name
            FROM information_schema.columns
            WHERE table_schema = 'public' AND table_name = %s
            ORDER BY ordinal_position;
            """,
            (nome_tabela,),
        )
        return [r[0] for r in cur.fetchall()]


def _inserir_registros_mapeados(
    conn: psycopg.Connection,
    tabela: str,
    registros: list[dict[str, Any]],
    mapa_aliases: dict[str, list[str]],
    ignorar_duplicados: bool = False,
) -> tuple[int, list[str]]:
    if not registros:
        return 0, []
    cols_pg = _colunas_tabela_pg(conn, tabela)
    if not cols_pg:
        raise RuntimeError(f"Tabela public.{tabela} não encontrada no PostgreSQL.")

    cols_pg_set = set(cols_pg)
    linhas_preparadas: list[dict[str, Any]] = []

    for reg in registros:
        linha_db: dict[str, Any] = {}
        for chave_src, valor in reg.items():
            candidatos = [chave_src] + mapa_aliases.get(chave_src, [])
            for cand in candidatos:
                if cand in cols_pg_set and cand not in linha_db:
                    linha_db[cand] = valor
                    break
        if linha_db:
            linhas_preparadas.append(linha_db)

    if not linhas_preparadas:
        raise RuntimeError(
            f"Nenhuma coluna compatível encontrada em public.{tabela}. Colunas existentes: {', '.join(cols_pg)}"
        )

    inseridos = 0
    ignorados: list[str] = []
    clausula_conflito = " ON CONFLICT DO NOTHING" if ignorar_duplicados else ""

    with conn.cursor() as cur:
        for idx, linha_db in enumerate(linhas_preparadas, start=1):
            colunas_sql = list(linha_db.keys())
            placeholders = ", ".join(["%s"] * len(colunas_sql))
            nomes_sql = ", ".join([f'"{c}"' for c in colunas_sql])
            valores = [linha_db[c] for c in colunas_sql]
            try:
                cur.execute("SAVEPOINT sp_ins;")
                cur.execute(
                    f'INSERT INTO public."{tabela}" ({nomes_sql}) VALUES ({placeholders}){clausula_conflito};',
                    valores,
                )
                cur.execute("RELEASE SAVEPOINT sp_ins;")
                inseridos += 1
            except Exception as exc:
                cur.execute("ROLLBACK TO SAVEPOINT sp_ins;")
                ignorados.append(f"{tabela} linha {idx}: {exc}")
    return inseridos, ignorados


def importar_xmls_para_banco(
    db_url: str,
    arquivos_enviados: list[Any],
    tabela_docs: str,
    tabela_itens: str,
    apenas_com_ibscbs: bool = False,
    ignorar_duplicados: bool = False,
) -> dict[str, Any]:
    xmls_extraidos, erros_leitura = coletar_xmls_dos_uploads(arquivos_enviados)
    cabecalhos: list[dict[str, Any]] = []
    todos_itens: list[dict[str, Any]] = []

    for nome, conteudo in xmls_extraidos:
        try:
            cab, itens = parsear_xml_nfe(nome, conteudo)
            cabecalhos.append(cab)
            todos_itens.extend(itens)
        except Exception as exc:
            erros_leitura.append(f"{nome}: {exc}")

    if apenas_com_ibscbs:
        todos_itens = [
            it
            for it in todos_itens
            if it.get("tem_ibscbs")
            or float(it.get("v_cbs") or 0) > 0
            or float(it.get("v_bc_ibscbs") or 0) > 0
        ]

    if not cabecalhos and not todos_itens:
        return {
            "xmls_encontrados": len(xmls_extraidos),
            "docs_lidos": 0,
            "itens_lidos": 0,
            "docs_inseridos": 0,
            "itens_inseridos": 0,
            "erros": erros_leitura or ["Nenhum XML válido encontrado nos arquivos enviados."],
        }

    aliases_docs = {
        "documento_id": ["id", "nfe_id", "numero_documento"],
        "chave_nfe": ["chave", "chave_acesso", "id_nfe"],
        "data_emissao": ["dt_emissao", "emissao", "dhemi"],
        "uf_origem": ["uf_emit", "sigla_uf_origem"],
        "uf_destino": ["uf_dest", "sigla_uf_destino"],
        "v_nf": ["valor_nf", "total_nf"],
        "v_prod_total": ["v_prod", "valor_produtos"],
    }
    aliases_itens = {
        "documento_id": ["id_documento", "nfe_id", "chave_nfe"],
        "n_item": ["item", "num_item", "seq_item"],
        "x_prod": ["descricao_produto", "produto", "nome_produto"],
        "v_prod": ["valor_item", "vl_prod"],
        "v_cbs": ["vcbs", "valor_cbs"],
    }

    docs_inseridos = 0
    itens_inseridos = 0
    avisos_db: list[str] = []

    with psycopg.connect(db_url) as conn:
        if tabela_docs.strip():
            d_ins, d_ign = _inserir_registros_mapeados(
                conn,
                tabela_docs.strip(),
                cabecalhos,
                aliases_docs,
                ignorar_duplicados=ignorar_duplicados,
            )
            docs_inseridos = d_ins
            avisos_db.extend(d_ign)
        if tabela_itens.strip():
            i_ins, i_ign = _inserir_registros_mapeados(
                conn,
                tabela_itens.strip(),
                todos_itens,
                aliases_itens,
                ignorar_duplicados=ignorar_duplicados,
            )
            itens_inseridos = i_ins
            avisos_db.extend(i_ign)
        conn.commit()

    return {
        "xmls_encontrados": len(xmls_extraidos),
        "docs_lidos": len(cabecalhos),
        "itens_lidos": len(todos_itens),
        "docs_inseridos": docs_inseridos,
        "itens_inseridos": itens_inseridos,
        "erros": erros_leitura + avisos_db,
    }


def selecionar_colunas_tabela(df: pd.DataFrame, key: str) -> pd.DataFrame:
    if df.empty:
        return df

    todas_colunas = list(df.columns)
    key_selecao = f"cols_{key}"
    key_reset = f"reset_cols_{key}"

    if st.session_state.get(key_reset, False):
        st.session_state[key_selecao] = todas_colunas
        st.session_state[key_reset] = False

    if key_selecao not in st.session_state:
        st.session_state[key_selecao] = todas_colunas
    else:
        st.session_state[key_selecao] = [
            c for c in st.session_state[key_selecao] if c in todas_colunas
        ]

    c1, c2 = st.columns([0.82, 0.18], vertical_alignment="bottom")
    with c1:
        colunas_escolhidas = st.multiselect(
            "Colunas na grade (remova com × ou adicione/ordene clicando)",
            options=todas_colunas,
            placeholder="Selecione as colunas da grade...",
            key=key_selecao,
        )
    with c2:
        if st.button("Restaurar todas", key=f"btn_reset_{key}", use_container_width=True):
            st.session_state[key_reset] = True
            st.rerun()

    if not colunas_escolhidas:
        st.warning("Selecione ao menos uma coluna para exibir a grade.")
        return pd.DataFrame()

    return df[colunas_escolhidas]


def limitar_linhas_tabela(df: pd.DataFrame, key: str) -> pd.DataFrame:
    if df.empty:
        return df

    qtd_linhas = st.selectbox(
        "Quantidade de linhas exibidas",
        options=OPCOES_LINHAS,
        index=0,
        key=f"linhas_{key}",
    )
    return df.head(int(qtd_linhas))


def exibir_tabela_com_respiro(df: pd.DataFrame, key: str) -> None:
    if df.empty:
        st.info("Nenhum registro encontrado para os critérios selecionados.")
        return

    df_view = df.copy()
    col_respiro = " "
    df_view[col_respiro] = ""

    col_config = {
        col_respiro: st.column_config.TextColumn(col_respiro, width=40),
    }

    for nome_col in df_view.columns:
        col_limpa = nome_col.strip().lower()
        if col_limpa in {"v_cbs", "v_ibs_uf", "v_ibs_mun", "v_is", "v_cred_pres", "valor_ref"}:
            col_config[nome_col] = st.column_config.NumberColumn(
                nome_col,
                format="%.2f",
                width="medium",
            )
        elif col_limpa in {
            "data_emissao",
            "uf_origem",
            "uf_destino",
            "n_item",
            "ncm",
            "cfop",
            "cst_ibscbs",
            "c_class_trib",
            "p_ibs_uf",
            "p_ibs_mun",
            "p_cbs",
            "severidade",
        }:
            col_config[nome_col] = st.column_config.Column(
                nome_col,
                width="small",
            )

    st.dataframe(
        df_view,
        use_container_width=True,
        hide_index=True,
        column_config=col_config,
        key=key,
    )


def aplicar_filtro_uf_e_busca(
    df: pd.DataFrame,
    ufs_selecionadas: list[str],
    termo_busca: str,
) -> pd.DataFrame:
    if df.empty:
        return df

    filtrado = df.copy()

    if ufs_selecionadas:
        cols_uf = [c for c in ["uf_origem", "uf_destino", "uf"] if c in filtrado.columns]
        if cols_uf:
            mascara_uf = pd.Series(False, index=filtrado.index)
            for c in cols_uf:
                mascara_uf = mascara_uf | filtrado[c].astype(str).isin(ufs_selecionadas)
            filtrado = filtrado[mascara_uf]

    termo = termo_busca.strip().lower()
    if termo:
        cols_texto = [
            c
            for c in [
                "documento_id",
                "n_item",
                "ncm",
                "cfop",
                "x_prod",
                "regra",
                "descricao",
                "detalhe",
                "emitente",
            ]
            if c in filtrado.columns
        ]
        alvo = filtrado[cols_texto] if cols_texto else filtrado
        mascara_busca = alvo.astype(str).apply(
            lambda col: col.str.lower().str.contains(termo, na=False, regex=False)
        ).any(axis=1)
        filtrado = filtrado[mascara_busca]

    return filtrado


def exibir_resumo_filtrado(df_filtrado: pd.DataFrame, df_exibido: pd.DataFrame) -> None:
    if df_filtrado.empty:
        return

    st.markdown('<div class="resumo-faixa">', unsafe_allow_html=True)
    cols_kpi = st.columns(3)
    cols_kpi[0].markdown(
        f"**Exibindo:** {formatar_inteiro_br(len(df_exibido))} de {formatar_inteiro_br(len(df_filtrado))} registros"
    )

    col_cbs = next((c for c in df_exibido.columns if c.strip().lower() == "v_cbs"), None)
    if col_cbs:
        soma_cbs = pd.to_numeric(df_exibido[col_cbs], errors="coerce").fillna(0).sum()
        cols_kpi[1].markdown(f"**Soma V_CBS exibida:** {formatar_moeda_br(soma_cbs)}")
    else:
        cols_kpi[1].markdown("")

    col_nf = next(
        (c for c in df_exibido.columns if c.strip().lower() in {"v_nf", "v_prod", "valor_ref"}),
        None,
    )
    if col_nf:
        soma_val = pd.to_numeric(df_exibido[col_nf], errors="coerce").fillna(0).sum()
        cols_kpi[2].markdown(f"**Soma {col_nf.upper()} exibida:** {formatar_moeda_br(soma_val)}")
    else:
        cols_kpi[2].markdown("")
    st.markdown("</div>", unsafe_allow_html=True)


usuario_logado, perfil_logado = exigir_login()
eh_master = perfil_logado == "master"

renderizar_logo_menu_sistema(usuario_logado=usuario_logado, eh_master=eh_master)

db_url = get_database_url()
if not db_url:
    st.error("Configure `DATABASE_URL` em **Secrets** no painel do Streamlit Cloud (ou variável de ambiente).")
    st.stop()

if "ultima_atualizacao" not in st.session_state:
    st.session_state["ultima_atualizacao"] = datetime.now().strftime("%H:%M:%S")

dados = carregar_dados(db_url)
excel_bytes = gerar_excel_bytes(dados)

selo_perfil = (
    '<span class="hero-badge-master">👑 USUÁRIO MASTER</span>'
    if eh_master
    else f'<span class="hero-badge">👤 USUÁRIO: {usuario_logado}</span>'
)

col_titulo, col_acoes = st.columns([0.70, 0.30], vertical_alignment="center")
with col_titulo:
    st.markdown(
        f"""
        <div class="hero-banner">
            <div>
                <span class="hero-badge">REFORMA TRIBUTÁRIA • IBS / CBS / IS</span>
                {selo_perfil}
            </div>
            <h1 class="hero-title">Auditoria Fiscal NF-e</h1>
            <p class="hero-sub">Usuário: <strong>{usuario_logado}</strong> • PostgreSQL (Supabase) • Última atualização: <strong>{st.session_state['ultima_atualizacao']}</strong></p>
        </div>
        """,
        unsafe_allow_html=True,
    )

with col_acoes:
    if st.button("🔄 Atualizar dados", type="primary", use_container_width=True):
        st.cache_data.clear()
        st.session_state["ultima_atualizacao"] = datetime.now().strftime("%H:%M:%S")
        st.rerun()
    st.download_button(
        label="📥 Exportar planilha (.xlsx)",
        data=excel_bytes,
        file_name="auditoria_fiscal_nfe_ibscbs.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
    if st.button("🚪 Sair do sistema", use_container_width=True):
        st.session_state["usuario_autenticado"] = None
        st.session_state["perfil_usuario"] = None
        st.rerun()

resumo = dados["resumo"]
if not resumo.empty:
    row = resumo.iloc[0]
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("📄 Documentos", formatar_inteiro_br(row.get("total_documentos", 0)))
    m2.metric("📦 Itens", formatar_inteiro_br(row.get("total_itens", 0)))
    m3.metric("💰 Valor NF", formatar_moeda_br(row.get("soma_v_nf", 0)))
    m4.metric("🧾 Itens IBS/CBS", formatar_inteiro_br(row.get("itens_com_ibscbs", 0)))
    m5.metric("⚠️ Divergências Reais", formatar_inteiro_br(row.get("divergencias_reais", 0)))

st.divider()

nomes_abas = [
    "⚠️ Divergências Reais",
    "🧾 Itens com IBS/CBS",
    "🗺️ Totais por UF",
    "📌 Regras e Exportação",
    "📂 Importar XMLs",
    "🔬 Motor de Auditoria XML",
]
if eh_master:
    nomes_abas.append("👥 Cadastro de Usuários")

abas = st.tabs(nomes_abas)
aba1, aba2, aba3, aba4, aba5, aba6 = abas[:6]
aba7 = abas[6] if eh_master else None

with aba1:
    st.subheader("Divergências Reais")
    df_div = dados["divergencias"]
    ufs_div = sorted(
        {
            str(u)
            for c in ["uf_origem", "uf_destino", "uf"]
            if c in df_div.columns
            for u in df_div[c].dropna().unique()
        }
    )
    f1, f2 = st.columns([0.45, 0.55])
    sel_uf_div = f1.multiselect(
        "Filtrar por UF",
        options=ufs_div,
        placeholder="Escolha uma ou mais UFs...",
        key="uf_div",
    )
    busca_div = f2.text_input(
        "Buscar por documento, item, NCM, CFOP ou produto",
        placeholder="Ex.: 5101, 23099010 ou descrição...",
        key="busca_div",
    )
    df_div_filtrado = aplicar_filtro_uf_e_busca(df_div, sel_uf_div, busca_div)
    df_div_colunas = selecionar_colunas_tabela(df_div_filtrado, key="tbl_divergencias")
    df_div_exibido = limitar_linhas_tabela(df_div_colunas, key="tbl_divergencias")
    exibir_resumo_filtrado(df_div_filtrado, df_div_exibido)
    exibir_tabela_com_respiro(df_div_exibido, key="tbl_divergencias")

with aba2:
    st.subheader("Itens com Bloco IBS/CBS Preenchido")
    df_itens = dados["itens_ibscbs"]
    ufs_itens = sorted(
        {
            str(u)
            for c in ["uf_origem", "uf_destino", "uf"]
            if c in df_itens.columns
            for u in df_itens[c].dropna().unique()
        }
    )
    f1, f2 = st.columns([0.45, 0.55])
    sel_uf_itens = f1.multiselect(
        "Filtrar por UF (origem ou destino)",
        options=ufs_itens,
        placeholder="Escolha uma ou mais UFs...",
        key="uf_itens",
    )
    busca_itens = f2.text_input(
        "Buscar por documento, NCM, CFOP ou produto",
        placeholder="Ex.: MG, SP, 5101 ou produto...",
        key="busca_itens",
    )
    df_itens_filtrado = aplicar_filtro_uf_e_busca(df_itens, sel_uf_itens, busca_itens)
    df_itens_colunas = selecionar_colunas_tabela(df_itens_filtrado, key="tbl_itens_ibscbs")
    df_itens_exibido = limitar_linhas_tabela(df_itens_colunas, key="tbl_itens_ibscbs")
    exibir_resumo_filtrado(df_itens_filtrado, df_itens_exibido)
    exibir_tabela_com_respiro(df_itens_exibido, key="tbl_itens_ibscbs")

with aba3:
    st.subheader("Totais por UF")
    df_uf = dados["por_uf"]
    ufs_tab = sorted(
        {
            str(u)
            for c in ["uf_origem", "uf_destino", "uf"]
            if c in df_uf.columns
            for u in df_uf[c].dropna().unique()
        }
    )
    sel_uf_tab = st.multiselect(
        "Filtrar UF",
        options=ufs_tab,
        placeholder="Escolha uma ou mais UFs...",
        key="uf_tab",
    )
    df_uf_filtrado = aplicar_filtro_uf_e_busca(df_uf, sel_uf_tab, "")
    df_uf_colunas = selecionar_colunas_tabela(df_uf_filtrado, key="tbl_por_uf")
    df_uf_exibido = limitar_linhas_tabela(df_uf_colunas, key="tbl_por_uf")
    exibir_resumo_filtrado(df_uf_filtrado, df_uf_exibido)
    exibir_tabela_com_respiro(df_uf_exibido, key="tbl_por_uf")

with aba4:
    st.subheader("Totais por Regra")
    df_regra = dados["por_regra"]
    busca_regra = st.text_input(
        "Filtrar regra ou descrição",
        placeholder="Digite parte do nome da regra...",
        key="busca_regra",
    )
    df_regra_filtrado = aplicar_filtro_uf_e_busca(df_regra, [], busca_regra)
    df_regra_colunas = selecionar_colunas_tabela(df_regra_filtrado, key="tbl_por_regra")
    df_regra_exibido = limitar_linhas_tabela(df_regra_colunas, key="tbl_por_regra")
    exibir_resumo_filtrado(df_regra_filtrado, df_regra_exibido)
    exibir_tabela_com_respiro(df_regra_exibido, key="tbl_por_regra")

    st.divider()
    st.subheader("Exportação Completa")
    st.caption("Baixe todas as visões consolidadas da auditoria em uma única planilha Excel.")
    st.download_button(
        label="Baixar Planilha Consolidada (.xlsx)",
        data=excel_bytes,
        file_name="auditoria_fiscal_nfe_ibscbs.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

with aba5:
    st.subheader("Importar XMLs de NF-e (Avulsos ou Compactados)")
    st.caption(
        "Selecione arquivos .xml ou pacotes compactados (.zip, .tar, .gz, .tgz, .bz2, .rar, .7z) com subpastas para extrair e gravar no PostgreSQL."
    )

    c_tab1, c_tab2 = st.columns(2)
    tabela_docs = c_tab1.text_input(
        "Tabela de documentos/notas no PostgreSQL",
        value="nfe_documentos",
        key="tab_docs_xml",
    )
    tabela_itens = c_tab2.text_input(
        "Tabela de itens da NF-e no PostgreSQL",
        value="nfe_itens",
        key="tab_itens_xml",
    )

    c_opt1, c_opt2 = st.columns(2)
    apenas_ibscbs = c_opt1.checkbox(
        "Gravar apenas itens que possuem bloco ou valores de IBS/CBS",
        value=False,
        key="apenas_ibscbs_xml",
    )
    ignorar_duplicados = c_opt2.checkbox(
        "Ignorar registros duplicados (ON CONFLICT DO NOTHING)",
        value=True,
        key="ignorar_dup_xml",
    )

    arquivos_enviados = st.file_uploader(
        "Escolha os arquivos XML ou compactados",
        type=EXTENSOES_UPLOAD,
        accept_multiple_files=True,
        key="uploader_xml_nfe",
    )

    if arquivos_enviados:
        xmls_extraidos, erros_extracao = coletar_xmls_dos_uploads(arquivos_enviados)
        st.caption(f"**Arquivos .xml localizados nos envios:** {len(xmls_extraidos)}")

        previa_docs = []
        previa_itens = []
        erros_previa = list(erros_extracao)

        for nome, conteudo in xmls_extraidos:
            try:
                cab, itens = parsear_xml_nfe(nome, conteudo)
                previa_docs.append(cab)
                previa_itens.extend(itens)
            except Exception as exc:
                erros_previa.append(f"{nome}: {exc}")

        for err in erros_previa:
            st.warning(err)

        if previa_docs:
            st.markdown("**Prévia das notas identificadas**")
            st.dataframe(pd.DataFrame(previa_docs), use_container_width=True, hide_index=True)

        if previa_itens:
            df_prev_itens = pd.DataFrame(previa_itens)
            qtd_com_ibs = int(
                (
                    df_prev_itens["tem_ibscbs"].fillna(False)
                    | (pd.to_numeric(df_prev_itens["v_cbs"], errors="coerce").fillna(0) > 0)
                    | (pd.to_numeric(df_prev_itens["v_bc_ibscbs"], errors="coerce").fillna(0) > 0)
                ).sum()
            )
            st.markdown(
                f"**Prévia dos itens ({qtd_com_ibs} de {len(df_prev_itens)} com IBS/CBS detectado)**"
            )
            st.dataframe(df_prev_itens, use_container_width=True, hide_index=True)

        if st.button("Gravar XMLs no PostgreSQL", type="primary", use_container_width=True):
            try:
                resultado = importar_xmls_para_banco(
                    db_url=db_url,
                    arquivos_enviados=arquivos_enviados,
                    tabela_docs=tabela_docs,
                    tabela_itens=tabela_itens,
                    apenas_com_ibscbs=apenas_ibscbs,
                    ignorar_duplicados=ignorar_duplicados,
                )
                st.cache_data.clear()
                st.session_state["ultima_atualizacao"] = datetime.now().strftime("%H:%M:%S")
                st.success(
                    f"Importação concluída ({resultado['xmls_encontrados']} XML(s) processado(s)): "
                    f"{resultado['docs_inseridos']} nota(s) e {resultado['itens_inseridos']} item(ns) gravados."
                )
                for err in resultado["erros"]:
                    st.warning(err)
            except Exception as exc:
                st.error(f"Falha ao gravar no banco: {exc}")

with aba6:
    st.subheader("Motor de Auditoria Fiscal: IBS / CBS / IS / CFOP")
    st.caption(
        "Audita XMLs ou pacotes compactados quanto a CST × cClassTrib, recálculo de IBS/CBS, referência de alíquotas, Imposto Seletivo (IS), monofasia, crédito presumido e CFOP × UF."
    )

    c_aud1, c_aud2 = st.columns([0.45, 0.55])
    cenario_aud = c_aud1.selectbox(
        "Cenário de vigência / referência",
        options=["2026_teste", "2027_transicao"],
        format_func=lambda x: "Fase de Teste (2026 — IBS 0,1% / CBS 0,9%)" if x == "2026_teste" else "Transição / Cobrança (2027+)",
        key="cenario_auditoria_ibscbs",
    )
    arquivos_aud = c_aud2.file_uploader(
        "Enviar XMLs ou pacotes (.zip, .tar, .gz, .rar, .7z) para auditar",
        type=EXTENSOES_UPLOAD,
        accept_multiple_files=True,
        key="uploader_auditoria_xml",
    )

    if arquivos_aud:
        xmls_aud, erros_aud = coletar_xmls_dos_uploads(arquivos_aud)
        cabs_aud: list[dict[str, Any]] = []
        itens_aud: list[dict[str, Any]] = []
        for nome, cont in xmls_aud:
            try:
                c, it = parsear_xml_nfe(nome, cont)
                cabs_aud.append(c)
                itens_aud.extend(it)
            except Exception as exc:
                erros_aud.append(f"{nome}: {exc}")

        for e in erros_aud:
            st.warning(e)

        df_achados = auditar_nfe_ibscbs(cabs_aud, itens_aud, cenario_transicao=cenario_aud)

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Notas Auditadas", formatar_inteiro_br(len(cabs_aud)))
        k2.metric("Itens Auditados", formatar_inteiro_br(len(itens_aud)))
        k3.metric(
            "Achados Críticos",
            formatar_inteiro_br(int((df_achados["severidade"] == "Crítico").sum()) if not df_achados.empty else 0),
        )
        k4.metric(
            "Alertas / Info",
            formatar_inteiro_br(int((df_achados["severidade"] != "Crítico").sum()) if not df_achados.empty else 0),
        )

        if not df_achados.empty:
            f_sev, f_reg, f_txt = st.columns([0.25, 0.35, 0.40])
            sev_sel = f_sev.multiselect(
                "Severidade",
                options=["Crítico", "Alerta", "Info"],
                default=["Crítico", "Alerta", "Info"],
                key="sev_aud_filtro",
            )
            reg_sel = f_reg.multiselect(
                "Regra",
                options=sorted(df_achados["regra"].unique().tolist()),
                key="reg_aud_filtro",
            )
            txt_sel = f_txt.text_input(
                "Buscar emitente, chave, NCM, CFOP ou detalhe",
                key="txt_aud_filtro",
            )

            df_f = df_achados.copy()
            if sev_sel:
                df_f = df_f[df_f["severidade"].isin(sev_sel)]
            if reg_sel:
                df_f = df_f[df_f["regra"].isin(reg_sel)]
            df_f = aplicar_filtro_uf_e_busca(df_f, [], txt_sel)

            exibir_tabela_com_respiro(df_f, key="tbl_achados_auditoria")

            st.markdown("**Ranking de Emitentes / Fornecedores por Quantidade de Achados**")
            ranking_emit = (
                df_achados.groupby(["emitente", "severidade"], dropna=False)
                .agg(qtd_achados=("achado_id", "count"), valor_ref_total=("valor_ref", "sum"))
                .reset_index()
                .sort_values(by=["qtd_achados", "valor_ref_total"], ascending=[False, False])
            )
            st.dataframe(ranking_emit, use_container_width=True, hide_index=True)

            csv_bytes = df_f.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                label="📥 Baixar Achados Filtrados (.csv)",
                data=csv_bytes,
                file_name="auditoria_ibscbs_achados.csv",
                mime="text/csv",
            )
        else:
            st.success("Nenhuma inconsistência encontrada nos XMLs enviados para os critérios selecionados.")
    else:
        st.info("Envie um ou mais arquivos `.xml` ou pacotes compactados para executar a auditoria detalhada.")

if aba7 is not None:
    with aba7:
        st.subheader("Cadastro de Usuários do Sistema")
        st.caption(
            "Regras obrigatórias da senha: **4 a 6 caracteres**, contendo **letra maiúscula**, **letra minúscula**, **número** e **caractere especial** (ex.: `A@b1c`)."
        )

        master_user, _, usuarios_dict = _obter_usuarios_ativos()

        with st.form("form_cadastro_usuario", clear_on_submit=True):
            c_u1, c_u2 = st.columns(2)
            novo_usuario = c_u1.text_input(
                "Nome de usuário",
                placeholder="Ex.: joao.fiscal",
            )
            nova_senha = c_u2.text_input(
                "Senha (4 a 6 caracteres)",
                type="password",
                max_chars=6,
                placeholder="Ex.: A@b1c",
            )
            confirmar_senha = st.text_input(
                "Confirmar senha",
                type="password",
                max_chars=6,
                placeholder="Repita a senha...",
            )
            salvar_usuario = st.form_submit_button(
                "Cadastrar usuário",
                type="primary",
                use_container_width=True,
            )

        if salvar_usuario:
            ok, msg = cadastrar_novo_usuario(novo_usuario, nova_senha, confirmar_senha)
            if ok:
                st.success(msg)
                st.rerun()
            else:
                st.error(msg)

        st.divider()
        st.markdown("**Usuários cadastrados na sessão atual**")
        linhas_users = [{"usuario": master_user, "perfil": "master"}] + [
            {"usuario": u, "perfil": "usuario"} for u in sorted(usuarios_dict.keys())
        ]
        st.dataframe(pd.DataFrame(linhas_users), use_container_width=True, hide_index=True)

        if usuarios_dict:
            usuario_remover = st.selectbox(
                "Remover usuário",
                options=sorted(usuarios_dict.keys()),
                key="select_remover_usuario",
            )
            if st.button("Excluir usuário selecionado", key="btn_excluir_usuario"):
                st.session_state["usuarios_cadastrados"].pop(usuario_remover, None)
                st.success(f"Usuário '{usuario_remover}' removido.")
                st.rerun()
