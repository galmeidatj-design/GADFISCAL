from datetime import datetime
import hashlib
import io
import os
import re
import xml.etree.ElementTree as ET

import pandas as pd
import psycopg2
from psycopg2.extras import RealDictCursor
import streamlit as st

st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal NF-e",
    page_icon="🛡️",
    layout="wide",
)

# ---------------------------------------------------------------------------
# Estilo visual (Banner de login maior, campos compactos, botão azul e KPIs)
# ---------------------------------------------------------------------------
st.markdown(
    """
    <style>
        .block-container {
            padding-top: 1.0rem;
            padding-bottom: 2rem;
        }
        .login-banner {
            background: linear-gradient(115deg, #071e3d 0%, #10376b 55%, #19647e 100%);
            color: #ffffff;
            padding: 1.5rem 1.8rem;
            border-radius: 14px;
            box-shadow: 0 6px 18px rgba(7, 30, 61, 0.16);
            margin-bottom: 1.1rem;
        }
        .login-banner h2 {
            color: #ffffff !important;
            margin: 0.45rem 0 0.4rem 0 !important;
            font-size: 1.9rem !important;
            font-weight: 800 !important;
            line-height: 1.15 !important;
        }
        .login-banner p {
            color: #dbeafe;
            margin: 0;
            font-size: 0.92rem;
        }
        .login-campos-box div[data-testid="stForm"] {
            padding: 0.9rem 1.05rem !important;
            border-radius: 12px !important;
        }
        .login-campos-box div[data-testid="stForm"] input {
            padding-top: 0.35rem !important;
            padding-bottom: 0.35rem !important;
            font-size: 0.9rem !important;
        }
        .btn-logo-gadfiscal > button {
            background: linear-gradient(90deg, #0b5ed7 0%, #1d70b8 100%) !important;
            color: #ffffff !important;
            border: none !important;
            border-radius: 10px !important;
            font-weight: 800 !important;
            padding: 0.45rem 1.1rem !important;
            box-shadow: 0 3px 10px rgba(11, 94, 215, 0.25) !important;
            width: auto !important;
        }
        .dica-menu-topo {
            color: #4b5563;
            font-size: 0.85rem;
            padding-top: 0.45rem;
        }
        .hero-banner {
            background: linear-gradient(115deg, #071e3d 0%, #10376b 55%, #19647e 100%);
            color: #ffffff;
            padding: 1.5rem 1.8rem;
            border-radius: 14px;
            box-shadow: 0 6px 18px rgba(7, 30, 61, 0.16);
        }
        .hero-badges {
            display: flex;
            flex-wrap: wrap;
            gap: 0.5rem;
            margin-bottom: 0.75rem;
        }
        .badge-azul {
            background: rgba(255, 255, 255, 0.16);
            border: 1px solid rgba(255, 255, 255, 0.28);
            color: #e0f2fe;
            font-size: 0.72rem;
            font-weight: 700;
            letter-spacing: 0.04em;
            padding: 0.22rem 0.65rem;
            border-radius: 999px;
            text-transform: uppercase;
        }
        .badge-master {
            background: #78350f;
            border: 1px solid #f59e0b;
            color: #fef3c7;
            font-size: 0.72rem;
            font-weight: 800;
            letter-spacing: 0.04em;
            padding: 0.22rem 0.65rem;
            border-radius: 999px;
            text-transform: uppercase;
        }
        .hero-titulo {
            font-size: 2.1rem;
            font-weight: 800;
            line-height: 1.15;
            margin: 0 0 0.6rem 0;
            color: #ffffff;
        }
        .hero-meta {
            font-size: 0.86rem;
            color: #dbeafe;
            margin: 0;
        }
        .kpi-card {
            background: #ffffff;
            border: 1px solid #e5e7eb;
            border-top: 3px solid #38bdf8;
            border-radius: 12px;
            padding: 0.85rem 1rem;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
            min-height: 94px;
        }
        .kpi-label {
            font-size: 0.8rem;
            font-weight: 600;
            color: #4b5563;
            margin-bottom: 0.3rem;
        }
        .kpi-value {
            font-size: 1.4rem;
            font-weight: 800;
            color: #111827;
            line-height: 1.2;
            white-space: nowrap;
        }
        div[data-testid="stVerticalBlock"] > div:has(> div.stButton) > div.stButton > button {
            width: 100%;
            border-radius: 10px;
            font-weight: 600;
            padding: 0.55rem 0.9rem;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# Conexão automática com o Supabase / PostgreSQL
# ---------------------------------------------------------------------------
def _ler_env_local(chave: str) -> str:
    if os.path.exists(".env"):
        try:
            with open(".env", "r", encoding="utf-8") as f:
                for linha in f:
                    linha = linha.strip()
                    if not linha or linha.startswith("#") or "=" not in linha:
                        continue
                    k, v = linha.split("=", 1)
                    if k.strip() == chave:
                        return v.strip().strip('"').strip("'")
        except Exception:
            pass
    return ""


def get_database_url() -> str:
    for chave in ("SUPABASE_DB_URL", "DATABASE_URL", "POSTGRES_URL", "DB_URL"):
        val = os.getenv(chave, "").strip()
        if val:
            return val
        try:
            if chave in st.secrets:
                s_val = str(st.secrets[chave]).strip()
                if s_val:
                    return s_val
        except Exception:
            pass
        env_val = _ler_env_local(chave)
        if env_val:
            return env_val

    try:
        if "supabase" in st.secrets and "db_url" in st.secrets["supabase"]:
            return str(st.secrets["supabase"]["db_url"]).strip()
    except Exception:
        pass

    return ""


def get_conn():
    db_url = get_database_url()
    if not db_url:
        raise RuntimeError(
            "URI do banco não encontrada. Configure SUPABASE_DB_URL ou DATABASE_URL."
        )
    return psycopg2.connect(db_url, cursor_factory=RealDictCursor)


def inicializar_tabelas():
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_usuarios (
                    id SERIAL PRIMARY KEY,
                    usuario TEXT UNIQUE NOT NULL,
                    senha_hash TEXT NOT NULL,
                    perfil TEXT NOT NULL DEFAULT 'OPERADOR',
                    criado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_documentos (
                    id SERIAL PRIMARY KEY,
                    chave_nfe TEXT UNIQUE,
                    numero_nf TEXT,
                    uf TEXT,
                    emitente TEXT,
                    data_emissao TEXT,
                    valor_nf NUMERIC(14, 2) DEFAULT 0,
                    possui_ibscbs BOOLEAN DEFAULT FALSE,
                    divergencia_real BOOLEAN DEFAULT FALSE,
                    motivo_divergencia TEXT DEFAULT '',
                    importado_em TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS gadfiscal_itens (
                    id SERIAL PRIMARY KEY,
                    chave_nfe TEXT,
                    numero_nf TEXT,
                    uf TEXT,
                    n_item TEXT,
                    ncm TEXT,
                    cfop TEXT,
                    descricao TEXT,
                    valor_item NUMERIC(14, 2) DEFAULT 0,
                    tem_ibscbs BOOLEAN DEFAULT FALSE,
                    ibs_calculado NUMERIC(14, 2) DEFAULT 0,
                    cbs_calculado NUMERIC(14, 2) DEFAULT 0,
                    divergente BOOLEAN DEFAULT FALSE,
                    motivo TEXT DEFAULT ''
                );
                """
            )
            senha_master_hash = hashlib.sha256("master123".encode("utf-8")).hexdigest()
            cur.execute(
                """
                INSERT INTO gadfiscal_usuarios (usuario, senha_hash, perfil)
                VALUES (%s, %s, %s)
                ON CONFLICT (usuario) DO NOTHING;
                """,
                ("master", senha_master_hash, "MASTER"),
            )
        conn.commit()
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Autenticação, usuários e carregamento de dados
# ---------------------------------------------------------------------------
def hash_senha(senha: str) -> str:
    return hashlib.sha256(senha.encode("utf-8")).hexdigest()


def salvar_usuario_supabase(usuario: str, senha: str, perfil: str):
    inicializar_tabelas()
    conn = get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute(
                """
                INSERT INTO gadfiscal_usuarios (usuario, senha_hash, perfil)
                VALUES (%s, %s, %s)
                ON CONFLICT (usuario) DO UPDATE SET
                    senha_hash = EXCLUDED.senha_hash,
                    perfil = EXCLUDED.perfil
                """,
                (usuario.strip(), hash_senha(senha), perfil),
            )
        conn.commit()
    finally:
        conn.close()


def exigir_login():
    if "autenticado" not in st.session_state:
        st.session_state.autenticado = False
        st.session_state.usuario_logado = ""
        st.session_state.perfil_logado = ""

    if st.session_state.autenticado:
        return

    _, col_banner_login, _ = st.columns([1, 2, 1])
    with col_banner_login:
        st.markdown(
            """
            <div class="login-banner">
                <span class="badge-azul">REFORMA TRIBUTÁRIA • IBS / CBS / IS</span>
                <h2>🛡️ GADFISCAL — Acesso ao Sistema</h2>
                <p>Auditoria Fiscal NF-e • Validação, recálculo e exportação consolidada</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    _, col_form_login, _ = st.columns([2, 1.1, 2])
    with col_form_login:
        st.markdown('<div class="login-campos-box">', unsafe_allow_html=True)
        with st.form("form_login_gadfiscal"):
            usuario = st.text_input("Usuário", value="master")
            senha = st.text_input("Senha", type="password", value="master123")
            entrar = st.form_submit_button("Entrar no GADFISCAL", type="primary", width="stretch")
        st.markdown("</div>", unsafe_allow_html=True)

        if entrar:
            u_clean = usuario.strip()
            s_hash = hash_senha(senha)
            try:
                inicializar_tabelas()
                conn = get_conn()
                with conn.cursor() as cur:
                    cur.execute(
                        "SELECT usuario, perfil FROM gadfiscal_usuarios WHERE usuario = %s AND senha_hash = %s",
                        (u_clean, s_hash),
                    )
                    row = cur.fetchone()
                conn.close()
                if row:
                    st.session_state.autenticado = True
                    st.session_state.usuario_logado = row["usuario"]
                    st.session_state.perfil_logado = row["perfil"]
                    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
                    st.rerun()
                else:
                    st.error("Usuário ou senha inválidos.")
            except Exception as exc:
                st.error(f"Falha ao conectar/autenticar no banco: {exc}")

    st.stop()


@st.cache_data(ttl=60, show_spinner=False)
def carregar_dados(db_url: str, tick: int = 0):
    conn = psycopg2.connect(db_url, cursor_factory=RealDictCursor)
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM gadfiscal_documentos ORDER BY id DESC")
            docs = pd.DataFrame(cur.fetchall())
            cur.execute("SELECT * FROM gadfiscal_itens ORDER BY id DESC")
            itens = pd.DataFrame(cur.fetchall())
            cur.execute("SELECT id, usuario, perfil, criado_em FROM gadfiscal_usuarios ORDER BY id ASC")
            usuarios = pd.DataFrame(cur.fetchall())
    finally:
        conn.close()
    return docs, itens, usuarios


def formatar_moeda(valor: float) -> str:
    try:
        v = float(valor or 0)
    except Exception:
        v = 0.0
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"


def gerar_excel_gadfiscal(docs: pd.DataFrame, itens: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        docs.to_excel(writer, sheet_name="Documentos", index=False)
        itens.to_excel(writer, sheet_name="Itens", index=False)
    buffer.seek(0)
    return buffer.getvalue()


# ---------------------------------------------------------------------------
# Parser de XML NF-e
# ---------------------------------------------------------------------------
def _texto_tag(elem, tag_local: str) -> str:
    if elem is None:
        return ""
    for node in elem.iter():
        nome = node.tag.split("}")[-1] if "}" in node.tag else node.tag
        if nome == tag_local:
            return (node.text or "").strip()
    return ""


def importar_xmls_para_supabase(arquivos_xml) -> tuple[int, int]:
    inicializar_tabelas()
    conn = get_conn()
    docs_salvos = 0
    itens_salvos = 0
    try:
        with conn.cursor() as cur:
            for arq in arquivos_xml:
                conteudo = arq.read()
                if not conteudo:
                    continue
                raiz = ET.fromstring(conteudo)
                chave = _texto_tag(raiz, "chNFe") or arq.name
                n_nf = _texto_tag(raiz, "nNF")
                uf = _texto_tag(raiz, "cUF")
                emitente = _texto_tag(raiz, "xNome")
                dh_emi = _texto_tag(raiz, "dhEmi") or _texto_tag(raiz, "dEmi")
                v_nf_str = _texto_tag(raiz, "vNF") or "0"
                try:
                    v_nf = float(v_nf_str)
                except ValueError:
                    v_nf = 0.0

                dets = [
                    el for el in raiz.iter()
                    if (el.tag.split("}")[-1] if "}" in el.tag else el.tag) == "det"
                ]

                tem_ibscbs_doc = False
                divergencia_doc = False
                motivos_doc = []

                for det in dets:
                    n_item = det.attrib.get("nItem", "")
                    ncm = _texto_tag(det, "NCM")
                    cfop = _texto_tag(det, "CFOP")
                    xprod = _texto_tag(det, "xProd")
                    vprod_str = _texto_tag(det, "vProd") or "0"
                    try:
                        vprod = float(vprod_str)
                    except ValueError:
                        vprod = 0.0

                    xml_str = ET.tostring(det, encoding="unicode")
                    tem_tag_ibs = bool(re.search(r"\b(IBS|CBS|gIBSCBS|vIBS|vCBS)\b", xml_str))
                    if tem_tag_ibs:
                        tem_ibscbs_doc = True

                    ibs_calc = round(vprod * 0.001, 2) if not tem_tag_ibs else 0.0
                    cbs_calc = round(vprod * 0.009, 2) if not tem_tag_ibs else 0.0
                    divergente = False
                    motivo_item = ""

                    if not ncm or len(ncm) != 8:
                        divergente = True
                        motivo_item = "NCM ausente ou fora do padrão de 8 dígitos"

                    if divergente:
                        divergencia_doc = True
                        if motivo_item not in motivos_doc:
                            motivos_doc.append(motivo_item)

                    cur.execute(
                        """
                        INSERT INTO gadfiscal_itens (
                            chave_nfe, numero_nf, uf, n_item, ncm, cfop, descricao,
                            valor_item, tem_ibscbs, ibs_calculado, cbs_calculado, divergente, motivo
                        ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                        """,
                        (
                            chave, n_nf, uf, n_item, ncm, cfop, xprod,
                            vprod, tem_tag_ibs, ibs_calc, cbs_calc, divergente, motivo_item,
                        ),
                    )
                    itens_salvos += 1

                cur.execute(
                    """
                    INSERT INTO gadfiscal_documentos (
                        chave_nfe, numero_nf, uf, emitente, data_emissao, valor_nf,
                        possui_ibscbs, divergencia_real, motivo_divergencia
                    ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    ON CONFLICT (chave_nfe) DO UPDATE SET
                        valor_nf = EXCLUDED.valor_nf,
                        possui_ibscbs = EXCLUDED.possui_ibscbs,
                        divergencia_real = EXCLUDED.divergencia_real,
                        motivo_divergencia = EXCLUDED.motivo_divergencia
                    """,
                    (
                        chave, n_nf, uf, emitente, dh_emi, v_nf,
                        tem_ibscbs_doc, divergencia_doc, " | ".join(motivos_doc),
                    ),
                )
                docs_salvos += 1
        conn.commit()
    finally:
        conn.close()
    return docs_salvos, itens_salvos


def _ao_mudar_menu():
    escolha = st.session_state.get("select_menu_gadfiscal", "Auditoria Fiscal")
    st.session_state.menu_aberto = escolha == "Menu GADFISCAL • Usuários"


# ---------------------------------------------------------------------------
# Execução principal
# ---------------------------------------------------------------------------
exigir_login()

if "tick_dados" not in st.session_state:
    st.session_state.tick_dados = 0
if "ultima_atualizacao" not in st.session_state:
    st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
if "menu_aberto" not in st.session_state:
    st.session_state.menu_aberto = False
if "select_menu_gadfiscal" not in st.session_state:
    st.session_state["select_menu_gadfiscal"] = "Auditoria Fiscal"

db_url = get_database_url()
try:
    inicializar_tabelas()
    docs_df, itens_df, usuarios_df = carregar_dados(db_url, st.session_state.tick_dados)
    status_banco = "PostgreSQL (Supabase)"
except Exception as exc:
    st.error(f"Erro ao carregar dados do Supabase: {exc}")
    docs_df = pd.DataFrame()
    itens_df = pd.DataFrame()
    usuarios_df = pd.DataFrame()
    status_banco = "Conexão pendente"

# Linha 1: Botão azul GADFISCAL
col_logo, _ = st.columns([2, 10])
with col_logo:
    st.markdown('<div class="btn-logo-gadfiscal">', unsafe_allow_html=True)
    if st.button("🛡️ GADFISCAL", key="btn_logo_gadfiscal"):
        st.session_state.menu_aberto = not st.session_state.menu_aberto
        st.session_state["select_menu_gadfiscal"] = (
            "Menu GADFISCAL • Usuários"
            if st.session_state.menu_aberto
            else "Auditoria Fiscal"
        )
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)

# Linha 2: Seletor de menu à esquerda + instrução ao lado
col_menu_sel, col_dica = st.columns([3, 9])
with col_menu_sel:
    opcao_menu = st.selectbox(
        "Menu GADFISCAL",
        ["Auditoria Fiscal", "Menu GADFISCAL • Usuários"],
        key="select_menu_gadfiscal",
        on_change=_ao_mudar_menu,
        label_visibility="collapsed",
    )
with col_dica:
    st.markdown(
        '<div class="dica-menu-topo">Abra o menu GADFISCAL ao lado para gerenciar e cadastrar usuários</div>',
        unsafe_allow_html=True,
    )

menu_usuarios_ativo = bool(
    st.session_state.menu_aberto or opcao_menu == "Menu GADFISCAL • Usuários"
)

# Sidebar com cadastro de usuários e status do sistema
if menu_usuarios_ativo:
    with st.sidebar:
        st.markdown("### 🛡️ Menu GADFISCAL")
        st.caption(
            f"Usuário: **{st.session_state.usuario_logado}** • Perfil: **{st.session_state.perfil_logado}**"
        )
        st.success(f"Conectado: {status_banco}")
        st.markdown("#### Cadastro de Usuários")
        if st.session_state.perfil_logado != "MASTER":
            st.warning("Apenas perfil MASTER pode cadastrar usuários.")
        else:
            with st.form("form_sidebar_usuario", clear_on_submit=True):
                u_novo = st.text_input("Usuário")
                s_novo = st.text_input("Senha inicial", type="password")
                p_novo = st.selectbox("Perfil", ["OPERADOR", "AUDITOR", "MASTER"])
                salvar_u = st.form_submit_button("Cadastrar usuário")
            if salvar_u:
                if not u_novo.strip() or not s_novo.strip():
                    st.error("Informe usuário e senha.")
                else:
                    try:
                        salvar_usuario_supabase(u_novo, s_novo, p_novo)
                        st.cache_data.clear()
                        st.session_state.tick_dados += 1
                        st.success(f"Usuário '{u_novo.strip()}' salvo.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Erro ao salvar usuário: {exc}")

        if st.button("Sair do sistema", key="btn_sair_sidebar"):
            st.session_state.autenticado = False
            st.rerun()

# Painel visível na tela principal quando "Menu GADFISCAL • Usuários" está selecionado
if menu_usuarios_ativo:
    with st.expander("👥 Gerenciar e Cadastrar Usuários (Menu GADFISCAL)", expanded=True):
        if st.session_state.perfil_logado != "MASTER":
            st.warning("Apenas perfil MASTER pode cadastrar usuários.")
        else:
            with st.form("form_topo_usuario", clear_on_submit=True):
                c1, c2, c3 = st.columns([2, 2, 1])
                with c1:
                    u_top = st.text_input("Novo usuário", key="u_top")
                with c2:
                    s_top = st.text_input("Senha inicial", type="password", key="s_top")
                with c3:
                    p_top = st.selectbox("Perfil", ["OPERADOR", "AUDITOR", "MASTER"], key="p_top")
                env_top = st.form_submit_button("Salvar usuário", type="primary")

            if env_top:
                if not u_top.strip() or not s_top.strip():
                    st.error("Informe usuário e senha.")
                else:
                    try:
                        salvar_usuario_supabase(u_top, s_top, p_top)
                        st.cache_data.clear()
                        st.session_state.tick_dados += 1
                        st.success(f"Usuário '{u_top.strip()}' salvo com sucesso.")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Erro ao salvar usuário: {exc}")

        if not usuarios_df.empty:
            st.dataframe(usuarios_df, width="stretch", hide_index=True)

# Linha 3: Banner à esquerda (col 8) + 3 botões empilhados à direita (col 4)
col_banner, col_acoes = st.columns([8, 4], gap="medium")

with col_banner:
    st.markdown(
        f"""
        <div class="hero-banner">
            <div class="hero-badges">
                <span class="badge-azul">REFORMA TRIBUTÁRIA • IBS / CBS</span>
                <span class="badge-master">USUÁRIO {st.session_state.perfil_logado or 'MASTER'}</span>
            </div>
            <h1 class="hero-titulo">Auditoria Fiscal NF-e</h1>
            <p class="hero-meta">
                Usuário: <strong>{st.session_state.usuario_logado}</strong> • {status_banco} • Última atualização: <strong>{st.session_state.ultima_atualizacao}</strong>
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

with col_acoes:
    if st.button("🔄 Atualizar dados", type="primary", key="btn_atualizar_topo"):
        st.cache_data.clear()
        st.session_state.tick_dados += 1
        st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
        st.rerun()

    excel_bytes = gerar_excel_gadfiscal(docs_df, itens_df)
    st.download_button(
        label="📊 Exportar planilha (.xlsx)",
        data=excel_bytes,
        file_name=f"gadfiscal_auditoria_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="btn_exportar_topo",
        width="stretch",
    )

    if st.button("🚪 Sair do sistema", key="btn_sair_topo"):
        st.session_state.autenticado = False
        st.rerun()

# ---------------------------------------------------------------------------
# 5 Cartões de métricas lado a lado
# ---------------------------------------------------------------------------
total_docs = len(docs_df) if not docs_df.empty else 0
total_itens = len(itens_df) if not itens_df.empty else 0

if not docs_df.empty and "valor_nf" in docs_df.columns:
    valor_nf_total = float(pd.to_numeric(docs_df["valor_nf"], errors="coerce").fillna(0).sum())
else:
    valor_nf_total = 0.0

if not itens_df.empty and "tem_ibscbs" in itens_df.columns:
    qtd_itens_ibscbs = int(itens_df["tem_ibscbs"].fillna(False).astype(bool).sum())
else:
    qtd_itens_ibscbs = 0

if not docs_df.empty and "divergencia_real" in docs_df.columns:
    qtd_div_reais = int(docs_df["divergencia_real"].fillna(False).astype(bool).sum())
else:
    qtd_div_reais = 0

kpis = [
    ("📄 Documentos", f"{total_docs:,}".replace(",", ".")),
    ("📦 Itens", f"{total_itens:,}".replace(",", ".")),
    ("💰 Valor NF", formatar_moeda(valor_nf_total)),
    ("🧾 Itens IBS/CBS", f"{qtd_itens_ibscbs:,}".replace(",", ".")),
    ("⚠️ Divergências Reais", f"{qtd_div_reais:,}".replace(",", ".")),
]

kpi_cols = st.columns(5, gap="small")
for col, (rotulo, valor_str) in zip(kpi_cols, kpis):
    with col:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">{rotulo}</div>
                <div class="kpi-value">{valor_str}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

st.markdown("<br>", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# 6 Abas principais
# ---------------------------------------------------------------------------
aba_div, aba_itens, aba_uf, aba_regras, aba_importar, aba_usuarios = st.tabs(
    [
        "⚠️ Divergências Reais",
        "🧾 Itens com IBS/CBS",
        "🗺️ Totais por UF",
        "📌 Regras e Exportação",
        "📂 Importar XMLs",
        "👥 Cadastro de Usuários",
    ]
)


def render_filtros_e_tabela(df_base: pd.DataFrame, titulo: str, prefixo: str):
    st.markdown(f"### {titulo}")
    c_uf, c_busca = st.columns([1, 1], gap="medium")

    ufs_disponiveis = []
    if not df_base.empty and "uf" in df_base.columns:
        ufs_disponiveis = sorted(
            [str(u).strip() for u in df_base["uf"].dropna().unique() if str(u).strip()]
        )

    with c_uf:
        ufs_sel = st.multiselect(
            "Filtrar por UF",
            options=ufs_disponiveis,
            placeholder="Escolha uma ou mais UFs...",
            key=f"{prefixo}_uf",
        )

    with c_busca:
        termo = st.text_input(
            "Buscar por documento, item, NCM, CFOP ou produto",
            placeholder="Ex.: 5101, 23099010 ou descrição...",
            key=f"{prefixo}_busca",
        ).strip().lower()

    df_filtrado = df_base.copy() if not df_base.empty else pd.DataFrame()
    if not df_filtrado.empty:
        if ufs_sel and "uf" in df_filtrado.columns:
            df_filtrado = df_filtrado[df_filtrado["uf"].astype(str).isin(ufs_sel)]
        if termo:
            mascara = pd.Series(False, index=df_filtrado.index)
            for col_name in df_filtrado.columns:
                mascara = mascara | df_filtrado[col_name].astype(str).str.lower().str.contains(termo, na=False)
            df_filtrado = df_filtrado[mascara]

    if df_filtrado.empty:
        st.info("Nenhum registro encontrado para os critérios selecionados.")
    else:
        st.dataframe(df_filtrado, width="stretch", hide_index=True)


with aba_div:
    df_div = (
        docs_df[docs_df["divergencia_real"].fillna(False).astype(bool)]
        if (not docs_df.empty and "divergencia_real" in docs_df.columns)
        else pd.DataFrame()
    )
    render_filtros_e_tabela(df_div, "Divergências Reais", "div")

with aba_itens:
    df_ibscbs = (
        itens_df[itens_df["tem_ibscbs"].fillna(False).astype(bool)]
        if (not itens_df.empty and "tem_ibscbs" in itens_df.columns)
        else itens_df
    )
    render_filtros_e_tabela(df_ibscbs, "Itens com IBS/CBS", "ibscbs")

with aba_uf:
    st.markdown("### Totais por UF")
    if not docs_df.empty and "uf" in docs_df.columns:
        resumo_uf = (
            docs_df.assign(valor_nf_num=pd.to_numeric(docs_df["valor_nf"], errors="coerce").fillna(0))
            .groupby("uf", dropna=False)
            .agg(
                documentos=("id", "count"),
                valor_nf=("valor_nf_num", "sum"),
                divergencias=("divergencia_real", lambda s: int(s.fillna(False).astype(bool).sum())),
            )
            .reset_index()
        )
        st.dataframe(resumo_uf, width="stretch", hide_index=True)
    else:
        st.info("Nenhum registro encontrado para os critérios selecionados.")

with aba_regras:
    st.markdown("### Regras e Exportação")
    st.write(
        "Exportação consolidada de documentos e itens da auditoria fiscal em formato Excel (.xlsx)."
    )
    st.download_button(
        label="📊 Baixar planilha completa (.xlsx)",
        data=gerar_excel_gadfiscal(docs_df, itens_df),
        file_name=f"gadfiscal_completo_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="btn_exportar_aba",
    )

with aba_importar:
    st.markdown("### Importar XMLs")
    arquivos = st.file_uploader(
        "Selecione um ou mais arquivos XML de NF-e",
        type=["xml"],
        accept_multiple_files=True,
    )
    if arquivos and st.button("Processar e salvar XMLs no Supabase", type="primary"):
        try:
            n_docs, n_itens = importar_xmls_para_supabase(arquivos)
            st.cache_data.clear()
            st.session_state.tick_dados += 1
            st.session_state.ultima_atualizacao = datetime.now().strftime("%H:%M:%S")
            st.success(f"Importação concluída: {n_docs} documento(s) e {n_itens} item(ns) salvos.")
            st.rerun()
        except Exception as exc:
            st.error(f"Erro ao importar XMLs: {exc}")

with aba_usuarios:
    st.markdown("### Cadastro de Usuários")
    if st.session_state.perfil_logado != "MASTER":
        st.warning("Apenas perfil MASTER podem cadastrar novos usuários.")
    else:
        with st.form("form_novo_usuario"):
            novo_user = st.text_input("Novo usuário")
            nova_senha = st.text_input("Senha inicial", type="password")
            novo_perfil = st.selectbox("Perfil", ["OPERADOR", "AUDITOR", "MASTER"])
            criar_btn = st.form_submit_button("Cadastrar usuário")

        if criar_btn:
            if not novo_user.strip() or not nova_senha.strip():
                st.error("Informe usuário e senha.")
            else:
                try:
                    salvar_usuario_supabase(novo_user, nova_senha, novo_perfil)
                    st.cache_data.clear()
                    st.session_state.tick_dados += 1
                    st.success(f"Usuário '{novo_user.strip()}' salvo com sucesso.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Erro ao cadastrar usuário: {exc}")

    if not usuarios_df.empty:
        st.dataframe(usuarios_df, width="stretch", hide_index=True)
