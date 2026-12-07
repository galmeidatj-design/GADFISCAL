import re
from datetime import datetime, timezone
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st
from sqlalchemy import (
    Boolean,
    Column,
    DateTime,
    Integer,
    String,
    Text,
    inspect,
    text,
)


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _somente_digitos(val: Any) -> str:
    return re.sub(r"\D", "", str(val or ""))


def _formatar_doc(val: Any) -> str:
    d = _somente_digitos(val)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return str(val or "").strip()


def criar_modelo_escritorio(base: Any) -> Any:
    """Cria o modelo ORM EscritorioContabilidade (tabela escritorios_contabilidade)."""

    class EscritorioContabilidade(base):
        __tablename__ = "escritorios_contabilidade"

        id = Column(Integer, primary_key=True, index=True)
        codigo_escritorio = Column(String(40), unique=True, nullable=False, index=True)
        cnpj_cpf = Column(String(20), unique=True, nullable=False, index=True)
        razao_social = Column(String(255), nullable=False, index=True)
        nome_fantasia = Column(String(255), default="")
        email = Column(String(180), default="")
        telefone = Column(String(40), default="")
        plano = Column(String(60), default="PROFISSIONAL")
        limite_funcionarios = Column(Integer, default=10, nullable=False)
        limite_clientes = Column(Integer, default=100, nullable=False)
        ativo = Column(Boolean, default=True, nullable=False, index=True)
        observacao = Column(Text, default="")
        criado_em = Column(DateTime, default=_utcnow)
        atualizado_em = Column(DateTime, default=_utcnow, onupdate=_utcnow)

    return EscritorioContabilidade


_ESCRITORIOS_SCHEMA_VERIFICADO = False


def garantir_estrutura_escritorios(engine: Any) -> None:
    """Adiciona escritorio_id automaticamente nas tabelas existentes uma única vez no startup."""
    global _ESCRITORIOS_SCHEMA_VERIFICADO
    if _ESCRITORIOS_SCHEMA_VERIFICADO or engine is None:
        return
    tabelas_alvo = [
        "usuarios",
        "lotes_importacao",
        "documentos_fiscais",
        "itens_fiscais",
        "regras_tributarias",
        "controle_credito_mensal",
        "empresas_cadastro",
        "registros_credito_1100_1500",
        "licencas_passaporte",
        "fontes_atualizacao_tributaria",
        "logs_auditoria",
    ]
    try:
        insp = inspect(engine)
        existentes = set(insp.get_table_names())
        with engine.begin() as conn:
            for tb in tabelas_alvo:
                if tb not in existentes:
                    continue
                cols = {c["name"] for c in insp.get_columns(tb)}
                if "escritorio_id" not in cols:
                    conn.execute(text(f"ALTER TABLE {tb} ADD COLUMN escritorio_id INTEGER DEFAULT 1"))
                    try:
                        conn.execute(text(f"CREATE INDEX IF NOT EXISTS ix_{tb}_escritorio_id ON {tb} (escritorio_id)"))
                    except Exception:
                        pass
        _ESCRITORIOS_SCHEMA_VERIFICADO = True
    except Exception:
        pass


def inicializar_escritorio_padrao(
    session_factory: Callable[[], Any],
    escritorio_model: Any,
    usuario_model: Any,
    modelos_dados: List[Any],
) -> int:
    """Garante o Escritório Matriz padrão (ID 1) e vincula registros antigos sem escritorio_id."""
    db = session_factory()
    try:
        matriz = db.query(escritorio_model).order_by(escritorio_model.id.asc()).first()
        if not matriz:
            matriz = escritorio_model(
                codigo_escritorio="ESC-0001",
                cnpj_cpf="00000000000191",
                razao_social="Escritório Matriz (Plataforma)",
                nome_fantasia="Matriz GADFISCAL",
                email="admin@gadfiscal.local",
                plano="MASTER",
                limite_funcionarios=999,
                limite_clientes=9999,
                ativo=True,
                observacao="Escritório Matriz padrão criado automaticamente na inicialização.",
            )
            db.add(matriz)
            db.commit()
            db.refresh(matriz)

        esc_id = int(matriz.id)

        db.query(usuario_model).filter(
            (usuario_model.escritorio_id.is_(None)) | (usuario_model.escritorio_id <= 0)
        ).update({"escritorio_id": esc_id}, synchronize_session=False)

        for mdl in modelos_dados:
            if hasattr(mdl, "escritorio_id"):
                db.query(mdl).filter(
                    (mdl.escritorio_id.is_(None)) | (mdl.escritorio_id <= 0)
                ).update({"escritorio_id": esc_id}, synchronize_session=False)

        db.commit()
        return esc_id
    finally:
        db.close()


def obter_contexto_escritorio(
    session_factory: Callable[[], Any],
    escritorio_model: Any,
    escritorio_id: Optional[int],
) -> Dict[str, Any]:
    """Retorna os metadados do escritório ativo para armazenar e exibir na sessão."""
    if not escritorio_id:
        return {
            "escritorio_id": None,
            "codigo_escritorio": "",
            "razao_social": "Não vinculado",
            "nome_fantasia": "",
            "cnpj_cpf": "",
            "plano": "",
            "limite_funcionarios": 0,
            "limite_clientes": 0,
            "ativo": False,
            "is_master": False,
        }
    db = session_factory()
    try:
        esc = db.query(escritorio_model).filter(escritorio_model.id == int(escritorio_id)).first()
        if not esc:
            return {
                "escritorio_id": int(escritorio_id),
                "codigo_escritorio": "",
                "razao_social": f"Escritório #{escritorio_id}",
                "nome_fantasia": "",
                "cnpj_cpf": "",
                "plano": "",
                "limite_funcionarios": 0,
                "limite_clientes": 0,
                "ativo": False,
                "is_master": int(escritorio_id) == 1,
            }
        return {
            "escritorio_id": int(esc.id),
            "codigo_escritorio": esc.codigo_escritorio or "",
            "razao_social": esc.razao_social or "",
            "nome_fantasia": esc.nome_fantasia or "",
            "cnpj_cpf": esc.cnpj_cpf or "",
            "plano": esc.plano or "PROFISSIONAL",
            "limite_funcionarios": int(esc.limite_funcionarios or 10),
            "limite_clientes": int(esc.limite_clientes or 100),
            "ativo": bool(esc.ativo),
            "is_master": int(esc.id) == 1,
        }
    finally:
        db.close()


def validar_escritorio_ativo(
    session_factory: Callable[[], Any],
    escritorio_model: Any,
    escritorio_id: Optional[int],
) -> Tuple[bool, str]:
    """Valida se o escritório da sessão existe e está ativo antes de liberar o acesso."""
    if not escritorio_id:
        return False, "Usuário sem escritório contábil vinculado."
    db = session_factory()
    try:
        esc = db.query(escritorio_model).filter(escritorio_model.id == int(escritorio_id)).first()
        if not esc:
            return False, "Escritório contábil não encontrado no cadastro."
        if not esc.ativo:
            return False, f"Acesso bloqueado: o escritório '{esc.razao_social}' ({esc.codigo_escritorio}) está inativo/suspenso."
        return True, "OK"
    finally:
        db.close()


def _gerar_proximo_codigo_escritorio(db: Any, escritorio_model: Any) -> str:
    ultimo = db.query(escritorio_model).order_by(escritorio_model.id.desc()).first()
    prox = (int(ultimo.id) + 1) if ultimo else 1
    return f"ESC-{prox:04d}"


def renderizar_aba_escritorios_e_equipe(
    session_factory: Callable[[], Any],
    escritorio_model: Any,
    usuario_model: Any,
    regra_model: Any,
    usuario_id_logado: int,
    usuario_papel_logado: str,
    escritorio_id_logado: int,
    hash_senha_fn: Callable[[str], str],
    somente_digitos_fn: Callable[[Any], str] = _somente_digitos,
    formatar_doc_fn: Callable[[Any], str] = _formatar_doc,
    utc_now_fn: Callable[[], datetime] = _utcnow,
) -> None:
    """
    Renderiza a gestão em 3 níveis:
    - Master / Super Admin (escritorio_id == 1 e ADMIN): gerencia todos os escritórios e equipes.
    - Admin do Escritório (escritorio_id > 1 e ADMIN): gerencia apenas os funcionários do próprio escritorio_id.
    """
    is_master = int(escritorio_id_logado) == 1 and str(usuario_papel_logado or "").upper() == "ADMIN"

    st.markdown('<div class="section-card">', unsafe_allow_html=True)

    # Única sessão de leitura inicial para evitar múltiplas aberturas no mesmo rerun
    db = session_factory()
    try:
        if is_master:
            escritorios = db.query(escritorio_model).order_by(escritorio_model.id.asc()).all()
            usuarios_todos = db.query(usuario_model).order_by(usuario_model.escritorio_id.asc(), usuario_model.id.asc()).all()
            esc_atual_obj = None
        else:
            escritorios = []
            usuarios_todos = (
                db.query(usuario_model)
                .filter(usuario_model.escritorio_id == int(escritorio_id_logado))
                .order_by(usuario_model.id.asc())
                .all()
            )
            esc_atual_obj = db.query(escritorio_model).filter(escritorio_model.id == int(escritorio_id_logado)).first()
    finally:
        db.close()

    usuarios_por_esc: Dict[int, List[Any]] = {}
    for u in usuarios_todos:
        eid = int(u.escritorio_id or 0)
        usuarios_por_esc.setdefault(eid, []).append(u)

    if is_master:
        st.markdown('<div class="section-title">🏢 Administração Global de Escritórios e Equipes (Super Admin)</div>', unsafe_allow_html=True)

        k1, k2, k3 = st.columns(3)
        k1.metric("Escritórios Cadastrados", len(escritorios))
        k2.metric("Escritórios Ativos", sum(1 for e in escritorios if e.ativo))
        k3.metric("Total de Usuários / Funcionários", len(usuarios_todos))

        st.markdown("#### 1. Cadastrar Novo Escritório Comprador (com Gestor Admin e Regras Base)")
        with st.form("form_novo_escritorio_master"):
            e1, e2, e3, e4 = st.columns(4)
            esc_cnpj = e1.text_input("CNPJ / CPF do Escritório *", value="")
            esc_razao = e2.text_input("Razão Social *", value="")
            esc_fantasia = e3.text_input("Nome Fantasia", value="")
            esc_email = e4.text_input("E-mail do Escritório", value="")

            e5, e6, e7, e8 = st.columns(4)
            esc_fone = e5.text_input("Telefone / WhatsApp", value="")
            esc_plano = e6.selectbox("Plano", ["STARTER", "PROFISSIONAL", "ENTERPRISE", "CUSTOM"])
            esc_lim_func = e7.number_input("Limite de Funcionários", min_value=1, max_value=999, value=10)
            esc_lim_cli = e8.number_input("Limite de Clientes (CPF/CNPJ)", min_value=1, max_value=99999, value=100)

            st.caption("Dados do Gestor / Admin Inicial do Escritório:")
            g1, g2, g3, g4 = st.columns(4)
            adm_nome = g1.text_input("Nome do Gestor *", value="")
            adm_user = g2.text_input("Login (username) *", value="")
            adm_email = g3.text_input("E-mail do Gestor *", value="")
            adm_senha = g4.text_input("Senha Inicial *", type="password", value="")

            esc_obs = st.text_input("Observação Comercial / Contratual", value="")

            if st.form_submit_button("Criar Escritório e Gestor Inicial", type="primary"):
                doc_limpo = somente_digitos_fn(esc_cnpj)
                u_login = adm_user.strip().lower()
                u_mail = adm_email.strip().lower()
                if not doc_limpo or not esc_razao.strip() or not adm_nome.strip() or not u_login or not u_mail or not adm_senha:
                    st.warning("Preencha todos os campos obrigatórios (*) do escritório e do gestor inicial.")
                elif len(adm_senha) < 6:
                    st.warning("A senha inicial do gestor deve ter pelo menos 6 caracteres.")
                else:
                    db_c = session_factory()
                    try:
                        dup_doc = db_c.query(escritorio_model).filter(escritorio_model.cnpj_cpf == doc_limpo).first()
                        dup_usr = db_c.query(usuario_model).filter((usuario_model.username == u_login) | (usuario_model.email == u_mail)).first()
                        if dup_doc:
                            st.error("Já existe um escritório cadastrado com este CNPJ/CPF.")
                        elif dup_usr:
                            st.error("Já existe um usuário com este login ou e-mail.")
                        else:
                            cod_novo = _gerar_proximo_codigo_escritorio(db_c, escritorio_model)
                            novo_esc = escritorio_model(
                                codigo_escritorio=cod_novo,
                                cnpj_cpf=doc_limpo,
                                razao_social=esc_razao.strip(),
                                nome_fantasia=esc_fantasia.strip(),
                                email=esc_email.strip() or u_mail,
                                telefone=esc_fone.strip(),
                                plano=esc_plano,
                                limite_funcionarios=int(esc_lim_func),
                                limite_clientes=int(esc_lim_cli),
                                ativo=True,
                                observacao=esc_obs.strip(),
                            )
                            db_c.add(novo_esc)
                            db_c.flush()

                            novo_admin = usuario_model(
                                escritorio_id=novo_esc.id,
                                nome=adm_nome.strip(),
                                username=u_login,
                                email=u_mail,
                                senha_hash=hash_senha_fn(adm_senha),
                                papel="ADMIN",
                                ativo=True,
                            )
                            db_c.add(novo_admin)
                            db_c.flush()

                            db_c.add_all(
                                [
                                    regra_model(
                                        escritorio_id=novo_esc.id,
                                        usuario_id=novo_admin.id,
                                        nome_regra="Simples Nacional (CRT 1/2 - Sem Destaque IBS/CBS em 2026)",
                                        ativa=True,
                                        prioridade=10,
                                        crt_emitente="1",
                                        regime_tributario="SIMPLES",
                                        aliq_ibs_uf_esperada=0.0,
                                        aliq_ibs_mun_esperada=0.0,
                                        aliq_cbs_esperada=0.0,
                                        aliq_pis_esperada=0.0,
                                        aliq_cofins_esperada=0.0,
                                        observacao="Regra inicial do escritório.",
                                    ),
                                    regra_model(
                                        escritorio_id=novo_esc.id,
                                        usuario_id=novo_admin.id,
                                        nome_regra="Padrão Operações Tributadas (IBS/CBS Teste 0,10% / 0,90%)",
                                        ativa=True,
                                        prioridade=100,
                                        aliq_ibs_uf_esperada=0.10,
                                        aliq_ibs_mun_esperada=0.00,
                                        aliq_cbs_esperada=0.90,
                                        aliq_pis_esperada=1.65,
                                        aliq_cofins_esperada=7.60,
                                        observacao="Regra base configurável do escritório.",
                                    ),
                                ]
                            )
                            db_c.commit()
                            st.success(f"Escritório {cod_novo} — '{esc_razao.strip()}' criado com sucesso!")
                            st.rerun()
                    finally:
                        db_c.close()

        st.divider()
        st.markdown("#### 2. Escritórios Cadastrados")
        if escritorios:
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "ID": e.id,
                            "Código": e.codigo_escritorio,
                            "CNPJ/CPF": formatar_doc_fn(e.cnpj_cpf),
                            "Razão Social": e.razao_social,
                            "Fantasia": e.nome_fantasia,
                            "Plano": e.plano,
                            "Funcionários": f"{len(usuarios_por_esc.get(e.id, []))} / {e.limite_funcionarios}",
                            "Limite Clientes": e.limite_clientes,
                            "Status": "Ativo" if e.ativo else "Bloqueado",
                            "Obs.": e.observacao,
                        }
                        for e in escritorios
                    ]
                ),
                use_container_width=True,
                hide_index=True,
            )

            esc_map = {f"#{e.id} ({e.codigo_escritorio}) — {e.razao_social} [{'Ativo' if e.ativo else 'Bloqueado'}]": e for e in escritorios}
            esc_sel_lbl = st.selectbox("Selecionar Escritório para Ação", list(esc_map.keys()), key="master_esc_sel")
            esc_sel = esc_map[esc_sel_lbl]

            m_c1, m_c2 = st.columns([2, 1])
            novo_plano_sel = m_c1.selectbox(
                "Alterar Plano do Escritório",
                ["STARTER", "PROFISSIONAL", "ENTERPRISE", "CUSTOM", "MASTER"],
                index=["STARTER", "PROFISSIONAL", "ENTERPRISE", "CUSTOM", "MASTER"].index(esc_sel.plano)
                if esc_sel.plano in ["STARTER", "PROFISSIONAL", "ENTERPRISE", "CUSTOM", "MASTER"]
                else 1,
                key="master_plano_sel",
            )
            if m_c1.button("Atualizar Plano", key="btn_upd_plano_esc"):
                db_p = session_factory()
                try:
                    obj_p = db_p.query(escritorio_model).filter(escritorio_model.id == esc_sel.id).first()
                    if obj_p:
                        obj_p.plano = novo_plano_sel
                        obj_p.atualizado_em = utc_now_fn()
                        db_p.commit()
                finally:
                    db_p.close()
                st.success("Plano atualizado.")
                st.rerun()

            if esc_sel.id != 1:
                if m_c2.button("Ativar / Bloquear Escritório", use_container_width=True, key="btn_toggle_esc_master"):
                    db_t = session_factory()
                    try:
                        obj_t = db_t.query(escritorio_model).filter(escritorio_model.id == esc_sel.id).first()
                        if obj_t:
                            obj_t.ativo = not bool(obj_t.ativo)
                            obj_t.atualizado_em = utc_now_fn()
                            db_t.commit()
                    finally:
                        db_t.close()
                    st.rerun()
            else:
                m_c2.caption("Escritório Matriz (ID 1) permanece sempre ativo.")

        st.divider()
        st.markdown("#### 3. Gerenciar Funcionários de um Escritório")
        esc_alvo_map = {f"#{e.id} ({e.codigo_escritorio}) — {e.razao_social}": e for e in escritorios}
        esc_alvo_lbl = st.selectbox("Escritório Alvo da Equipe", list(esc_alvo_map.keys()), key="master_equipe_esc_sel")
        esc_alvo_obj = esc_alvo_map[esc_alvo_lbl]
        esc_gestao_id = int(esc_alvo_obj.id)
        limite_func_atual = int(esc_alvo_obj.limite_funcionarios or 10)
    else:
        st.markdown('<div class="section-title">👥 Equipe e Funcionários do Escritório</div>', unsafe_allow_html=True)
        esc_gestao_id = int(escritorio_id_logado)
        razao_esc = esc_atual_obj.razao_social if esc_atual_obj else f"Escritório #{esc_gestao_id}"
        cod_esc = esc_atual_obj.codigo_escritorio if esc_atual_obj else ""
        plano_esc = esc_atual_obj.plano if esc_atual_obj else "PROFISSIONAL"
        limite_func_atual = int(esc_atual_obj.limite_funcionarios or 10) if esc_atual_obj else 10
        st.caption(
            f"Escritório: **{razao_esc}** (`{cod_esc}`) | Plano: **{plano_esc}**"
        )

    equipe = usuarios_por_esc.get(esc_gestao_id, [])
    ativos_equipe = sum(1 for u in equipe if bool(u.ativo))
    st.info(f"Funcionários ativos neste escritório: **{ativos_equipe} / {limite_func_atual}** (total cadastrado: {len(equipe)})")

    if equipe:
        st.dataframe(
            pd.DataFrame(
                [
                    {
                        "ID": u.id,
                        "Nome": u.nome,
                        "Login (username)": u.username,
                        "E-mail": u.email,
                        "Papel": u.papel,
                        "Status": "Ativo" if u.ativo else "Inativo",
                    }
                    for u in equipe
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )

        func_map = {f"#{u.id} — {u.nome} (@{u.username}) [{u.papel}]": u for u in equipe}
        func_sel_lbl = st.selectbox("Selecionar Funcionário", list(func_map.keys()), key=f"sel_func_esc_{esc_gestao_id}")
        func_sel = func_map[func_sel_lbl]

        fa1, fa2 = st.columns(2)
        with fa1:
            nova_senha_f = st.text_input("Nova Senha para o Funcionário (mín. 6 caracteres)", type="password", key=f"pwd_func_{esc_gestao_id}")
            if st.button("🔑 Redefinir Senha", key=f"btn_pwd_func_{esc_gestao_id}"):
                if len(nova_senha_f) < 6:
                    st.warning("Informe uma senha com pelo menos 6 caracteres.")
                else:
                    db_pw = session_factory()
                    try:
                        obj_pw = db_pw.query(usuario_model).filter(usuario_model.id == func_sel.id, usuario_model.escritorio_id == esc_gestao_id).first()
                        if obj_pw:
                            obj_pw.senha_hash = hash_senha_fn(nova_senha_f)
                            db_pw.commit()
                    finally:
                        db_pw.close()
                    st.success(f"Senha de {func_sel.nome} atualizada.")

        with fa2:
            st.write("")
            st.write("")
            if func_sel.id != usuario_id_logado:
                if st.button("Ativar / Desativar Funcionário", use_container_width=True, key=f"btn_tog_func_{esc_gestao_id}"):
                    db_tf = session_factory()
                    try:
                        obj_tf = db_tf.query(usuario_model).filter(usuario_model.id == func_sel.id, usuario_model.escritorio_id == esc_gestao_id).first()
                        if obj_tf:
                            if not obj_tf.ativo and ativos_equipe >= limite_func_atual:
                                st.error(f"Limite de funcionários ativos atingido ({limite_func_atual}).")
                            else:
                                obj_tf.ativo = not bool(obj_tf.ativo)
                                db_tf.commit()
                                st.rerun()
                    finally:
                        db_tf.close()
            else:
                st.caption("Você não pode desativar o próprio usuário logado.")

    st.divider()
    st.markdown("#### Cadastrar Novo Funcionário no Escritório")
    with st.form(f"form_novo_funcionario_esc_{esc_gestao_id}"):
        u1, u2, u3 = st.columns(3)
        un_nome = u1.text_input("Nome Completo *")
        un_user = u2.text_input("Usuário (login) *")
        un_email = u3.text_input("E-mail *")
        u4, u5 = st.columns(2)
        un_senha = u4.text_input("Senha inicial (mín. 6 caracteres) *", type="password")
        un_papel = u5.selectbox("Papel no Escritório", ["AUDITOR", "OPERADOR", "ADMIN"])

        if st.form_submit_button("Criar Funcionário", type="primary"):
            if ativos_equipe >= limite_func_atual:
                st.error(f"Limite de funcionários ativos do plano atingido ({limite_func_atual}).")
            elif not un_nome.strip() or not un_user.strip() or not un_email.strip() or not un_senha:
                st.warning("Preencha nome, usuário, e-mail e senha.")
            elif len(un_senha) < 6:
                st.warning("A senha inicial deve ter pelo menos 6 caracteres.")
            else:
                db_u = session_factory()
                try:
                    u_l = un_user.strip().lower()
                    u_e = un_email.strip().lower()
                    existe_u = db_u.query(usuario_model).filter((usuario_model.username == u_l) | (usuario_model.email == u_e)).first()
                    if existe_u:
                        st.error("Já existe um usuário com este login ou e-mail.")
                    else:
                        db_u.add(
                            usuario_model(
                                escritorio_id=esc_gestao_id,
                                nome=un_nome.strip(),
                                username=u_l,
                                email=u_e,
                                senha_hash=hash_senha_fn(un_senha),
                                papel=un_papel,
                                ativo=True,
                            )
                        )
                        db_u.commit()
                        st.success("Funcionário criado e vinculado ao escritório.")
                        st.rerun()
                finally:
                    db_u.close()

    st.markdown("</div>", unsafe_allow_html=True)
