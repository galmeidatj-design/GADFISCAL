from datetime import datetime, timezone
from typing import Any, Callable, Dict, List, Optional
import hashlib
import pandas as pd
import streamlit as st


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _gerar_codigo_passaporte_padrao(doc_limpo: str, escritorio_id: int) -> str:
    sufixo = hashlib.sha256(
        f"{escritorio_id}:{doc_limpo}:{_utcnow().timestamp()}".encode("utf-8")
    ).hexdigest()[:4].upper()
    doc_parte = (doc_limpo[-6:] if len(doc_limpo) >= 6 else doc_limpo).zfill(6)
    return f"GADF-{doc_parte}-{sufixo}"


def _fallback_hash_credencial(valor: str) -> str:
    return hashlib.sha256((valor or "").encode("utf-8")).hexdigest()


def identificar_e_validar_xml_por_cadastro(
    doc_parseado: Dict[str, Any],
    session_factory: Callable[[], Any],
    empresa_model: Any,
    licenca_model: Any,
    fatura_model: Any,
    escritorio_id: int,
    somente_digitos_fn: Callable[[Any], str],
    formatar_doc_fn: Callable[[Any], str],
    verificar_passaporte_fn: Callable[..., Dict[str, Any]],
    exigir_cadastro_cliente: bool = True,
    doc_cliente_restrito: str = "",
) -> Dict[str, Any]:
    """
    Identifica o cliente cadastrado (por CNPJ/CPF do emitente ou destinatário)
    e valida se o CNPJ/CPF possui licença de uso (passaporte) ativa para operar.
    """
    emit_doc = somente_digitos_fn(doc_parseado.get("cnpj_emitente"))
    dest_doc = somente_digitos_fn(doc_parseado.get("cnpj_destinatario"))
    doc_restrito = somente_digitos_fn(doc_cliente_restrito)

    db = session_factory()
    try:
        cadastros = (
            db.query(empresa_model)
            .filter(empresa_model.escritorio_id == escritorio_id)
            .all()
        )
    finally:
        db.close()

    mapa_cad: Dict[str, Any] = {}
    for emp in cadastros or []:
        c_emp = somente_digitos_fn(getattr(emp, "cnpj", ""))
        if c_emp:
            mapa_cad[c_emp] = emp

    candidatos: List[str] = []
    if doc_restrito:
        if doc_restrito in {emit_doc, dest_doc}:
            candidatos.append(doc_restrito)
        else:
            return {
                "permitido": False,
                "motivo": f"Documento fora do CNPJ/CPF autenticado ({formatar_doc_fn(doc_restrito)}).",
                "doc_identificado": emit_doc or dest_doc,
                "nome_cliente": str(doc_parseado.get("nome_emitente") or ""),
                "cadastrado": False,
                "codigo_passaporte": "",
            }
    else:
        for c in (emit_doc, dest_doc):
            if c and c not in candidatos:
                candidatos.append(c)

    if not candidatos:
        return {
            "permitido": False,
            "motivo": "XML sem CNPJ/CPF de emitente ou destinatário válido.",
            "doc_identificado": "",
            "nome_cliente": "",
            "cadastrado": False,
            "codigo_passaporte": "",
        }

    doc_escolhido = candidatos[0]
    for c in candidatos:
        if c in mapa_cad:
            doc_escolhido = c
            break

    emp_match = mapa_cad.get(doc_escolhido)
    nome_match = (
        getattr(emp_match, "razao_social", None)
        or (doc_parseado.get("nome_emitente") if doc_escolhido == emit_doc else "")
        or formatar_doc_fn(doc_escolhido)
    )
    nome_match = str(nome_match or "")

    if exigir_cadastro_cliente and not emp_match:
        return {
            "permitido": False,
            "motivo": (
                f"CNPJ/CPF {formatar_doc_fn(doc_escolhido)} ({nome_match}) não está cadastrado "
                f"na carteira de clientes da Matriz."
            ),
            "doc_identificado": doc_escolhido,
            "nome_cliente": nome_match,
            "cadastrado": False,
            "codigo_passaporte": "",
        }

    check_pass = verificar_passaporte_fn(
        session_factory=session_factory,
        licenca_model=licenca_model,
        fatura_model=fatura_model,
        doc_cliente=doc_escolhido,
        somente_digitos_fn=somente_digitos_fn,
        formatar_doc_fn=formatar_doc_fn,
        dias_tolerancia=5,
        exigir_cadastro=False,
        escritorio_id=escritorio_id,
    ) or {}

    lic_obj = check_pass.get("licenca")
    cod_pass = str(getattr(lic_obj, "codigo_passaporte", "") or "") if lic_obj else ""

    if not check_pass.get("permitido_operar", False):
        return {
            "permitido": False,
            "motivo": (
                f"CNPJ/CPF {formatar_doc_fn(doc_escolhido)} ({nome_match}) sem licença de uso (passaporte) ativa: "
                f"{check_pass.get('motivo', 'Licença inativa/pendente.')}"
            ),
            "doc_identificado": doc_escolhido,
            "nome_cliente": nome_match,
            "cadastrado": bool(emp_match),
            "codigo_passaporte": cod_pass,
        }

    return {
        "permitido": True,
        "motivo": str(check_pass.get("motivo") or "Passaporte ativo"),
        "doc_identificado": doc_escolhido,
        "nome_cliente": nome_match,
        "cadastrado": bool(emp_match),
        "codigo_passaporte": cod_pass,
    }


def renderizar_cadastro_clientes_e_passaporte(
    session_factory: Callable[[], Any],
    empresa_model: Any,
    licenca_model: Any,
    fatura_model: Any,
    escritorio_id: int,
    usuario_id: int,
    somente_digitos_fn: Callable[[Any], str],
    formatar_doc_fn: Callable[[Any], str],
    fmt_brl_fn: Callable[[Any], str],
    verificar_passaporte_fn: Callable[..., Dict[str, Any]],
    hash_credencial_fn: Optional[Callable[[str], str]] = None,
    **kwargs: Any,
) -> None:
    """
    Tela para o CNPJ/CPF Matriz cadastrar seus clientes (CNPJ/CPF) e emitir/gerenciar
    a licença de uso (passaporte) de cada cliente.
    """
    hash_fn = hash_credencial_fn or _fallback_hash_credencial
    registrar_log_fn = kwargs.get("registrar_log_fn")
    usuario_nome = str(kwargs.get("usuario_nome") or "")
    cliente_doc_restrito = somente_digitos_fn(kwargs.get("cliente_doc_restrito"))

    st.markdown("#### Cadastro de Clientes (CNPJ / CPF) e Licença de Uso (Passaporte)")
    st.caption(
        "Cadastre os clientes vinculados à Matriz informando o CNPJ/CPF, dados da empresa e o Passaporte de uso. "
        "Na importação dos XMLs, o sistema identifica automaticamente o CNPJ/CPF do cliente e valida se há passaporte ativo."
    )

    db = session_factory()
    try:
        q_cli = db.query(empresa_model).filter(empresa_model.escritorio_id == escritorio_id)
        q_lic = db.query(licenca_model).filter(licenca_model.escritorio_id == escritorio_id)
        if cliente_doc_restrito:
            q_cli = q_cli.filter(empresa_model.cnpj == cliente_doc_restrito)
            q_lic = q_lic.filter(licenca_model.doc_cliente == cliente_doc_restrito)
        clientes = q_cli.order_by(empresa_model.id.desc()).all()
        licencas = q_lic.all()
    finally:
        db.close()

    mapa_lic: Dict[str, Any] = {}
    for lic in licencas or []:
        d_lic = somente_digitos_fn(getattr(lic, "doc_cliente", ""))
        if d_lic:
            mapa_lic[d_lic] = lic

    if clientes:
        linhas_view: List[Dict[str, Any]] = []
        for cli in clientes:
            doc_c = somente_digitos_fn(getattr(cli, "cnpj", ""))
            lic_c = mapa_lic.get(doc_c)
            chk_c = verificar_passaporte_fn(
                session_factory=session_factory,
                licenca_model=licenca_model,
                fatura_model=fatura_model,
                doc_cliente=doc_c,
                somente_digitos_fn=somente_digitos_fn,
                formatar_doc_fn=formatar_doc_fn,
                dias_tolerancia=5,
                exigir_cadastro=False,
                escritorio_id=escritorio_id,
            ) or {}
            status_pass = "SEM PASSAPORTE"
            cod_pass = "--"
            plano_pass = "--"
            vl_pass = "--"
            if lic_c is not None:
                cod_pass = str(getattr(lic_c, "codigo_passaporte", "") or "") or "--"
                plano_pass = str(getattr(lic_c, "plano", "") or "") or "--"
                vl_pass = fmt_brl_fn(getattr(lic_c, "valor_mensalidade", 0.0))
                status_pass = "ATIVO" if chk_c.get("permitido_operar") else (str(getattr(lic_c, "status", "") or "") or "BLOQUEADO")

            linhas_view.append(
                {
                    "ID": getattr(cli, "id", ""),
                    "CNPJ / CPF": formatar_doc_fn(doc_c),
                    "Razão Social / Nome": str(getattr(cli, "razao_social", "") or ""),
                    "Regime": str(getattr(cli, "regime", "") or ""),
                    "Passaporte": cod_pass,
                    "Plano": plano_pass,
                    "Mensalidade": vl_pass,
                    "Status Licença": status_pass,
                    "Observação": str(getattr(cli, "observacao", "") or ""),
                }
            )
        st.dataframe(pd.DataFrame(linhas_view), use_container_width=True, hide_index=True)
    else:
        st.info("Nenhum cliente cadastrado ainda. Utilize o formulário abaixo para cadastrar o primeiro CNPJ/CPF.")

    st.markdown("##### Cadastrar / Atualizar Cliente e Emitir Passaporte de Uso")
    with st.form("form_cadastro_cliente_passaporte"):
        f1, f2, f3 = st.columns(3)
        doc_in = f1.text_input("CNPJ ou CPF do Cliente *", placeholder="00.000.000/0001-00 ou 000.000.000-00")
        razao_in = f2.text_input("Razão Social / Nome do Cliente *", placeholder="Ex.: Empresa Cliente Ltda")
        regime_in = f3.selectbox("Regime Tributário", ["Lucro Real", "Lucro Presumido", "Simples Nacional", "MEI", "Outro"])

        f4, f5, f6, f7 = st.columns(4)
        emitir_pass = f4.checkbox("Emitir / Atualizar Passaporte", value=True)
        cod_pass_in = f5.text_input("Código do Passaporte (opcional)", placeholder="Gerado automático se vazio")
        plano_in = f6.selectbox("Plano / Licença", ["MENSAL_PRO", "ESCRITORIO_MULTI", "BASICO", "ANUAL"])
        vl_mens_in = f7.number_input("Valor Mensalidade (R$)", min_value=0.0, step=10.0, value=199.0, format="%.2f")

        f8, f9, f10 = st.columns(3)
        dia_venc_in = f8.number_input("Dia Vencimento", min_value=1, max_value=28, value=10)
        status_pass_in = f9.selectbox("Status do Passaporte", ["ATIVA", "SUSPENSA", "BLOQUEADA", "INATIVA"])
        obs_in = f10.text_input("Observação / CNPJ Matriz", placeholder="Ex.: Vinculado à Matriz")

        senha_cli_in = st.text_input(
            "Senha inicial do Passaporte / Portal do Cliente (opcional)",
            type="password",
            help="Se preenchida, define a senha de acesso do passaporte/usuário inicial do cliente.",
        )

        if st.form_submit_button("Salvar Cliente e Passaporte", type="primary"):
            doc_limpo = somente_digitos_fn(doc_in)
            if len(doc_limpo) not in (11, 14):
                st.error("Informe um CNPJ (14 dígitos) ou CPF (11 dígitos) válido.")
            elif cliente_doc_restrito and doc_limpo != cliente_doc_restrito:
                st.error(f"Seu acesso está restrito ao documento {formatar_doc_fn(cliente_doc_restrito)}.")
            elif not razao_in.strip():
                st.error("Informe a Razão Social ou Nome do cliente.")
            else:
                tipo_p = "PJ" if len(doc_limpo) == 14 else "PF"
                cod_gerado_msg = ""
                db_s = session_factory()
                try:
                    emp_obj = (
                        db_s.query(empresa_model)
                        .filter(empresa_model.escritorio_id == escritorio_id, empresa_model.cnpj == doc_limpo)
                        .first()
                    )
                    if emp_obj:
                        emp_obj.razao_social = razao_in.strip()
                        emp_obj.regime = regime_in
                        emp_obj.observacao = obs_in.strip()
                    else:
                        emp_obj = empresa_model(
                            escritorio_id=escritorio_id,
                            usuario_id=usuario_id,
                            cnpj=doc_limpo,
                            razao_social=razao_in.strip(),
                            regime=regime_in,
                            observacao=obs_in.strip(),
                        )
                        db_s.add(emp_obj)

                    if emitir_pass:
                        lic_obj = (
                            db_s.query(licenca_model)
                            .filter(licenca_model.escritorio_id == escritorio_id, licenca_model.doc_cliente == doc_limpo)
                            .first()
                        )
                        cod_existente = str(getattr(lic_obj, "codigo_passaporte", "") or "").strip().upper() if lic_obj else ""
                        cod_final = (cod_pass_in or "").strip().upper() or cod_existente or _gerar_codigo_passaporte_padrao(doc_limpo, escritorio_id)
                        cod_gerado_msg = cod_final

                        if lic_obj:
                            lic_obj.codigo_passaporte = cod_final
                            lic_obj.tipo_pessoa = tipo_p
                            lic_obj.nome_cliente = razao_in.strip()
                            lic_obj.plano = plano_in
                            lic_obj.valor_mensalidade = float(vl_mens_in)
                            lic_obj.dia_vencimento = int(dia_venc_in)
                            lic_obj.status = status_pass_in
                            lic_obj.observacao = obs_in.strip()
                            if senha_cli_in.strip():
                                h_pwd = hash_fn(senha_cli_in.strip())
                                lic_obj.senha_passaporte_hash = h_pwd
                                lic_obj.senha_usuario_hash = h_pwd
                        else:
                            senha_base = senha_cli_in.strip() or f"PASS-{doc_limpo[-6:]}"
                            h_pwd = hash_fn(senha_base)
                            db_s.add(
                                licenca_model(
                                    escritorio_id=escritorio_id,
                                    usuario_id=usuario_id,
                                    codigo_passaporte=cod_final,
                                    doc_cliente=doc_limpo,
                                    tipo_pessoa=tipo_p,
                                    nome_cliente=razao_in.strip(),
                                    plano=plano_in,
                                    valor_mensalidade=float(vl_mens_in),
                                    dia_vencimento=int(dia_venc_in),
                                    status=status_pass_in,
                                    senha_passaporte_hash=h_pwd,
                                    senha_usuario_hash=h_pwd,
                                    precisa_trocar_senha=not bool(senha_cli_in.strip()),
                                    observacao=obs_in.strip(),
                                )
                            )

                    db_s.commit()
                finally:
                    db_s.close()

                if callable(registrar_log_fn):
                    try:
                        registrar_log_fn(
                            escritorio_id,
                            usuario_id,
                            usuario_nome,
                            "SALVAR_CLIENTE_PASSAPORTE",
                            f"Cliente {formatar_doc_fn(doc_limpo)} | Passaporte {cod_gerado_msg or '--'} | Status {status_pass_in}",
                            doc_cliente=doc_limpo,
                        )
                    except Exception:
                        pass

                msg_ok = f"Cliente {formatar_doc_fn(doc_limpo)} salvo com sucesso!"
                if cod_gerado_msg:
                    msg_ok += f" Passaporte: {cod_gerado_msg} ({status_pass_in})."
                st.success(msg_ok)
                st.rerun()
```[cite: 22]

---

### 2. `app.py` (completo)

```python
import html as _html
import hashlib
import importlib.util
import inspect
import io
import os
import re
from datetime import datetime, timezone
from decimal import Decimal
from typing import Any, Callable, Dict, List, Optional, Tuple

import pandas as pd
import streamlit as st
from sqlalchemy import (
    Boolean,
    Column,
    DateTime,
    Float,
    ForeignKey,
    Integer,
    String,
    Text,
    UniqueConstraint,
    create_engine,
)
from sqlalchemy.orm import declarative_base, defer, sessionmaker

from auditoria_interna_empresa import (
    construir_resumo_executivo_clientes,
    formatar_diff_permissoes,
    renderizar_painel_auditoria_por_empresa,
    usuario_tem_permissao_acao,
    verificar_duplicidade_sped_ou_1100,
)
try:
    from cadastro_clientes_passaporte_3_2_5 import (
        identificar_e_validar_xml_por_cadastro,
        renderizar_cadastro_clientes_e_passaporte,
    )
except ImportError:
    from cadastro_clientes_passaporte import (
        identificar_e_validar_xml_por_cadastro,
        renderizar_cadastro_clientes_e_passaporte,
    )
from escritorios import (
    criar_modelo_escritorio,
    garantir_estrutura_escritorios,
    inicializar_escritorio_padrao,
    obter_contexto_escritorio,
    renderizar_aba_escritorios_e_equipe,
    validar_escritorio_ativo,
)
from passaportes import (
    _garantir_colunas_passaporte,
    criar_modelos_passaporte,
    hash_credencial_passaporte,
    renderizar_aba_passaportes_mensalidades,
    renderizar_fluxo_acesso_cliente,
    renderizar_secao_troca_senha_cliente,
    verificar_passaporte_cliente,
)
from portal_cliente_melhorias import (
    obter_abas_visiveis_cliente,
    renderizar_resumo_rapido_cliente,
    renderizar_reset_senha_funcionario_gestor,
    resumir_diagnostico_xmls,
)
from usuarios_cliente import (
    _garantir_tabela_usuario_cliente,
    autenticar_usuario_vinculado,
    criar_modelo_usuario_cliente,
    obter_limite_usuarios_cnpj,
    renderizar_aba_usuarios_empresa,
    sincronizar_gestor_inicial_cnpj,
)

try:
    from auditoria_ibs_cbs_48h_2 import (
        TABELA_CLASS_TRIB_PADRAO,
        ZERO,
        auditar_lote_ou_escritorio,
        avaliar_classificacao_item_ibs_cbs,
        consultar_classificacao_ibs_cbs,
        cruzar_e_agrupar_xml_sped,
        excluir_lote_escritorio,
        explicar_diferencas_documento,
        extrair_xmls_upload,
        fmt_brl,
        formatar_cnpj_cpf,
        gerar_cobranca_cliente,
        limpar_dados_escritorio,
        parsear_sped_efd_contribuicoes,
        parsear_xml_nfe,
        persistir_lote_e_documentos,
        q2,
        somente_digitos,
        to_decimal,
    )
except ImportError:
    from auditoria_ibs_cbs_48h import (  # type: ignore[no-redef]
        ZERO,
        auditar_lote_ou_escritorio,
        cruzar_e_agrupar_xml_sped,
        excluir_lote_escritorio,
        explicar_diferencas_documento,
        extrair_xmls_upload,
        fmt_brl,
        formatar_cnpj_cpf,
        gerar_cobranca_cliente,
        limpar_dados_escritorio,
        parsear_sped_efd_contribuicoes,
        parsear_xml_nfe,
        persistir_lote_e_documentos,
        q2,
        somente_digitos,
        to_decimal,
    )
    TABELA_CLASS_TRIB_PADRAO = []  # type: ignore[no-redef]

    def consultar_classificacao_ibs_cbs(*args: Any, **kwargs: Any) -> Optional[Dict[str, Any]]:  # type: ignore[no-redef]
        return None

    def avaliar_classificacao_item_ibs_cbs(*args: Any, **kwargs: Any) -> Dict[str, Any]:  # type: ignore[no-redef]
        return {"status_class": "NAO_INFORMADO", "valida": True, "classificacao": None, "motivo": ""}

try:
    from ibs_cbs_monitor_48h_2 import (
        renderizar_painel_ibscbs_48h,
        sincronizacao_automatica_48h_silenciosa,
    )
except ImportError:
    from ibs_cbs_monitor_48h import (  # type: ignore[no-redef]
        renderizar_painel_ibscbs_48h,
        sincronizacao_automatica_48h_silenciosa,
    )

try:
    from openpyxl import Workbook  # noqa: F401
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

st.set_page_config(
    page_title="GADFISCAL — Auditoria Fiscal IBS / CBS / PIS / COFINS",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


CSS_GADFISCAL = """
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        background-color: #f8fafc;
    }

    .main .block-container {
        padding-top: 1.0rem;
        padding-bottom: 2.5rem;
        max-width: 1520px;
    }

    .gadfiscal-banner {
        background: linear-gradient(120deg, #061326 0%, #0b2545 55%, #0c4a6e 100%);
        color: #f8fafc;
        padding: 1.25rem 1.65rem;
        border-radius: 14px;
        box-shadow: 0 10px 24px -6px rgba(6, 19, 38, 0.28);
        border: 1px solid rgba(255, 255, 255, 0.08);
    }
    .gadfiscal-pills-row {
        display: flex;
        flex-wrap: wrap;
        gap: 0.5rem;
        margin-bottom: 0.75rem;
    }
    .gadfiscal-pill-dark {
        background: rgba(255, 255, 255, 0.10);
        border: 1px solid rgba(255, 255, 255, 0.16);
        color: #e2e8f0;
        padding: 0.22rem 0.65rem;
        border-radius: 6px;
        font-size: 0.70rem;
        font-weight: 700;
        letter-spacing: 0.03em;
        text-transform: uppercase;
    }
    .gadfiscal-pill-amber {
        background: #b45309;
        border: 1px solid #d97706;
        color: #ffffff;
        padding: 0.22rem 0.65rem;
        border-radius: 6px;
        font-size: 0.70rem;
        font-weight: 800;
        letter-spacing: 0.03em;
        text-transform: uppercase;
    }
    .gadfiscal-title {
        font-size: 1.75rem;
        font-weight: 800;
        letter-spacing: -0.02em;
        margin: 0 0 0.35rem 0;
        color: #ffffff;
        line-height: 1.15;
    }
    .gadfiscal-meta {
        font-size: 0.84rem;
        color: #cbd5e1;
        margin: 0;
    }
    .gadfiscal-meta strong {
        color: #ffffff;
        font-weight: 700;
    }

    div.stButton > button[kind="primary"] {
        background-color: #0d7a63;
        border-color: #0d7a63;
        color: #ffffff;
        font-weight: 700;
        border-radius: 8px;
    }
    div.stButton > button[kind="primary"]:hover {
        background-color: #095e4c;
        border-color: #095e4c;
        color: #ffffff;
    }

    .kpi-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-top-width: 3.5px;
        border-radius: 10px;
        padding: 0.85rem 1.05rem;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
        height: 100%;
    }
    .kpi-top-blue { border-top-color: #0284c7; }
    .kpi-top-purple { border-top-color: #7c3aed; }
    .kpi-top-green { border-top-color: #16a34a; }
    .kpi-top-amber { border-top-color: #d97706; }
    .kpi-top-red { border-top-color: #dc2626; background: #fffafb; }

    .kpi-label {
        font-size: 0.78rem;
        font-weight: 600;
        color: #475569;
        margin-bottom: 0.35rem;
    }
    .kpi-value-blue { font-size: 1.40rem; font-weight: 800; color: #0284c7; line-height: 1.2; }
    .kpi-value-purple { font-size: 1.40rem; font-weight: 800; color: #6d28d9; line-height: 1.2; }
    .kpi-value-green { font-size: 1.40rem; font-weight: 800; color: #15803d; line-height: 1.2; }
    .kpi-value-amber { font-size: 1.40rem; font-weight: 800; color: #b45309; line-height: 1.2; }
    .kpi-value-red { font-size: 1.40rem; font-weight: 800; color: #dc2626; line-height: 1.2; }

    .section-card {
        background: #ffffff;
        border: 1px solid #e2e8f0;
        border-radius: 12px;
        padding: 1.1rem 1.25rem;
        margin-bottom: 1rem;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
    }
    .section-title {
        font-size: 1.08rem;
        font-weight: 800;
        color: #0f172a;
        margin: 0 0 0.65rem 0;
    }

    .resumo-grid-card-ok {
        background: #f0fdf4;
        border: 1.5px solid #86efac;
        border-radius: 10px;
        padding: 0.85rem 1.0rem;
        height: 100%;
    }
    .resumo-grid-title-ok {
        font-size: 0.82rem;
        font-weight: 800;
        color: #166534;
        margin-bottom: 0.45rem;
    }
    .resumo-grid-ok-txt {
        font-size: 0.82rem;
        font-weight: 500;
        color: #15803d;
    }
    .explicacao-box {
        background: #f8fafc;
        border: 1px solid #e2e8f0;
        border-left: 4px solid #0284c7;
        border-radius: 8px;
        padding: 0.8rem 1.0rem;
        margin-top: 0.5rem;
        margin-bottom: 0.75rem;
    }
    .explicacao-item {
        font-size: 0.80rem;
        line-height: 1.45;
        color: #1e293b;
        margin-bottom: 0.55rem;
        padding-bottom: 0.45rem;
        border-bottom: 1px dashed #e2e8f0;
    }
    .explicacao-item:last-child {
        margin-bottom: 0;
        padding-bottom: 0;
        border-bottom: none;
    }
    .badge-tipo {
        display: inline-block;
        padding: 0.12rem 0.48rem;
        border-radius: 5px;
        font-size: 0.70rem;
        font-weight: 700;
        margin-left: 0.35rem;
        text-transform: uppercase;
    }
    .badge-arred {
        background: #fef3c7;
        color: #92400e;
        border: 1px solid #fcd34d;
    }
    .badge-sem-destaque {
        background: #fee2e2;
        color: #991b1b;
        border: 1px solid #fca5a5;
    }
    .badge-material {
        background: #e0e7ff;
        color: #3730a3;
        border: 1px solid #a5b4fc;
    }
</style>
"""
st.markdown(CSS_GADFISCAL, unsafe_allow_html=True)


def _utcnow() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _obter_config(chave: str, padrao: str = "") -> str:
    try:
        if chave in st.secrets and st.secrets[chave] is not None:
            val = str(st.secrets[chave]).strip()
            if val:
                return val
    except Exception:
        pass
    env_val = os.getenv(chave, "").strip()
    return env_val if env_val else padrao


def _resolver_database_url() -> str:
    try:
        if "connections" in st.secrets and "postgres" in st.secrets["connections"]:
            secret_url = str(st.secrets["connections"]["postgres"].get("url", "")).strip()
            if secret_url:
                return secret_url
        if "DATABASE_URL" in st.secrets and st.secrets["DATABASE_URL"] is not None:
            secret_url = str(st.secrets["DATABASE_URL"]).strip()
            if secret_url:
                return secret_url
    except Exception:
        pass

    env_url = os.getenv("DATABASE_URL", "").strip()
    if env_url:
        return env_url

    raise RuntimeError(
        "DATABASE_URL não configurada. Defina uma URL PostgreSQL válida nos Secrets do Streamlit Cloud "
        "ou nas variáveis de ambiente. O fallback para SQLite está desativado."
    )


def _normalizar_db_url(url: str) -> str:
    raw = (url or "").strip()
    if not raw:
        raise RuntimeError("DATABASE_URL vazia. Informe uma URL PostgreSQL válida.")

    if raw.startswith("postgres://"):
        base_pg = "postgresql://" + raw[len("postgres://") :]
    elif raw.startswith("postgresql://") or raw.startswith("postgresql+"):
        base_pg = raw
    else:
        raise RuntimeError(
            "Fallback para SQLite desativado. A DATABASE_URL precisa utilizar o esquema postgresql:// ou postgres://."
        )

    if "+psycopg2" in base_pg:
        base_pg = base_pg.replace("postgresql+psycopg2://", "postgresql://", 1)
    elif "+psycopg" in base_pg:
        base_pg = base_pg.replace("postgresql+psycopg://", "postgresql://", 1)

    if importlib.util.find_spec("psycopg") is not None:
        return base_pg.replace("postgresql://", "postgresql+psycopg://", 1)
    if importlib.util.find_spec("psycopg2") is not None:
        return base_pg.replace("postgresql://", "postgresql+psycopg2://", 1)

    raise RuntimeError(
        "Driver do PostgreSQL (psycopg ou psycopg2) não encontrado no ambiente. "
        "Verifique o requirements.txt e faça o redeploy da aplicação."
    )


def _criar_engine_e_session() -> Tuple[Optional[Any], Optional[Any], str]:
    try:
        raw_url = _resolver_database_url()
        norm_url = _normalizar_db_url(raw_url)
        eng = create_engine(
            norm_url,
            pool_pre_ping=True,
            pool_recycle=300,
            future=True,
        )
