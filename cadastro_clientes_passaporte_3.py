from datetime import datetime, timezone
import hashlib
from typing import Any, Callable, Dict, List, Optional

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
    exigir_cadastro_cliente: bool = False,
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
                f"na carteira de clientes."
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

    if check_pass.get("tem_passaporte") and not check_pass.get("permitido_operar", False):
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
        "motivo": str(check_pass.get("motivo") or "OK"),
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
    Tela para cadastrar clientes (CNPJ/CPF) e emitir/gerenciar
    a licença de uso (passaporte) de cada cliente.
    """
    hash_fn = hash_credencial_fn or _fallback_hash_credencial
    registrar_log_fn = kwargs.get("registrar_log_fn")
    usuario_nome = str(kwargs.get("usuario_nome") or "")
    cliente_doc_restrito = somente_digitos_fn(kwargs.get("cliente_doc_restrito"))

    st.markdown("#### Cadastro de Clientes (CNPJ / CPF) e Licença de Uso (Passaporte)")
    st.caption(
        "Cadastre os clientes informando o CNPJ/CPF, dados da empresa e o Passaporte de uso. "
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
                if chk_c.get("permitido_operar"):
                    status_pass = "ATIVO"
                else:
                    status_raw = str(getattr(lic_c, "status", "") or "").strip().upper()
                    status_pass = status_raw if status_raw in ("BLOQUEADA", "SUSPENSA", "INATIVA") else "PENDENTE / BLOQUEADO"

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
        obs_in = f10.text_input("Observação / Referência", placeholder="Ex.: Cliente ativo")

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
                        cod_final = (
                            (cod_pass_in or "").strip().upper()
                            or cod_existente
                            or _gerar_codigo_passaporte_padrao(doc_limpo, escritorio_id)
                        )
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
```[cite: 24, 25]

---

### Trecho ajustado no `app.py` (importação e validação de XML por cadastro/passaporte)

```python
try:
    from cadastro_clientes_passaporte_3_2_5 import (
        identificar_e_validar_xml_por_cadastro,
        renderizar_cadastro_clientes_e_passaporte,
    )
except ImportError:
    try:
        from cadastro_clientes_passaporte_3 import (  # type: ignore[no-redef]
            identificar_e_validar_xml_por_cadastro,
            renderizar_cadastro_clientes_e_passaporte,
        )
    except ImportError:
        from cadastro_clientes_passaporte import (  # type: ignore[no-redef]
            identificar_e_validar_xml_por_cadastro,
            renderizar_cadastro_clientes_e_passaporte,
        )
