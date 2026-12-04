import html as _html
import random
import re
import string
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any, Dict

import pandas as pd
import streamlit as st
from sqlalchemy import (
    Column,
    DateTime,
    Float,
    ForeignKey,
    Integer,
    String,
    Text,
    UniqueConstraint,
)


def _utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _to_dec(val: Any, default: Decimal = Decimal("0")) -> Decimal:
    if val is None:
        return default
    if isinstance(val, Decimal):
        return val if val.is_finite() else default
    if isinstance(val, (int, float)):
        try:
            d = Decimal(str(val))
            return d if d.is_finite() else default
        except InvalidOperation:
            return default
    s = str(val).strip()
    if not s:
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
    except InvalidOperation:
        return default


def _q2(val: Any) -> Decimal:
    d = val if isinstance(val, Decimal) else _to_dec(val, Decimal("0.00"))
    if not d.is_finite():
        return Decimal("0.00")
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _fmt_brl(val: Any) -> str:
    d = _q2(_to_dec(val, Decimal("0.00")))
    sinal = "-" if d < 0 else ""
    abs_d = abs(d)
    inteiro, frac = f"{abs_d:.2f}".split(".")
    inteiro_fmt = re.sub(r"\B(?=(\d{3})+(?!\d))", ".", inteiro)
    return f"{sinal}R$ {inteiro_fmt},{frac}"


def _so_digitos(s: Any) -> str:
    return re.sub(r"\D", "", str(s or ""))


def _fmt_doc(doc: Any) -> str:
    d = _so_digitos(doc)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return str(doc or "").strip()


def criar_modelos_passaporte(base_declarative: Any):
    """Cria as tabelas de passaporte e mensalidades por cliente (CNPJ/CPF)."""

    class LicencaPassaporte(base_declarative):
        __tablename__ = "licencas_passaporte"

        id = Column(Integer, primary_key=True, index=True)
        usuario_id = Column(Integer, nullable=False, index=True)
        codigo_passaporte = Column(String(64), unique=True, nullable=False, index=True)
        doc_cliente = Column(String(20), nullable=False, index=True)  # CNPJ (14) ou CPF (11)
        tipo_pessoa = Column(String(10), default="PJ")  # PJ | PF
        nome_cliente = Column(String(220), nullable=False)
        plano = Column(String(60), default="MENSAL_PRO")
        valor_mensalidade = Column(Float, default=0.0)
        dia_vencimento = Column(Integer, default=10)
        data_validade = Column(DateTime, nullable=True)
        status = Column(String(30), default="ATIVA", index=True)  # ATIVA | BLOQUEADA | EXPIRADA
        observacao = Column(Text, default="")
        criado_em = Column(DateTime, default=_utc_now)

    class MensalidadeFatura(base_declarative):
        __tablename__ = "mensalidades_faturas"
        __table_args__ = (
            UniqueConstraint("passaporte_id", "competencia", name="uq_fatura_passaporte_comp"),
        )

        id = Column(Integer, primary_key=True, index=True)
        passaporte_id = Column(Integer, ForeignKey("licencas_passaporte.id"), nullable=False, index=True)
        doc_cliente = Column(String(20), nullable=False, index=True)
        competencia = Column(String(7), nullable=False, index=True)  # Ex.: "2026-12"
        valor = Column(Float, default=0.0)
        data_vencimento = Column(DateTime, nullable=True)
        data_pagamento = Column(DateTime, nullable=True)
        status = Column(String(30), default="EM_ABERTO", index=True)  # PAGO | EM_ABERTO | ATRASADO | ISENTO
        observacao = Column(Text, default="")
        criado_em = Column(DateTime, default=_utc_now)

    return LicencaPassaporte, MensalidadeFatura


def gerar_codigo_passaporte(doc_limpo: str) -> str:
    sufixo = "".join(random.choices(string.ascii_uppercase + string.digits, k=4))
    base_doc = doc_limpo[-6:] if len(doc_limpo) >= 6 else (doc_limpo or "000000")
    return f"GADF-{base_doc}-{sufixo}"


def montar_vencimento_competencia(competencia: str, dia_venc: int) -> datetime:
    m = re.match(r"^(\d{4})-(\d{2})$", (competencia or "").strip())
    if not m:
        return _utc_now() + timedelta(days=10)
    ano = int(m.group(1))
    mes = int(m.group(2))
    dia_seguro = max(1, min(28, int(dia_venc or 10)))
    return datetime(ano, mes, dia_seguro, 23, 59, 59)


def verificar_passaporte_cliente(
    session_factory: Any,
    licenca_model: Any,
    fatura_model: Any,
    doc_cliente: str,
    somente_digitos_fn: Any = _so_digitos,
    formatar_doc_fn: Any = _fmt_doc,
    dias_tolerancia: int = 5,
    exigir_cadastro: bool = False,
) -> Dict[str, Any]:
    """
    Valida o passaporte e as mensalidades vinculadas a um CNPJ (14 dígitos) ou CPF (11 dígitos).
    """
    doc_limpo = somente_digitos_fn(doc_cliente)
    if not doc_limpo:
        return {
            "doc_cliente": "",
            "tem_passaporte": False,
            "permitido_operar": not exigir_cadastro,
            "situacao": "SEM_DOC",
            "motivo": "Documento (CNPJ/CPF) não informado.",
            "passaporte": None,
            "faturas_abertas": 0,
        }

    db = session_factory()
    try:
        passaporte = (
            db.query(licenca_model)
            .filter(licenca_model.doc_cliente == doc_limpo)
            .order_by(licenca_model.id.desc())
            .first()
        )
        if not passaporte:
            return {
                "doc_cliente": doc_limpo,
                "tem_passaporte": False,
                "permitido_operar": not exigir_cadastro,
                "situacao": "SEM_PASSAPORTE",
                "motivo": (
                    f"Cliente {formatar_doc_fn(doc_limpo)} sem passaporte cadastrado."
                    if exigir_cadastro
                    else f"Cliente {formatar_doc_fn(doc_limpo)} sem passaporte restritivo (liberado)."
                ),
                "passaporte": None,
                "faturas_abertas": 0,
            }

        agora = _utc_now()
        st_pass = (passaporte.status or "").upper()
        if st_pass == "BLOQUEADA":
            return {
                "doc_cliente": doc_limpo,
                "tem_passaporte": True,
                "permitido_operar": False,
                "situacao": "BLOQUEADA",
                "motivo": f"Passaporte {passaporte.codigo_passaporte} ({formatar_doc_fn(doc_limpo)}) está BLOQUEADO.",
                "passaporte": passaporte,
                "faturas_abertas": 0,
            }

        if passaporte.data_validade and agora > passaporte.data_validade:
            return {
                "doc_cliente": doc_limpo,
                "tem_passaporte": True,
                "permitido_operar": False,
                "situacao": "EXPIRADA",
                "motivo": (
                    f"Passaporte {passaporte.codigo_passaporte} ({formatar_doc_fn(doc_limpo)}) "
                    f"expirado em {passaporte.data_validade.strftime('%d/%m/%Y')}."
                ),
                "passaporte": passaporte,
                "faturas_abertas": 0,
            }

        faturas = (
            db.query(fatura_model)
            .filter(fatura_model.passaporte_id == passaporte.id)
            .all()
        )
        abertas = 0
        vencidas_alem_tol = 0
        for f in faturas:
            st_f = (f.status or "").upper()
            if st_f not in ("PAGO", "ISENTO"):
                abertas += 1
                if f.data_vencimento and (agora - f.data_vencimento).days > dias_tolerancia:
                    vencidas_alem_tol += 1

        if vencidas_alem_tol > 0:
            return {
                "doc_cliente": doc_limpo,
                "tem_passaporte": True,
                "permitido_operar": False,
                "situacao": "INADIMPLENTE",
                "motivo": (
                    f"Cliente {passaporte.nome_cliente} ({formatar_doc_fn(doc_limpo)}) — "
                    f"Passaporte {passaporte.codigo_passaporte} com {vencidas_alem_tol} mensalidade(s) "
                    f"vencida(s) há mais de {dias_tolerancia} dia(s)."
                ),
                "passaporte": passaporte,
                "faturas_abertas": abertas,
            }

        return {
            "doc_cliente": doc_limpo,
            "tem_passaporte": True,
            "permitido_operar": True,
            "situacao": "REGULAR",
            "motivo": (
                f"Passaporte {passaporte.codigo_passaporte} ({formatar_doc_fn(doc_limpo)}) REGULAR "
                f"({abertas} mensalidade(s) no prazo)."
            ),
            "passaporte": passaporte,
            "faturas_abertas": abertas,
        }
    finally:
        db.close()


def renderizar_aba_passaportes_mensalidades(
    session_factory: Any,
    licenca_model: Any,
    fatura_model: Any,
    usuario_id: int,
    somente_digitos_fn: Any = _so_digitos,
    formatar_doc_fn: Any = _fmt_doc,
    fmt_brl_fn: Any = _fmt_brl,
) -> None:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">🎟️ Passaportes e Mensalidades por Cliente (CNPJ / CPF)</div>', unsafe_allow_html=True)

    db = session_factory()
    try:
        passaportes = db.query(licenca_model).order_by(licenca_model.id.desc()).all()
        faturas = db.query(fatura_model).order_by(fatura_model.competencia.desc(), fatura_model.id.desc()).all()
    finally:
        db.close()

    zero = Decimal("0.00")
    total_pass = len(passaportes)
    ativos_pass = sum(1 for p in passaportes if (p.status or "").upper() == "ATIVA")
    receita_mensal_prev = _q2(
        sum(_to_dec(p.valor_mensalidade, zero) for p in passaportes if (p.status or "").upper() == "ATIVA")
    )
    faturas_aberto_vl = _q2(
        sum(_to_dec(f.valor, zero) for f in faturas if (f.status or "").upper() not in ("PAGO", "ISENTO"))
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Passaportes Cadastrados", total_pass)
    m2.metric("Passaportes Ativos", ativos_pass)
    m3.metric("Mensalidade Mensal (Ativos)", fmt_brl_fn(receita_mensal_prev))
    m4.metric("Faturas em Aberto", fmt_brl_fn(faturas_aberto_vl))

    st.divider()
    st.markdown("#### 1. Cadastrar Novo Passaporte (CNPJ ou CPF)")
    with st.form("form_novo_passaporte_cli"):
        p1, p2, p3, p4 = st.columns(4)
        doc_cli_in = p1.text_input("CNPJ (14 dígitos) ou CPF (11 dígitos)", placeholder="00.000.000/0001-00")
        nome_cli_in = p2.text_input("Nome / Razão Social do Cliente", placeholder="Escritório Contábil / Empresa")
        plano_cli_in = p3.selectbox("Plano", ["MENSAL_PRO", "ESCRITORIO_MULTI", "EMPRESA_UNICA", "ANUAL"])
        vl_mens_in = p4.number_input("Valor da Mensalidade (R$)", min_value=0.0, step=25.0, format="%.2f")

        p5, p6, p7 = st.columns(3)
        dia_venc_in = p5.number_input("Dia do Vencimento", min_value=1, max_value=28, value=10)
        cod_custom_in = p6.text_input("Código do Passaporte (opcional — gera automático)", value="")
        obs_cli_in = p7.text_input("Observação / Contato", value="")

        if st.form_submit_button("Criar Passaporte", type="primary"):
            doc_limpo = somente_digitos_fn(doc_cli_in)
            if len(doc_limpo) not in (11, 14):
                st.warning("Informe um CNPJ válido (14 dígitos) ou CPF válido (11 dígitos).")
            elif not nome_cli_in.strip():
                st.warning("Informe o Nome / Razão Social do cliente.")
            else:
                codigo_final = (cod_custom_in or "").strip().upper() or gerar_codigo_passaporte(doc_limpo)
                db_p = session_factory()
                try:
                    existente_doc = db_p.query(licenca_model).filter(licenca_model.doc_cliente == doc_limpo).first()
                    if existente_doc:
                        st.error(
                            f"Já existe passaporte ({existente_doc.codigo_passaporte}) "
                            f"para o documento {formatar_doc_fn(doc_limpo)}."
                        )
                    else:
                        novo_p = licenca_model(
                            usuario_id=usuario_id,
                            codigo_passaporte=codigo_final,
                            doc_cliente=doc_limpo,
                            tipo_pessoa="PJ" if len(doc_limpo) == 14 else "PF",
                            nome_cliente=nome_cli_in.strip(),
                            plano=plano_cli_in,
                            valor_mensalidade=float(vl_mens_in),
                            dia_vencimento=int(dia_venc_in),
                            status="ATIVA",
                            observacao=obs_cli_in.strip(),
                        )
                        db_p.add(novo_p)
                        db_p.commit()
                        st.success(f"Passaporte **{codigo_final}** criado para {formatar_doc_fn(doc_limpo)}.")
                        st.rerun()
                finally:
                    db_p.close()

    st.divider()
    st.markdown("#### 2. Passaportes Cadastrados, Status e Geração de Mensalidades")
    if passaportes:
        df_pass = pd.DataFrame(
            [
                {
                    "ID": p.id,
                    "Passaporte": p.codigo_passaporte,
                    "CNPJ / CPF": formatar_doc_fn(p.doc_cliente),
                    "Tipo": p.tipo_pessoa,
                    "Cliente": p.nome_cliente,
                    "Plano": p.plano,
                    "Mensalidade": float(_q2(_to_dec(p.valor_mensalidade, zero))),
                    "Dia Venc.": p.dia_vencimento,
                    "Status": p.status,
                    "Obs.": p.observacao,
                }
                for p in passaportes
            ]
        )
        st.dataframe(df_pass, use_container_width=True, hide_index=True)

        mapa_pass = {
            f"{p.codigo_passaporte} — {p.nome_cliente} ({formatar_doc_fn(p.doc_cliente)}) [{p.status}]": p
            for p in passaportes
        }
        sel_pass_lbl = st.selectbox("Selecionar Passaporte", list(mapa_pass.keys()), key="sel_pass_admin")
        pass_sel = mapa_pass[sel_pass_lbl]

        a1, a2 = st.columns([1, 2])
        with a1:
            if st.button("Alternar ATIVA / BLOQUEADA", use_container_width=True):
                db_a = session_factory()
                try:
                    obj_p = db_a.query(licenca_model).filter(licenca_model.id == pass_sel.id).first()
                    if obj_p:
                        obj_p.status = "BLOQUEADA" if (obj_p.status or "").upper() == "ATIVA" else "ATIVA"
                        db_a.commit()
                finally:
                    db_a.close()
                st.rerun()

        with a2:
            with st.form("form_gerar_fatura_cli"):
                f_c1, f_c2 = st.columns(2)
                comp_fat_in = f_c1.text_input("Competência Fatura (AAAA-MM)", value="2026-12")
                vl_fat_in = f_c2.number_input(
                    "Valor (R$)",
                    min_value=0.0,
                    value=float(pass_sel.valor_mensalidade or 0.0),
                    step=10.0,
                    format="%.2f",
                )
                if st.form_submit_button("Gerar Mensalidade", type="primary", use_container_width=True):
                    comp_limpa = comp_fat_in.strip()
                    if re.match(r"^\d{4}-\d{2}$", comp_limpa):
                        db_f = session_factory()
                        try:
                            existe_f = (
                                db_f.query(fatura_model)
                                .filter(
                                    fatura_model.passaporte_id == pass_sel.id,
                                    fatura_model.competencia == comp_limpa,
                                )
                                .first()
                            )
                            if existe_f:
                                st.warning(f"Já existe mensalidade da competência {comp_limpa} para este passaporte.")
                            else:
                                db_f.add(
                                    fatura_model(
                                        passaporte_id=pass_sel.id,
                                        doc_cliente=pass_sel.doc_cliente,
                                        competencia=comp_limpa,
                                        valor=float(vl_fat_in),
                                        data_vencimento=montar_vencimento_competencia(comp_limpa, pass_sel.dia_vencimento or 10),
                                        status="EM_ABERTO",
                                    )
                                )
                                db_f.commit()
                                st.success(f"Mensalidade {comp_limpa} gerada.")
                                st.rerun()
                        finally:
                            db_f.close()
                    else:
                        st.warning("Use o formato AAAA-MM (ex.: 2026-12).")

        with st.expander("⚡ Gerar Mensalidades em Lote para Todos os Passaportes Ativos", expanded=False):
            with st.form("form_lote_faturas"):
                comp_lote = st.text_input("Competência em Lote (AAAA-MM)", value="2026-12")
                if st.form_submit_button("Gerar Mensalidades da Competência"):
                    c_lote = comp_lote.strip()
                    if re.match(r"^\d{4}-\d{2}$", c_lote):
                        db_l = session_factory()
                        try:
                            ativos_l = db_l.query(licenca_model).filter(licenca_model.status == "ATIVA").all()
                            criadas = 0
                            for pa in ativos_l:
                                ja = (
                                    db_l.query(fatura_model)
                                    .filter(fatura_model.passaporte_id == pa.id, fatura_model.competencia == c_lote)
                                    .first()
                                )
                                if not ja:
                                    db_l.add(
                                        fatura_model(
                                            passaporte_id=pa.id,
                                            doc_cliente=pa.doc_cliente,
                                            competencia=c_lote,
                                            valor=float(pa.valor_mensalidade or 0.0),
                                            data_vencimento=montar_vencimento_competencia(c_lote, pa.dia_vencimento or 10),
                                            status="EM_ABERTO",
                                        )
                                    )
                                    criadas += 1
                            db_l.commit()
                            st.success(f"{criadas} mensalidade(s) gerada(s) para a competência {c_lote}.")
                            st.rerun()
                        finally:
                            db_l.close()
                    else:
                        st.warning("Informe a competência no formato AAAA-MM.")

    st.divider()
    st.markdown("#### 3. Mensalidades / Faturas e Baixa de Pagamento")
    if faturas:
        mapa_pass_nome = {p.id: f"{p.codigo_passaporte} — {p.nome_cliente}" for p in passaportes}
        df_fat = pd.DataFrame(
            [
                {
                    "ID": f.id,
                    "Passaporte / Cliente": mapa_pass_nome.get(f.passaporte_id, f"ID #{f.passaporte_id}"),
                    "CNPJ / CPF": formatar_doc_fn(f.doc_cliente),
                    "Competência": f.competencia,
                    "Valor": float(_q2(_to_dec(f.valor, zero))),
                    "Vencimento": f.data_vencimento.strftime("%d/%m/%Y") if f.data_vencimento else "",
                    "Pagamento": f.data_pagamento.strftime("%d/%m/%Y") if f.data_pagamento else "",
                    "Status": f.status,
                }
                for f in faturas
            ]
        )
        st.dataframe(df_fat, use_container_width=True, hide_index=True)

        faturas_abertas_list = [f for f in faturas if (f.status or "").upper() != "PAGO"]
        if faturas_abertas_list:
            mapa_fat = {
                f"Fatura #{f.id} | {formatar_doc_fn(f.doc_cliente)} | Comp. {f.competencia} | {fmt_brl_fn(f.valor)} [{f.status}]": f.id
                for f in faturas_abertas_list
            }
            fat_sel_lbl = st.selectbox("Selecionar Mensalidade para Baixar", list(mapa_fat.keys()), key="sel_fat_baixa")
            if st.button("✅ Registrar Pagamento (Dar Baixa)", type="primary"):
                db_b = session_factory()
                try:
                    fat_obj = db_b.query(fatura_model).filter(fatura_model.id == mapa_fat[fat_sel_lbl]).first()
                    if fat_obj:
                        fat_obj.status = "PAGO"
                        fat_obj.data_pagamento = _utc_now()
                        db_b.commit()
                finally:
                    db_b.close()
                st.success("Mensalidade marcada como PAGA.")
                st.rerun()
    else:
        st.info("Nenhuma mensalidade gerada ainda.")

    st.markdown("</div>", unsafe_allow_html=True)
