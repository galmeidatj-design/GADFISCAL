from __future__ import annotations

from datetime import date
import streamlit as st

from regras_vigencia import (
    classificar_status_conciliacao,
    obter_parametros_competencia,
)

ROTULOS_STATUS = {
    "ajustado": ("Ajustado", "success"),
    "aceito_tacito_risco": ("Risco de aceite tácito", "error"),
    "aguardando_rad_pcont": ("Aguardando RAD / PCONT", "warning"),
    "divergencia_aberta": ("Divergência aberta", "warning"),
    "pendente_manifestacao": ("Pendente de manifestação", "info"),
}


def renderizar_faixa_apuracao_assistida(
    *,
    data_competencia: date,
    escritorio_id: str,
    documento_cliente: str,
    passaporte_codigo: str,
    tem_divergencia_xml_fisco: bool,
    rad_pcont_confirmado: bool,
    ajuste_enviado: bool,
    dias_para_vencimento: int | None,
) -> None:
    params = obter_parametros_competencia(data_competencia)
    status = classificar_status_conciliacao(
        tem_divergencia_xml_fisco=tem_divergencia_xml_fisco,
        rad_pcont_confirmado=rad_pcont_confirmado,
        ajuste_enviado=ajuste_enviado,
        dias_para_vencimento=dias_para_vencimento,
    )
    rotulo, severidade = ROTULOS_STATUS[status]

    st.caption(
        f"Competência {params.competencia} · Fase: {params.fase} · "
        f"Escopo: {escritorio_id} / {documento_cliente} / {passaporte_codigo}"
    )

    msg = f"Status da conciliação: **{rotulo}**"
    if dias_para_vencimento is not None:
        msg += f" · Prazo restante: {dias_para_vencimento} dia(s)"
    if params.exige_validacao_rad_pcont and not rad_pcont_confirmado:
        msg += " · Conferir recolhimento RAD/PCONT antes de sustentar crédito."

    getattr(st, severidade)(msg)
