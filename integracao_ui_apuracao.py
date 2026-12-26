from __future__ import annotations

from dataclasses import dataclass
from typing import Literal
import streamlit as st

from regras_vigencia import obter_parametros_competencia

StatusAceiteTacito = Literal[
    "SEM_PENDENCIA",
    "AGUARDANDO_MANIFESTACAO",
    "RISCO_ACEITE_TACITO",
    "ACEITE_TACITO_IMinente",
    "CONCILIADO_COM_AJUSTE",
]


@dataclass
class EstadoApuracaoAssistida:
    competencia: str
    modalidade_recolhimento: Literal["PCONT", "RAD", "PENDENTE"]
    status_aceite_tacito: str
    risco_credito_rad: bool
    mensagem_alerta: str


def avaliar_estado_apuracao(
    *,
    data_competencia: object,
    tem_divergencia_xml_fisco: bool,
    rad_pcont_confirmado: bool,
    ajuste_enviado: bool,
    dias_para_vencimento: int,
) -> EstadoApuracaoAssistida:
    params = obter_parametros_competencia(data_competencia)
    modalidade: Literal["PCONT", "RAD", "PENDENTE"] = "RAD" if (params.exige_rad_credito and rad_pcont_confirmado) else (
        "PCONT" if rad_pcont_confirmado else "PENDENTE"
    )
    risco_credito_rad = bool(params.exige_rad_credito and not rad_pcont_confirmado)

    if ajuste_enviado and not tem_divergencia_xml_fisco:
        status = "CONCILIADO_COM_AJUSTE"
        msg = "Ajuste enviado e conciliação XML × Fisco sem pendências."
    elif not tem_divergencia_xml_fisco and not risco_credito_rad:
        status = "SEM_PENDENCIA"
        msg = "Sem divergências pendentes na pré-apuração."
    elif dias_para_vencimento <= 2:
        status = "ACEITE_TACITO_IMinente"
        msg = f"Prazo crítico ({dias_para_vencimento}d): ausência de manifestação gera constituição automática."
    elif dias_para_vencimento <= 5:
        status = "RISCO_ACEITE_TACITO"
        msg = f"Atenção ao aceite tácito em {dias_para_vencimento} dia(s); revise ajustes e RAD/PCONT."
    else:
        status = "AGUARDANDO_MANIFESTACAO"
        msg = f"Janela de manifestação aberta ({dias_para_vencimento} dia(s) restantes)."

    return EstadoApuracaoAssistida(
        competencia=params.competencia,
        modalidade_recolhimento=modalidade,
        status_aceite_tacito=status,
        risco_credito_rad=risco_credito_rad,
        mensagem_alerta=msg,
    )


def renderizar_faixa_apuracao_assistida(
    *,
    data_competencia: object,
    escritorio_id: int,
    documento_cliente: str,
    passaporte_codigo: str,
    tem_divergencia_xml_fisco: bool,
    rad_pcont_confirmado: bool,
    ajuste_enviado: bool,
    dias_para_vencimento: int,
) -> EstadoApuracaoAssistida:
    estado = avaliar_estado_apuracao(
        data_competencia=data_competencia,
        tem_divergencia_xml_fisco=tem_divergencia_xml_fisco,
        rad_pcont_confirmado=rad_pcont_confirmado,
        ajuste_enviado=ajuste_enviado,
        dias_para_vencimento=dias_para_vencimento,
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Competência", estado.competencia)
    c2.metric("Recolhimento", estado.modalidade_recolhimento)
    c3.metric("Aceite Tácito", estado.status_aceite_tacito)
    c4.metric("Prazo (dias)", int(dias_para_vencimento))

    if estado.status_aceite_tacito in {"ACEITE_TACITO_IMinente", "RISCO_ACEITE_TACITO"}:
        st.warning(estado.mensagem_alerta)
    else:
        st.info(estado.mensagem_alerta)

    if estado.risco_credito_rad:
        st.error(
            f"Crédito sob atenção (RAD): documento {documento_cliente or '—'} sem confirmação de recolhimento "
            f"no escopo do escritório #{escritorio_id}."
        )
    return estado
