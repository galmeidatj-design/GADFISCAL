from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from typing import Literal

StatusConciliacao = Literal[
    "pendente_manifestacao",
    "aguardando_rad_pcont",
    "divergencia_aberta",
    "ajustado",
    "aceito_tacito_risco",
]


@dataclass(frozen=True)
class ParametrosCompetencia:
    competencia: str  # Ex.: "2026-12" ou "2027-01"
    fase: Literal["teste_informativo", "cobranca_efetiva"]
    cbs_referencia: float
    ibs_referencia: float
    exige_validacao_rad_pcont: bool


def obter_parametros_competencia(data_ref: date) -> ParametrosCompetencia:
    competencia = f"{data_ref.year:04d}-{data_ref.month:02d}"
    if data_ref.year < 2027:
        return ParametrosCompetencia(
            competencia=competencia,
            fase="teste_informativo",
            cbs_referencia=0.90,
            ibs_referencia=0.10,
            exige_validacao_rad_pcont=False,
        )
    return ParametrosCompetencia(
        competencia=competencia,
        fase="cobranca_efetiva",
        cbs_referencia=0.90,
        ibs_referencia=0.10,
        exige_validacao_rad_pcont=True,
    )


def classificar_status_conciliacao(
    *,
    tem_divergencia_xml_fisco: bool,
    rad_pcont_confirmado: bool,
    ajuste_enviado: bool,
    dias_para_vencimento: int | None,
) -> StatusConciliacao:
    if ajuste_enviado and not tem_divergencia_xml_fisco:
        return "ajustado"
    if dias_para_vencimento is not None and dias_para_vencimento <= 2 and not ajuste_enviado:
        return "aceito_tacito_risco"
    if not rad_pcont_confirmado:
        return "aguardando_rad_pcont"
    if tem_divergencia_xml_fisco:
        return "divergencia_aberta"
    return "pendente_manifestacao"
