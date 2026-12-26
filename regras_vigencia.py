from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
import re
from typing import Any


@dataclass(frozen=True)
class ParametrosCompetencia:
    competencia: str
    data_ref: date
    ano: int
    fase: str
    norma_cbs: str
    norma_ibs: str
    aliq_ibs_uf_teste: float
    aliq_ibs_mun_teste: float
    aliq_cbs_teste: float
    exige_rad_credito: bool
    prazo_manifestacao_dias: int
    pis_cofins_ativo: bool
    fator_transicao_ibs: float


def _normalizar_data_ref(data_ref: Any) -> date:
    if isinstance(data_ref, datetime):
        return data_ref.date()
    if isinstance(data_ref, date):
        return data_ref
    txt = str(data_ref or "").strip()
    m = re.match(r"^(\d{4})-(\d{2})(?:-(\d{2}))?", txt)
    if m:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3) or 1))
    return datetime.utcnow().date()


def obter_parametros_competencia(data_ref: Any) -> ParametrosCompetencia:
    ref = _normalizar_data_ref(data_ref)
    ano = ref.year
    competencia = f"{ano:04d}-{ref.month:02d}"

    if ano <= 2026:
        return ParametrosCompetencia(
            competencia=competencia,
            data_ref=ref,
            ano=ano,
            fase="TESTE_2026",
            norma_cbs="LC 214/2025 (teste) / Decreto nº 13.194/2026",
            norma_ibs="LC 214/2025 (teste) / Resolução CGIBS nº 23/2026",
            aliq_ibs_uf_teste=0.10,
            aliq_ibs_mun_teste=0.00,
            aliq_cbs_teste=0.90,
            exige_rad_credito=False,
            prazo_manifestacao_dias=15,
            pis_cofins_ativo=True,
            fator_transicao_ibs=0.0,
        )

    if ano in (2027, 2028):
        return ParametrosCompetencia(
            competencia=competencia,
            data_ref=ref,
            ano=ano,
            fase="COBRANCA_CBS_RAD_2027_2028",
            norma_cbs="Decreto nº 13.194/2026 (Regulamento 2.0)",
            norma_ibs="Resolução CGIBS nº 23/2026 (Regulamento 2.0)",
            aliq_ibs_uf_teste=0.05,
            aliq_ibs_mun_teste=0.05,
            aliq_cbs_teste=0.90,
            exige_rad_credito=True,
            prazo_manifestacao_dias=10,
            pis_cofins_ativo=False,
            fator_transicao_ibs=0.10,
        )

    # 2029–2033: escalonamento gradual IBS vs ICMS/ISS
    fator_map = {2029: 0.20, 2030: 0.30, 2031: 0.40, 2032: 0.50}
    fator = fator_map.get(ano, 1.0)
    return ParametrosCompetencia(
        competencia=competencia,
        data_ref=ref,
        ano=ano,
        fase="TRANSICAO_IBS_2029_2033",
        norma_cbs="Decreto nº 13.194/2026 (Regulamento 2.0)",
        norma_ibs="Resolução CGIBS nº 23/2026 (Regulamento 2.0)",
        aliq_ibs_uf_teste=0.0,
        aliq_ibs_mun_teste=0.0,
        aliq_cbs_teste=0.0,
        exige_rad_credito=True,
        prazo_manifestacao_dias=10,
        pis_cofins_ativo=False,
        fator_transicao_ibs=fator,
    )
