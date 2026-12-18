import json
import os
from pathlib import Path
from typing import Any, Dict, Tuple


LIMITES_POR_ETAPA: Dict[str, Dict[str, Any]] = {
    "piloto": {
        "fase": "piloto",
        "max_clientes_ativos": 3,
        "max_xmls_por_lote": 200,
    },
    "parceiro_fundador": {
        "fase": "parceiro_fundador",
        "max_clientes_ativos": 15,
        "max_xmls_por_lote": 1000,
    },
    "padrao": {
        "fase": "padrao",
        "max_clientes_ativos": 5,
        "max_xmls_por_lote": 500,
    },
}


def aplicar_etapa_escritorio(escritorio_id: int, fase: str) -> Dict[str, Any]:
    etapa = str(fase or "piloto").strip().lower()
    preset = LIMITES_POR_ETAPA.get(etapa, LIMITES_POR_ETAPA["piloto"])
    salvar_limite_escritorio(
        escritorio_id=escritorio_id,
        max_clientes_ativos=int(preset["max_clientes_ativos"]),
        max_xmls_por_lote=int(preset["max_xmls_por_lote"]),
        fase=etapa,
    )
    return obter_limites_escritorio(escritorio_id)
    
LIMITES_ESCRITORIO_PADRAO: Dict[str, Any] = {
    "max_clientes_ativos": int(os.getenv("GADFISCAL_MAX_CLIENTES", "3") or "3"),
    "max_xmls_por_lote": int(os.getenv("GADFISCAL_MAX_XML_LOTE", "200") or "200"),
    "fase": "piloto",
}

# Opcional: limites fixos por escritorio_id
LIMITES_POR_ESCRITORIO: Dict[int, Dict[str, Any]] = {}

_OVERRIDES_PATH = Path(__file__).with_name("limites_overrides.json")


def carregar_overrides() -> Dict[str, Dict[str, Any]]:
    if not _OVERRIDES_PATH.exists():
        return {}
    try:
        data = json.loads(_OVERRIDES_PATH.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def salvar_limite_escritorio(
    escritorio_id: int,
    max_clientes_ativos: int,
    max_xmls_por_lote: int,
    fase: str = "piloto",
) -> None:
    dados = carregar_overrides()
    dados[str(int(escritorio_id))] = {
        "max_clientes_ativos": max(1, int(max_clientes_ativos)),
        "max_xmls_por_lote": max(1, int(max_xmls_por_lote)),
        "fase": str(fase or "piloto"),
    }
    tmp_path = _OVERRIDES_PATH.with_suffix(".json.tmp")
    tmp_path.write_text(json.dumps(dados, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp_path.replace(_OVERRIDES_PATH)


def obter_limites_escritorio(escritorio_id: int) -> Dict[str, Any]:
    esc_num = int(escritorio_id or 1)
    lim = dict(LIMITES_ESCRITORIO_PADRAO)
    if esc_num in LIMITES_POR_ESCRITORIO:
        lim.update(LIMITES_POR_ESCRITORIO[esc_num])
    overrides = carregar_overrides().get(str(esc_num))
    if isinstance(overrides, dict):
        lim.update(overrides)
    return lim


def verificar_limite_novo_cliente(
    db_session: Any,
    empresa_model: Any,
    escritorio_id: int,
) -> Tuple[bool, str, int, int]:
    lim = obter_limites_escritorio(escritorio_id)
    max_cli = int(lim.get("max_clientes_ativos", 3))
    qtd_ativos = (
        db_session.query(empresa_model)
        .filter(
            empresa_model.escritorio_id == int(escritorio_id or 1),
            empresa_model.ativo == True,
        )
        .count()
    )
    if qtd_ativos >= max_cli:
        return (
            False,
            f"Limite do piloto/plano atingido: este escritório já possui {qtd_ativos}/{max_cli} "
            "cliente(s) ativo(s). Inative um cliente ou amplie o limite para cadastrar um novo CNPJ/CPF.",
            qtd_ativos,
            max_cli,
        )
    return True, "", qtd_ativos, max_cli


def verificar_limite_xml_lote(
    qtd_xmls: int,
    escritorio_id: int,
) -> Tuple[bool, str, int, int]:
    lim = obter_limites_escritorio(escritorio_id)
    max_xml = int(lim.get("max_xmls_por_lote", 200))
    if int(qtd_xmls or 0) > max_xml:
        return (
            False,
            f"Lote bloqueado: você enviou {qtd_xmls} arquivo(s) XML, mas o limite atual do piloto/plano "
            f"é de {max_xml} XML(s) por envio. Divida em lotes menores ou amplie o limite.",
            int(qtd_xmls or 0),
            max_xml,
        )
    return True, "", int(qtd_xmls or 0), max_xml


def texto_consumo_piloto(empresas_cad: Any, escritorio_id: int) -> str:
    lim = obter_limites_escritorio(escritorio_id)
    ativos = sum(1 for e in (empresas_cad or []) if getattr(e, "ativo", True))
    return (
        f"Uso do piloto/plano ({lim.get('fase', 'piloto')}): "
        f"**{ativos}/{lim['max_clientes_ativos']}** cliente(s) ativo(s) • "
        f"Limite de envio: **{lim['max_xmls_por_lote']}** XML(s) por lote."
    )
