import os
from typing import Any, Callable, Dict, Tuple


LIMITES_ESCRITORIO_PADRAO: Dict[str, int] = {
    "max_clientes_ativos": int(os.getenv("GADFISCAL_MAX_CLIENTES", "3") or "3"),
    "max_xmls_por_lote": int(os.getenv("GADFISCAL_MAX_XML_LOTE", "200") or "200"),
}

# Se quiser um limite diferente para um escritorio_id específico:
# Exemplo: 2: {"max_clientes_ativos": 10, "max_xmls_por_lote": 500}
LIMITES_POR_ESCRITORIO: Dict[int, Dict[str, int]] = {}


def obter_limites_escritorio(escritorio_id: int) -> Dict[str, int]:
    esc_num = int(escritorio_id or 1)
    lim = dict(LIMITES_ESCRITORIO_PADRAO)
    if esc_num in LIMITES_POR_ESCRITORIO:
        lim.update(LIMITES_POR_ESCRITORIO[esc_num])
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
        f"Uso do piloto/plano: **{ativos}/{lim['max_clientes_ativos']}** cliente(s) ativo(s) • "
        f"Limite de envio: **{lim['max_xmls_por_lote']}** XML(s) por lote."
    )