from typing import List, Optional

ABAS_APENAS_MODO_INTERNO = {"🎟️ Passaportes e Mensalidades"}
ABAS_APENAS_GESTOR = {"👥 Cadastro de Funcionários", "🕵️ Auditoria do Sistema"}

MAPA_CHAVE_PARA_ABA = {
    "visualizar_auditoria": "🧾 Auditoria de Itens",
    "importar_xml": "📂 Importar XMLs / SPED",
    "gerenciar_regras": "📌 Regras Tributárias",
    "excluir_lote": "📦 Lotes e Exportação",
    "gerenciar_cadastro": "👥 Cadastro de Clientes",
    "exportar_relatorios": "💰 Apuração de Crédito Fiscal",
}


def filtrar_abas_por_visibilidade(
    abas_candidatas: List[str],
    usuario_papel: str,
    eh_gestor_empresa: bool = False,
    permissoes_func: Optional[List[str]] = None,
    modo_interno: bool = False,
) -> List[str]:
    papel = str(usuario_papel or "").upper()
    eh_gestor = bool(eh_gestor_empresa) or papel in {"GESTOR", "ADMIN"}
    visiveis: List[str] = []

    for nome_aba in abas_candidatas:
        if nome_aba in ABAS_APENAS_MODO_INTERNO and not modo_interno:
            continue
        if nome_aba in ABAS_APENAS_GESTOR and not eh_gestor:
            continue
        visiveis.append(nome_aba)

    if papel == "CLIENTE" and not eh_gestor and isinstance(permissoes_func, list) and permissoes_func:
        permitidas_set = set(permissoes_func)
        filtradas_cli: List[str] = []
        for nome_aba in visiveis:
            chave_correspondente = next(
                (chave_p for chave_p, rotulo_aba in MAPA_CHAVE_PARA_ABA.items() if rotulo_aba == nome_aba),
                None,
            )
            if chave_correspondente is None or chave_correspondente in permitidas_set:
                filtradas_cli.append(nome_aba)
        return filtradas_cli if filtradas_cli else ["📊 Visão Geral"]

    return visiveis if visiveis else ["📊 Visão Geral"]