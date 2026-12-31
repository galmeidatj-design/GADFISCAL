import hashlib
import os
import re
from typing import Any, Dict, List, Optional, Set
from sqlalchemy import text

PERMISSOES_GRANULARES_EMPRESA: List[Dict[str, str]] = [
    {"chave": "visualizar_auditoria", "label": "Visualizar auditoria, divergências e relatórios"},
    {"chave": "importar_xml", "label": "Importar XMLs / ZIP / SPED"},
    {"chave": "gerenciar_regras", "label": "Criar, alterar ou excluir regras tributárias"},
    {"chave": "excluir_lote", "label": "Excluir lotes de importação"},
    {"chave": "gerenciar_cadastro", "label": "Cadastrar ou editar clientes da empresa"},
    {"chave": "exportar_relatorios", "label": "Exportar planilhas e mensagens de cobrança"},
]

CHAVES_SESSAO_USUARIO: List[str] = [
    "usuario_id",
    "escritorio_id",
    "usuario_nome",
    "usuario_papel",
    "cliente_doc_autenticado",
    "cliente_passaporte_codigo",
    "cliente_papel_empresa",
    "cliente_permissoes_func",
    "cli_etapa",
    "cli_passaporte_ctx",
]

_ENGINES_DDL_APLICADOS: Set[int] = set()


def sanitizar_doc(doc: Optional[Any]) -> str:
    return re.sub(r"\D", "", str(doc or ""))


def obter_config_segura(chave: str, secrets_obj: Any = None, padrao: str = "", obrigatorio: bool = False) -> str:
    if secrets_obj is not None:
        try:
            if chave in secrets_obj and secrets_obj[chave] is not None:
                val = str(secrets_obj[chave]).strip()
                if val:
                    return val
        except Exception:
            pass
    env_val = os.getenv(chave, "").strip()
    if env_val:
        return env_val
    if obrigatorio and not padrao:
        raise RuntimeError(
            f"Configuração de segurança obrigatória ausente: '{chave}'. "
            "Defina nos Secrets do Streamlit Cloud ou nas variáveis de ambiente."
        )
    return padrao


def obter_salt_autenticacao(secrets_obj: Any = None) -> str:
    salt = obter_config_segura("GADFISCAL_AUTH_SALT", secrets_obj=secrets_obj, obrigatorio=True)
    if len(salt) < 16:
        raise RuntimeError(
            "GADFISCAL_AUTH_SALT muito curto. Use uma chave aleatória com pelo menos 16 caracteres."
        )
    return salt


def gerar_hash_senha_producao(senha: str, secrets_obj: Any = None) -> str:
    salt = obter_salt_autenticacao(secrets_obj=secrets_obj)
    return hashlib.sha256(f"{salt}:{senha}".encode("utf-8")).hexdigest()


def limpar_estado_sessao_usuario(session_state_obj: Any) -> None:
    for chave in CHAVES_SESSAO_USUARIO:
        session_state_obj.pop(chave, None)
    for k in list(session_state_obj.keys()):
        if str(k).startswith(("cliente_", "cli_")):
            session_state_obj.pop(k, None)


def normalizar_permissoes_lista(permissoes_raw: Any) -> List[str]:
    if isinstance(permissoes_raw, (list, tuple, set)):
        itens = [str(p).strip() for p in permissoes_raw if str(p).strip()]
    elif isinstance(permissoes_raw, str):
        itens = [p.strip() for p in permissoes_raw.split(",") if p.strip()]
    else:
        itens = []
    validas = {p["chave"] for p in PERMISSOES_GRANULARES_EMPRESA}
    return [p for p in dict.fromkeys(itens) if p in validas]


def garantir_indices_e_colunas_pg(engine: Any, forcar: bool = False) -> None:
    if engine is None:
        return
    eng_id = id(engine)
    if not forcar and eng_id in _ENGINES_DDL_APLICADOS:
        return
    comandos = [
        "ALTER TABLE documentos_fiscais ADD COLUMN IF NOT EXISTS cnpj_destinatario VARCHAR(20) DEFAULT ''",
        "ALTER TABLE logs_auditoria ADD COLUMN IF NOT EXISTS doc_cliente VARCHAR(20) DEFAULT ''",
        "ALTER TABLE regras_tributarias ADD COLUMN IF NOT EXISTS doc_cliente VARCHAR(20) DEFAULT ''",
        "CREATE INDEX IF NOT EXISTS ix_documentos_fiscais_cnpj_destinatario ON documentos_fiscais (cnpj_destinatario)",
        "CREATE INDEX IF NOT EXISTS ix_logs_auditoria_doc_cliente ON logs_auditoria (doc_cliente)",
        "CREATE INDEX IF NOT EXISTS ix_regras_tributarias_esc_doc ON regras_tributarias (escritorio_id, doc_cliente, ativa, prioridade)",
        "CREATE INDEX IF NOT EXISTS ix_docs_esc_comp_emit ON documentos_fiscais (escritorio_id, competencia, cnpj_emitente)",
        "CREATE INDEX IF NOT EXISTS ix_docs_esc_comp_dest ON documentos_fiscais (escritorio_id, competencia, cnpj_destinatario)",
        "CREATE INDEX IF NOT EXISTS ix_docs_esc_status ON documentos_fiscais (escritorio_id, status_auditoria)",
        "CREATE INDEX IF NOT EXISTS ix_itens_esc_doc ON itens_fiscais (escritorio_id, documento_id)",
        "CREATE INDEX IF NOT EXISTS ix_lotes_esc_criado ON lotes_importacao (escritorio_id, criado_em)",
        "CREATE INDEX IF NOT EXISTS ix_logs_esc_doc_criado ON logs_auditoria (escritorio_id, doc_cliente, criado_em)",
    ]
    with engine.begin() as conn:
        for sql in comandos:
            conn.execute(text(sql))
    _ENGINES_DDL_APLICADOS.add(eng_id)