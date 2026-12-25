from __future__ import annotations

import hashlib
import json
import os
import sqlite3
from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Any


@dataclass
class ConfigOAuthApuracao:
    token_url: str
    client_id: str
    client_secret: str
    scope: str = "apuracao.assistida.read"

    @classmethod
    def from_env(cls) -> "ConfigOAuthApuracao | None":
        token_url = os.getenv("APURACAO_OAUTH_TOKEN_URL", "").strip()
        client_id = os.getenv("APURACAO_OAUTH_CLIENT_ID", "").strip()
        client_secret = os.getenv("APURACAO_OAUTH_CLIENT_SECRET", "").strip()
        if not (token_url and client_id and client_secret):
            return None
        return cls(
            token_url=token_url,
            client_id=client_id,
            client_secret=client_secret,
            scope=os.getenv("APURACAO_OAUTH_SCOPE", "apuracao.assistida.read").strip(),
        )


def garantir_tabelas_staging(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS apuracao_eventos_staging (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            escritorio_id TEXT NOT NULL,
            documento_cliente TEXT NOT NULL,
            passaporte_codigo TEXT NOT NULL,
            event_id TEXT NOT NULL,
            payload_hash TEXT NOT NULL,
            tipo_evento TEXT NOT NULL,
            modalidade_recolhimento TEXT,
            payload_json TEXT NOT NULL,
            status_processamento TEXT NOT NULL DEFAULT 'pendente',
            recebido_em TEXT NOT NULL,
            UNIQUE(escritorio_id, event_id)
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS apuracao_trilha_conciliacao (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            escritorio_id TEXT NOT NULL,
            documento_cliente TEXT NOT NULL,
            chave_documento TEXT NOT NULL,
            status_anterior TEXT,
            status_novo TEXT NOT NULL,
            protocolo_ajuste TEXT,
            observacao TEXT,
            registrado_em TEXT NOT NULL
        )
        """
    )
    conn.commit()


def ingerir_webhook_idempotente(
    conn: sqlite3.Connection,
    *,
    escritorio_id: str,
    documento_cliente: str,
    passaporte_codigo: str,
    event_id: str,
    tipo_evento: str,
    payload: dict[str, Any],
    modalidade_recolhimento: str | None = None,
) -> dict[str, Any]:
    garantir_tabelas_staging(conn)
    payload_json = json.dumps(payload, sort_keys=True, ensure_ascii=False)
    payload_hash = hashlib.sha256(payload_json.encode("utf-8")).hexdigest()
    agora = datetime.now(timezone.utc).isoformat()

    cur = conn.execute(
        """
        INSERT OR IGNORE INTO apuracao_eventos_staging (
            escritorio_id, documento_cliente, passaporte_codigo,
            event_id, payload_hash, tipo_evento, modalidade_recolhimento,
            payload_json, status_processamento, recebido_em
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'pendente', ?)
        """,
        (
            escritorio_id,
            documento_cliente,
            passaporte_codigo,
            event_id,
            payload_hash,
            tipo_evento,
            modalidade_recolhimento,
            payload_json,
            agora,
        ),
    )
    conn.commit()
    duplicado = cur.rowcount == 0
    return {
        "event_id": event_id,
        "payload_hash": payload_hash,
        "duplicado": duplicado,
        "status": "ignorado_duplicado" if duplicado else "enfileirado",
    }
