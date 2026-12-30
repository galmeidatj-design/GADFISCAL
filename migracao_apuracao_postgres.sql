CREATE TABLE IF NOT EXISTS apuracao_eventos_staging (
    id BIGSERIAL PRIMARY KEY,
    escritorio_id TEXT NOT NULL,
    documento_cliente TEXT NOT NULL,
    passaporte_codigo TEXT NOT NULL,
    event_id TEXT NOT NULL,
    payload_hash TEXT NOT NULL,
    tipo_evento TEXT NOT NULL,
    modalidade_recolhimento TEXT,
    payload_json JSONB NOT NULL,
    status_processamento TEXT NOT NULL DEFAULT 'pendente',
    recebido_em TIMESTAMPTZ NOT NULL DEFAULT NOW(),
    UNIQUE (escritorio_id, event_id)
);

CREATE INDEX IF NOT EXISTS idx_apuracao_staging_escopo
    ON apuracao_eventos_staging (escritorio_id, documento_cliente, passaporte_codigo, status_processamento);

CREATE TABLE IF NOT EXISTS apuracao_trilha_conciliacao (
    id BIGSERIAL PRIMARY KEY,
    escritorio_id TEXT NOT NULL,
    documento_cliente TEXT NOT NULL,
    chave_documento TEXT NOT NULL,
    status_anterior TEXT,
    status_novo TEXT NOT NULL,
    protocolo_ajuste TEXT,
    observacao TEXT,
    registrado_em TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_apuracao_trilha_escopo
    ON apuracao_trilha_conciliacao (escritorio_id, documento_cliente, chave_documento);
