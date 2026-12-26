from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
import hashlib
import hmac
import json
from typing import Any, Callable, Dict, Optional
import urllib.parse
import urllib.request


@dataclass
class TokenOAuth2:
    access_token: str
    expires_at: datetime
    escopo: str = ""

    @property
    def expirado(self) -> bool:
        return datetime.now(timezone.utc) >= (self.expires_at - timedelta(seconds=30))


class GerenciadorOAuth2Tenant:
    """Cache de tokens OAuth2 isolado por (escritorio_id, ambiente)."""

    def __init__(self) -> None:
        self._cache: Dict[str, TokenOAuth2] = {}

    def obter_token(
        self,
        *,
        escritorio_id: int,
        token_url: str,
        client_id: str,
        client_secret: str,
        scope: str = "cbs.apuracao.read cbs.darf.write",
        timeout_seg: int = 10,
    ) -> TokenOAuth2:
        chave = f"{int(escritorio_id)}:{token_url}:{client_id}"
        atual = self._cache.get(chave)
        if atual and not atual.expirado:
            return atual

        body = urllib.parse.urlencode(
            {
                "grant_type": "client_credentials",
                "client_id": client_id,
                "client_secret": client_secret,
                "scope": scope,
            }
        ).encode("utf-8")
        req = urllib.request.Request(
            token_url,
            data=body,
            headers={"Content-Type": "application/x-www-form-urlencoded"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=timeout_seg) as resp:
            payload = json.loads(resp.read().decode("utf-8"))

        exp_in = int(payload.get("expires_in", 300) or 300)
        token = TokenOAuth2(
            access_token=str(payload["access_token"]),
            expires_at=datetime.now(timezone.utc) + timedelta(seconds=exp_in),
            escopo=str(payload.get("scope") or scope),
        )
        self._cache[chave] = token
        return token


def validar_assinatura_webhook(raw_body: bytes, assinatura_header: str, segredo: str) -> bool:
    if not segredo or not assinatura_header:
        return False
    sig_limpa = assinatura_header.strip()
    if sig_limpa.startswith("sha256="):
        sig_limpa = sig_limpa.split("=", 1)[1].strip()
    esperada = hmac.new(segredo.encode("utf-8"), raw_body, hashlib.sha256).hexdigest()
    return hmac.compare_digest(esperada, sig_limpa)


def consultar_apuracao_incremental_cbs(
    *,
    base_url: str,
    access_token: str,
    competencia: str,
    documento_cliente: str,
    cursor: Optional[str] = None,
    timeout_seg: int = 15,
) -> Dict[str, Any]:
    params = {"competencia": competencia, "documento": documento_cliente}
    if cursor:
        params["cursor"] = cursor
    url = f"{base_url.rstrip('/')}/v1/apuracao-assistida/movimentos?{urllib.parse.urlencode(params)}"
    req = urllib.request.Request(
        url,
        headers={
            "Authorization": f"Bearer {access_token}",
            "Accept": "application/json",
        },
        method="GET",
    )
    with urllib.request.urlopen(req, timeout=timeout_seg) as resp:
        return json.loads(resp.read().decode("utf-8"))


def processar_evento_webhook_apuracao(
    evento: Dict[str, Any],
    *,
    ja_processado_fn: Callable[[str], bool],
    persistir_estado_fn: Callable[[Dict[str, Any]], None],
) -> Dict[str, Any]:
    event_id = str(evento.get("event_id") or "").strip()
    if not event_id:
        return {"status": "IGNORADO", "motivo": "event_id ausente"}
    if ja_processado_fn(event_id):
        return {"status": "DUPLICADO", "event_id": event_id}

    tipo = str(evento.get("tipo") or "").strip().upper()
    dados = evento.get("dados") if isinstance(evento.get("dados"), dict) else {}

    atualizacao: Dict[str, Any] = {
        "event_id": event_id,
        "tipo_evento": tipo,
        "competencia": str(dados.get("competencia") or ""),
        "documento_cliente": str(dados.get("documento_cliente") or ""),
        "escritorio_id": int(dados.get("escritorio_id") or 1),
    }

    if tipo in {"RAD_CONFIRMADO", "PCONT_CONFIRMADO"}:
        atualizacao["modalidade_recolhimento"] = "RAD" if tipo == "RAD_CONFIRMADO" else "PCONT"
        atualizacao["rad_pcont_confirmado"] = True
        atualizacao["protocolo_darf"] = str(dados.get("protocolo_darf") or "")
    elif tipo == "AJUSTE_RECEBIDO":
        atualizacao["ajuste_enviado"] = True
        atualizacao["protocolo_ajuste"] = str(dados.get("protocolo_ajuste") or "")
    elif tipo == "APURACAO_PRE_PREENCHIDA":
        atualizacao["tem_divergencia_xml_fisco"] = bool(dados.get("tem_divergencia", False))
        atualizacao["prazo_manifestacao_ate"] = dados.get("prazo_manifestacao_ate")

    persistir_estado_fn(atualizacao)
    return {"status": "PROCESSADO", "event_id": event_id, "tipo": tipo}
