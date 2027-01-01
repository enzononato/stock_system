"""Até quando vale o domínio de cada site, perguntado ao registro oficial (protocolo RDAP).

O registro só recebe o nome do domínio, que já é público. Uma pergunta por domínio a cada dia.
"""
import ipaddress
import logging
from datetime import date, timedelta
from typing import Optional
from urllib.parse import urlsplit

import httpx

from app.core.config import settings
from app.db.site_db import SiteDBManager
from app.services.sites import agora_utc

logger = logging.getLogger(__name__)

INTERVALO_SEGUNDOS = 3600
VALE_POR = timedelta(hours=24)
TIMEOUT_SEGUNDOS = 15
REGISTROS = {
    "br": "https://rdap.registro.br/domain/",
    "com": "https://rdap.verisign.com/com/v1/domain/",
    "net": "https://rdap.verisign.com/net/v1/domain/",
    "org": "https://rdap.publicinterestregistry.org/rdap/domain/",
}

# Transporte HTTP alternativo (testes). None = rede de verdade.
_transporte: Optional[httpx.BaseTransport] = None


class RegistroNaoRespondeu(Exception):
    """A pergunta não chegou ao registro, ou ele não quis responder agora."""


def candidatos(host: str) -> list[str]:
    """`www.loja.com.br` → `loja.com.br`. No .br há nomes de dois e de três pedaços: tenta os dois."""
    partes = host.lower().rstrip(".").split(".")
    try:
        ipaddress.ip_address(host)
        return []
    except ValueError:
        pass
    if len(partes) < 2 or partes[-1] not in REGISTROS:
        return []
    tamanhos = (3, 2) if partes[-1] == "br" else (2,)
    return [".".join(partes[-n:]) for n in tamanhos if len(partes) >= n]


def _perguntar(cliente: httpx.Client, dominio: str) -> tuple[bool, Optional[date]]:
    """(existe, validade). Há domínio sem data, como os do governo."""
    try:
        resposta = cliente.get(REGISTROS[dominio.rsplit(".", 1)[1]] + dominio)
        if resposta.status_code in (400, 404):
            return False, None
        resposta.raise_for_status()
        eventos = resposta.json().get("events") or []
        fim = next((e["eventDate"] for e in eventos if e.get("eventAction") == "expiration"), None)
        return True, date.fromisoformat(fim[:10]) if fim else None
    except (httpx.HTTPError, ValueError, KeyError, TypeError, AttributeError) as erro:
        raise RegistroNaoRespondeu(f"{dominio}: {type(erro).__name__}") from None


def validade(cliente: httpx.Client, host: str) -> Optional[date]:
    for dominio in candidatos(host):
        existe, fim = _perguntar(cliente, dominio)
        if existe:
            return fim
    return None


def conferir() -> None:
    """Tarefa agendada: quem não respondeu é tentado de novo na próxima hora."""
    db, agora = SiteDBManager(), agora_utc()
    por_host: dict[str, list[int]] = {}
    for site in db.sem_dominio_conferido(agora - VALE_POR):
        por_host.setdefault(urlsplit(site["url"]).hostname or "", []).append(site["id"])
    if not por_host:
        return
    with httpx.Client(
        timeout=TIMEOUT_SEGUNDOS, follow_redirects=True, transport=_transporte,
        proxy=settings.SITES_PROXY.strip() or None,
        headers={"Accept": "application/rdap+json", "User-Agent": "MonitorDeSites/1.0"},
    ) as cliente:
        for host, ids in por_host.items():
            try:
                db.gravar_dominio(ids, validade(cliente, host), agora)
            except RegistroNaoRespondeu as erro:
                logger.info("Validade do domínio não conferida (%s); nova tentativa em uma hora.", erro)
