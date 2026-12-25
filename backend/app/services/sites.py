"""Visita os sites acompanhados e diz se estão no ar.

Uma visita é um GET que só olha o código da resposta: o conteúdo não é baixado nem guardado.
A visita sai deste servidor, então "fora" quer dizer "daqui não abre".
"""
from __future__ import annotations

import logging
import ssl
import socket
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from typing import Optional

import httpx

from app.core.tempo import FUSO_BRASILIA
from app.db.site_db import SiteDBManager
from app.schemas.sites import endereco_proibido

logger = logging.getLogger(__name__)

INTERVALO_SEGUNDOS = 60
TIMEOUT_SEGUNDOS = 10
LENTO_MS = 3000
DIAS_GUARDADOS = 30
JANELA = timedelta(hours=24)
PONTO = timedelta(minutes=30)
# Só o que aconteceu há pouco diz se o site está instável agora.
RECENTE = timedelta(minutes=30)
# Sem visita há mais tempo que isto, a tela não afirma nada.
VALIDADE = timedelta(minutes=5)
# O site respondeu, só pediu login ou não aceita visita simples: está no ar.
RESPOSTAS_COM_LOGIN = {401, 403, 405, 429}

# Transporte HTTP alternativo (testes). None = rede de verdade.
_transporte: Optional[httpx.BaseTransport] = None


class EnderecoProibido(Exception):
    """O nome do site (ou para onde ele redireciona) aponta para o próprio servidor."""


def agora_utc() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


def _conferir_destino(pedido: httpx.Request) -> None:
    """Roda também a cada redirecionamento."""
    host = pedido.url.host
    if endereco_proibido(host):
        raise EnderecoProibido()
    if _transporte is not None:
        return
    try:
        enderecos = {info[4][0] for info in socket.getaddrinfo(host, None)}
    except OSError:
        return  # o próprio pedido dirá que o endereço não existe
    if any(endereco_proibido(e.split("%")[0]) for e in enderecos):
        raise EnderecoProibido()


def _motivo(erro: Exception) -> str:
    if isinstance(erro, EnderecoProibido):
        return "O endereço aponta para o próprio servidor"
    if isinstance(erro, httpx.TimeoutException):
        return f"Não respondeu em {TIMEOUT_SEGUNDOS} segundos"
    if isinstance(erro, httpx.TooManyRedirects):
        return "Redireciona sem parar"
    texto = f"{erro} {erro.__cause__ or ''}".lower()
    if isinstance(erro.__cause__, ssl.SSLError) or "certificate" in texto or "ssl" in texto:
        return "Certificado de segurança inválido"
    if "name or service" in texto or "getaddrinfo" in texto or "name resolution" in texto or "no address" in texto:
        return "Endereço não encontrado"
    if "refused" in texto:
        return "Conexão recusada"
    return "Não foi possível conectar"


def visitar(url: str) -> dict:
    inicio = time.monotonic()
    try:
        with httpx.Client(
            timeout=TIMEOUT_SEGUNDOS,
            follow_redirects=True,
            max_redirects=5,
            transport=_transporte,
            event_hooks={"request": [_conferir_destino]},
            headers={"User-Agent": "Mozilla/5.0 (compatible; MonitorDeSites/1.0)"},
        ) as cliente, cliente.stream("GET", url) as resposta:
            codigo = resposta.status_code
    except (httpx.HTTPError, httpx.InvalidURL, EnderecoProibido) as erro:
        return {"ok": False, "http_status": None, "tempo_ms": None, "erro": _motivo(erro)}
    ok = codigo < 400 or codigo in RESPOSTAS_COM_LOGIN
    return {
        "ok": ok,
        "http_status": codigo,
        "tempo_ms": round((time.monotonic() - inicio) * 1000),
        "erro": None if ok else f"O site respondeu com o erro {codigo}",
    }


def visitar_todos(db: Optional[SiteDBManager] = None) -> int:
    """Tarefa agendada: uma visita a cada site ativo."""
    db = db or SiteDBManager()
    sites = db.listar(so_ativos=True)
    momento = agora_utc()
    if sites:
        with ThreadPoolExecutor(max_workers=8) as tarefas:
            resultados = list(tarefas.map(lambda s: visitar(s["url"]), sites))
        db.gravar_visitas([
            {"site_id": s["id"], "url": s["url"], "verificado_em": momento, **r} for s, r in zip(sites, resultados)
        ])
    db.apagar_visitas_antes_de(momento - timedelta(days=DIAS_GUARDADOS))
    return len(sites)


def _iso(momento: datetime) -> str:
    return momento.replace(tzinfo=timezone.utc).astimezone(FUSO_BRASILIA).isoformat()


def _media(valores: list[int]) -> Optional[int]:
    return round(sum(valores) / len(valores)) if valores else None


def situacao(visitas: list[dict], agora: datetime) -> str:
    """Uma falha sozinha é instabilidade; duas seguidas, site fora do ar."""
    if not visitas or agora - visitas[-1]["verificado_em"] > VALIDADE:
        return "sem_dados"
    if len(visitas) > 1 and not visitas[-1]["ok"] and not visitas[-2]["ok"]:
        return "fora"
    recentes = [v for v in visitas if agora - v["verificado_em"] <= RECENTE]
    lentidao = _media([v["tempo_ms"] for v in recentes if v["ok"] and v["tempo_ms"] is not None])
    if any(not v["ok"] for v in recentes) or (lentidao or 0) > LENTO_MS:
        return "instavel"
    return "no_ar"


def _serie(visitas: list[dict], agora: datetime) -> list[dict]:
    pontos = int(JANELA / PONTO)
    inicio = agora - JANELA
    grupos: list[list[dict]] = [[] for _ in range(pontos)]
    for v in visitas:
        grupos[min(pontos - 1, max(0, int((v["verificado_em"] - inicio) / PONTO)))].append(v)
    return [
        {
            "inicio": _iso(inicio + i * PONTO),
            "tempo_ms": _media([v["tempo_ms"] for v in g if v["ok"] and v["tempo_ms"] is not None]),
            "visitas": len(g),
            "falhas": sum(not v["ok"] for v in g),
        }
        for i, g in enumerate(grupos)
    ]


def resumo(db: SiteDBManager) -> list[dict]:
    agora = agora_utc()
    por_site: dict[int, list[dict]] = {}
    for v in db.visitas_desde(agora - JANELA):
        por_site.setdefault(v["site_id"], []).append(v)
    lista = []
    for s in db.listar():
        visitas = por_site.get(s["id"], [])
        ultima = visitas[-1] if visitas else {}
        certas = sum(bool(v["ok"]) for v in visitas)
        lista.append({
            **s,
            "situacao": situacao(visitas, agora) if s["ativo"] else "pausado",
            "verificado_em": _iso(ultima["verificado_em"]) if ultima else None,
            **{k: ultima.get(k) for k in ("http_status", "tempo_ms", "erro")},
            "disponibilidade_pct": round(100 * certas / len(visitas), 2) if visitas else None,
            "serie": _serie(visitas, agora),
        })
    return lista
