"""Visita os sites acompanhados e diz se estão no ar.

Uma visita é um GET que só olha o código da resposta: o conteúdo não é baixado nem guardado.
A visita sai deste servidor, então "fora" quer dizer "daqui não abre". Quando é o proxy da rede
que barra a visita, nada é gravado como falha: o site ganha um aviso.
"""
from __future__ import annotations

import logging
import ssl
import socket
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta, timezone
from typing import Optional

import httpx

from app.core.config import settings
from app.core.tempo import FUSO_BRASILIA
from app.db.site_db import SiteDBManager
from app.schemas.sites import endereco_proibido
from app.services import quedas as _quedas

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
# período: (janela, passo) em segundos.
HORA = 3600
PERIODOS = {
    "1h": (HORA, 60), "6h": (6 * HORA, 300), "24h": (24 * HORA, 900),
    "3d": (72 * HORA, HORA), "7d": (168 * HORA, HORA), "30d": (720 * HORA, 6 * HORA),
}
AVISO_SENHA = "O proxy da rede pediu usuário e senha para abrir este endereço"
AVISO_BARRADO = "O proxy da rede não deixou abrir este endereço"
AVISO_PROXY_FORA = "O proxy da rede não respondeu"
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


def _certificado(erro: Exception) -> bool:
    texto = f"{erro} {erro.__cause__ or ''}".lower()
    return isinstance(erro.__cause__, ssl.SSLError) or "certificate" in texto or "ssl" in texto


def _aviso(erro: Exception, proxy: Optional[str]) -> Optional[str]:
    """O que impediu a visita antes de ela chegar ao site; `None` = a falha é do site."""
    if isinstance(erro, httpx.ProxyError):
        # Os outros códigos (502, 503, 504) dizem que o proxy tentou e o site não respondeu.
        return {"407": AVISO_SENHA, "403": AVISO_BARRADO}.get(str(erro)[:3])
    if proxy and isinstance(erro, (httpx.ConnectError, httpx.ConnectTimeout)) and not _certificado(erro):
        return AVISO_PROXY_FORA
    return None


def _motivo(erro: Exception) -> str:
    if isinstance(erro, EnderecoProibido):
        return "O endereço aponta para o próprio servidor"
    if isinstance(erro, httpx.TimeoutException):
        return f"Não respondeu em {TIMEOUT_SEGUNDOS} segundos"
    if isinstance(erro, httpx.TooManyRedirects):
        return "Redireciona sem parar"
    if _certificado(erro):
        return "Certificado de segurança inválido"
    texto = f"{erro} {erro.__cause__ or ''}".lower()
    if "name or service" in texto or "getaddrinfo" in texto or "name resolution" in texto or "no address" in texto:
        return "Endereço não encontrado"
    if "refused" in texto:
        return "Conexão recusada"
    return "Não foi possível conectar"


def _validade_do_certificado(resposta: httpx.Response) -> Optional[date]:
    conexao = resposta.extensions.get("network_stream")
    tls = conexao and conexao.get_extra_info("ssl_object")
    fim = (tls.getpeercert() or {}).get("notAfter") if tls else None
    return datetime.fromtimestamp(ssl.cert_time_to_seconds(fim), FUSO_BRASILIA).date() if fim else None


def visitar(url: str) -> dict:
    """Com `aviso`, a visita não chegou ao site e o resto não vale."""
    proxy = settings.SITES_PROXY.strip() or None
    sem_resposta = {"ok": False, "http_status": None, "tempo_ms": None, "erro": None, "aviso": None, "certificado_ate": None}
    certificados: list[Optional[date]] = []
    inicio = time.monotonic()
    try:
        with httpx.Client(
            timeout=TIMEOUT_SEGUNDOS,
            follow_redirects=True,
            max_redirects=5,
            transport=_transporte,
            proxy=proxy,
            event_hooks={
                "request": [_conferir_destino],
                "response": [lambda resposta: certificados.append(_validade_do_certificado(resposta))],
            },
            headers={"User-Agent": "Mozilla/5.0 (compatible; MonitorDeSites/1.0)"},
        ) as cliente, cliente.stream("GET", url) as resposta:
            codigo = resposta.status_code
    except (httpx.HTTPError, httpx.InvalidURL, EnderecoProibido) as erro:
        aviso = _aviso(erro, proxy)
        return {**sem_resposta, "aviso": aviso, "erro": None if aviso else _motivo(erro)}
    if codigo == httpx.codes.PROXY_AUTHENTICATION_REQUIRED:
        return {**sem_resposta, "aviso": AVISO_SENHA}
    ok = codigo < 400 or codigo in RESPOSTAS_COM_LOGIN
    return {
        "ok": ok,
        "http_status": codigo,
        "tempo_ms": round((time.monotonic() - inicio) * 1000),
        "erro": None if ok else f"O site respondeu com o erro {codigo}",
        "aviso": None,
        # Com redirecionamento há um por endereço: vale o primeiro, que é o do próprio site.
        "certificado_ate": next(filter(None, certificados), None),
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


def _com_visitas(db: SiteDBManager, agora: datetime, janela: timedelta) -> list[tuple[dict, list[dict]]]:
    """Cada site com a situação de agora e as visitas da janela."""
    por_site: dict[int, list[dict]] = {}
    for v in db.visitas_desde(agora - janela):
        por_site.setdefault(v["site_id"], []).append(v)
    lista = []
    for s in db.listar():
        visitas = por_site.get(s["id"], [])
        ultima = visitas[-1] if visitas else {}
        lista.append(({
            **s,
            "situacao": situacao(visitas, agora) if s["ativo"] else "pausado",
            "verificado_em": _iso(ultima["verificado_em"]) if ultima else None,
            **{k: ultima.get(k) for k in ("http_status", "tempo_ms", "erro")},
        }, visitas))
    return lista


def situacoes(db: SiteDBManager) -> list[dict]:
    """Só a situação de agora, sem as 24 horas: é o que os alertas conferem a cada minuto."""
    return [site for site, _ in _com_visitas(db, agora_utc(), RECENTE)]


def resumo(db: SiteDBManager) -> list[dict]:
    agora = agora_utc()
    return [
        {
            **site,
            "disponibilidade_pct": _porcentagem(sum(bool(v["ok"]) for v in visitas), len(visitas)),
            "serie": _serie(visitas, agora),
        }
        for site, visitas in _com_visitas(db, agora, JANELA)
    ]


def _porcentagem(certas: int, visitas: int) -> Optional[float]:
    return round(100 * certas / visitas, 2) if visitas else None


def _segundos(momento: datetime) -> float:
    return momento.replace(tzinfo=timezone.utc).timestamp()


def quedas(db: SiteDBManager, dias: int) -> list[dict]:
    """As quedas de todos os sites, a mais recente primeiro."""
    agora = agora_utc()
    por_site: dict[int, list[dict]] = {}
    for v in db.falhas_desde(agora - timedelta(days=dias)):
        por_site.setdefault(v["site_id"], []).append(v)
    achadas = [
        {"id": str(s["id"]), "nome": s["nome"], **q}
        for s in db.listar() for q in _achar(por_site.get(s["id"], []), agora)
    ]
    return sorted(achadas, key=lambda q: q["inicio"], reverse=True)


def _achar(visitas: list[dict], agora: datetime) -> list[dict]:
    return _quedas.achar(
        ((_segundos(v["verificado_em"]), bool(v["ok"]), v["erro"]) for v in visitas), _segundos(agora)
    )


def historico(db: SiteDBManager, site_id: int, periodo: str) -> dict:
    """Um site num período. O último ponto é o que está em andamento."""
    agora = agora_utc()
    janela, passo = PERIODOS[periodo]
    fim = (int(_segundos(agora)) // passo + 1) * passo
    inicio = datetime.fromtimestamp(fim - janela, timezone.utc).replace(tzinfo=None)
    pontos = {p["ponto"]: p for p in db.pontos(site_id, inicio, passo)}
    visitas = sum(p["visitas"] for p in pontos.values())
    respostas = sum(p["respostas"] for p in pontos.values())
    primeira = min((p["primeira"] for p in pontos.values()), default=None)
    vazio = {"visitas": 0, "falhas": 0, "media": None, "maior": None}
    return {
        "passo_minutos": passo // 60,
        "disponibilidade_pct": _porcentagem(visitas - sum(p["falhas"] for p in pontos.values()), visitas),
        "media_ms": round(sum(p["soma"] or 0 for p in pontos.values()) / respostas, 1) if respostas else None,
        "menor_ms": min((p["menor"] for p in pontos.values() if p["menor"] is not None), default=None),
        "maior_ms": max((p["maior"] for p in pontos.values() if p["maior"] is not None), default=None),
        # Uma ou duas visitas a menos no começo são atraso, não falta de histórico.
        "leituras_desde": (
            _iso(primeira) if primeira and primeira > inicio + timedelta(seconds=max(2 * passo, 300)) else None
        ),
        "serie": [
            {
                "inicio": _iso(inicio + timedelta(seconds=i * passo)),
                "tempo_ms": None if p["media"] is None else round(p["media"]),
                "pico_ms": p["maior"], "visitas": p["visitas"], "falhas": p["falhas"],
            }
            for i in range(janela // passo) for p in [pontos.get(i, vazio)]
        ],
        "quedas": _achar(db.falhas_desde(inicio, site_id), agora),
    }
