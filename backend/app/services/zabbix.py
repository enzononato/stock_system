"""Leitura do Zabbix: problemas abertos e equipamentos monitorados.

Só chama métodos de leitura (`*.get`) da API JSON-RPC (feito e conferido com o Zabbix 8.0).
Nada é gravado: a tela mostra a última leitura, refeita a cada 30 s enquanto alguém olha.
O token fica só no `.env` do servidor. O que vem de lá é tratado como dado não confiável.
"""
from __future__ import annotations

import logging
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from typing import Any, Optional

import httpx

from app.core.config import settings
from app.core.tempo import FUSO_BRASILIA
from app.db.link_internet_db import LinkInternetDBManager

logger = logging.getLogger(__name__)

# A leitura do último ping de todos os equipamentos leva alguns segundos com o cache do Zabbix frio.
TIMEOUT_SEGUNDOS = 15
CACHE_SEGUNDOS = 30
# Até aqui a última leitura ainda é mostrada enquanto a nova é feita por trás.
CACHE_VELHO_SEGUNDOS = 120
# Falha guardada por pouco tempo, para as telas abertas não esperarem o tempo limite uma a uma.
CACHE_FALHA_SEGUNDOS = 10
# Ping mais antigo que isto não diz como o equipamento está agora.
PING_VALIDO_SEGUNDOS = 15 * 60
LIMITE_PROBLEMAS = 5000

# Grupo em que o Zabbix põe tudo o que descobre sozinho: não diz o tipo do equipamento.
GRUPO_DESCOBERTOS = "Discovered hosts"
# Serviços do Windows que provam outro antivírus rodando (0 = rodando). Com ele, o Windows
# desliga o Defender sozinho, e o aviso "Defender desligado" do Zabbix é alarme falso.
SERVICOS_ANTIVIRUS = {
    'service.info["EPSecurityService"': "Bitdefender",
    'service.info["AVP': "Kaspersky",
    'service.info["mc-fw-host"': "McAfee",
}
# Começo dos avisos do próprio Defender ("Windows: Defender real-time protection is off").
AVISO_DEFENDER = "Windows: Defender "
TIPO_PADRAO = "Outros"

# Transporte HTTP alternativo (testes). None = rede de verdade.
_transporte: Optional[httpx.BaseTransport] = None
_cache: Optional[tuple[float, "dict | Exception"]] = None
_trava_cache = threading.Lock()
_relendo = threading.Lock()


class ZabbixNaoConfigurado(Exception):
    """ZABBIX_URL ou ZABBIX_TOKEN vazios."""


class ZabbixIndisponivel(Exception):
    """O Zabbix não respondeu ou devolveu algo inesperado."""


class ZabbixRecusou(Exception):
    """O Zabbix respondeu com erro (token inválido, vencido ou sem permissão)."""


def configurado() -> bool:
    return bool(settings.ZABBIX_URL.strip() and settings.ZABBIX_TOKEN.strip())


def chamar(cliente: httpx.Client, metodo: str, parametros: dict) -> list[dict]:
    try:
        resp = cliente.post("/api_jsonrpc.php", json={
            "jsonrpc": "2.0", "method": metodo, "params": parametros, "id": 1,
        })
        resp.raise_for_status()
        corpo = resp.json()
    except (httpx.HTTPError, ValueError) as erro:
        raise ZabbixIndisponivel(f"{metodo}: {type(erro).__name__}") from erro
    if not isinstance(corpo, dict):
        raise ZabbixIndisponivel(f"{metodo}: resposta inesperada")
    if "error" in corpo:
        raise ZabbixRecusou(metodo)
    resultado = corpo.get("result")
    if not isinstance(resultado, list):
        raise ZabbixIndisponivel(f"{metodo}: resposta inesperada")
    return [item for item in resultado if isinstance(item, dict)]


def _numero(valor: Any) -> float:
    try:
        return float(valor)
    except (TypeError, ValueError):
        return 0.0


def _ultimos_valores(cliente: httpx.Client, chave: str) -> dict[str, float]:
    """Último valor recente do item `chave` por equipamento. O ping é um complemento:
    se esta leitura falhar, a tela abre assim mesmo, sem a situação desses equipamentos."""
    try:
        itens = chamar(cliente, "item.get", {
            "output": ["hostid", "lastvalue", "lastclock"],
            "filter": {"key_": [chave]},
            "monitored": True,
        })
    except (ZabbixIndisponivel, ZabbixRecusou) as erro:
        logger.warning("Zabbix: leitura de %s falhou (%s)", chave, erro)
        return {}
    limite = time.time() - PING_VALIDO_SEGUNDOS
    return {
        str(i.get("hostid")): _numero(i.get("lastvalue"))
        for i in itens if _numero(i.get("lastclock")) >= limite
    }


def _tipo_e_local(grupos: list) -> tuple[str, Optional[str]]:
    """`PCs/JUAZEIRO` → ("PCs", "JUAZEIRO"); `Links` → ("Links", None)."""
    nomes = [
        g["name"] for g in grupos
        if isinstance(g, dict) and isinstance(g.get("name"), str) and g["name"] != GRUPO_DESCOBERTOS
    ]
    if not nomes:
        return TIPO_PADRAO, None
    escolhido = next((n for n in nomes if "/" in n), nomes[0])
    tipo, _, local = escolhido.partition("/")
    return tipo.strip() or TIPO_PADRAO, local.strip() or None


def _situacao(host: dict, interfaces: list[dict], ping: Optional[float]) -> str:
    if str(host.get("maintenance_status")) == "1":
        return "manutencao"
    if ping is not None:
        return "no_ar" if ping >= 1 else "fora"
    # 0 = desconhecido, 1 = responde, 2 = não responde (agente ativo; agente comum ou SNMP).
    sinais = {str(host.get("active_available"))} | {str(i.get("available")) for i in interfaces}
    if "1" in sinais:
        return "no_ar"
    return "fora" if "2" in sinais else "sem_dados"


def _equipamento(host: dict, ping: dict[str, float], latencia: dict[str, float]) -> dict:
    ident = str(host.get("hostid"))
    interfaces = [i for i in host.get("interfaces") or [] if isinstance(i, dict)]
    principal = next((i for i in interfaces if str(i.get("main")) == "1"), interfaces[0] if interfaces else {})
    endereco = principal.get("ip") if str(principal.get("useip")) == "1" else principal.get("dns")
    tipo, local = _tipo_e_local(host.get("hostgroups") or [])
    situacao = _situacao(host, interfaces, ping.get(ident))
    segundos = latencia.get(ident)
    return {
        "id": ident,
        "nome": str(host.get("name") or host.get("host") or ident),
        "tipo": tipo,
        "local": local,
        "ip": endereco or None,
        "situacao": situacao,
        "latencia_ms": round(segundos * 1000, 1) if segundos and situacao == "no_ar" else None,
        "problemas": 0,
    }


def hora(clock: Any) -> str:
    return datetime.fromtimestamp(_numero(clock), FUSO_BRASILIA).isoformat()


def abrir_cliente(timeout: float = TIMEOUT_SEGUNDOS) -> httpx.Client:
    return httpx.Client(
        base_url=settings.ZABBIX_URL.strip().rstrip("/"),
        headers={"Authorization": f"Bearer {settings.ZABBIX_TOKEN.strip()}"},
        timeout=timeout,
        verify=settings.ZABBIX_VERIFY_TLS,
        transport=_transporte,
    )


def antivirus_rodando(cliente: httpx.Client, hostids: Optional[list[str]] = None) -> dict[str, str]:
    """`{hostid: antivírus}` de quem tem outro antivírus além do Defender. Complemento, como o ping."""
    try:
        itens = chamar(cliente, "item.get", {
            "output": ["hostid", "key_", "lastvalue", "lastclock"],
            "search": {"key_": list(SERVICOS_ANTIVIRUS)},
            "searchByAny": True,
            "startSearch": True,
            "monitored": True,
            **({"hostids": hostids} if hostids else {}),
        })
    except (ZabbixIndisponivel, ZabbixRecusou) as erro:
        logger.warning("Zabbix: leitura dos antivírus falhou (%s)", erro)
        return {}
    return {
        str(i.get("hostid")): nome
        for i in itens for inicio, nome in SERVICOS_ANTIVIRUS.items()
        if str(i.get("key_")).startswith(inicio) and _numero(i.get("lastclock")) and str(i.get("lastvalue")) == "0"
    }


def _ler() -> dict:
    with abrir_cliente() as cliente, ThreadPoolExecutor(max_workers=4) as tarefas:
        pedido_ping = tarefas.submit(_ultimos_valores, cliente, "icmpping")
        pedido_latencia = tarefas.submit(_ultimos_valores, cliente, "icmppingsec")
        pedido_hosts = tarefas.submit(chamar, cliente, "host.get", {
            "output": ["hostid", "host", "name", "maintenance_status", "active_available"],
            "selectHostGroups": ["name"],
            "selectInterfaces": ["ip", "dns", "useip", "main", "available"],
            "monitored_hosts": True,
        })
        pedido_problemas = tarefas.submit(chamar, cliente, "problem.get", {
            "output": ["eventid", "objectid", "name", "severity", "clock", "acknowledged"],
            "selectTags": ["tag", "value"],
            "suppressed": False,
            "sortfield": ["eventid"],
            "sortorder": "DESC",
            "limit": LIMITE_PROBLEMAS,
        })
        hosts = pedido_hosts.result()
        abertos = pedido_problemas.result()
        # O problema não diz o equipamento. `monitored` deixa de fora o que foi desativado no
        # Zabbix e ficou aberto para sempre (a tela de problemas do Zabbix faz o mesmo).
        gatilhos = chamar(cliente, "trigger.get", {
            "output": ["triggerid"],
            "triggerids": sorted({str(p.get("objectid")) for p in abertos}),
            "selectHosts": ["hostid"],
            "monitored": True,
        }) if abertos else []
        equipamentos = {
            e["id"]: e
            for e in (_equipamento(h, pedido_ping.result(), pedido_latencia.result()) for h in hosts)
        }

        host_do_gatilho = {
            str(g.get("triggerid")): str(h.get("hostid"))
            for g in gatilhos for h in (g.get("hosts") or [])[:1] if isinstance(h, dict)
        }
        # Procurar o antivírus em todas as máquinas pesa no Zabbix: só nas que avisam do Defender.
        com_aviso = {
            host_do_gatilho.get(str(p.get("objectid")))
            for p in abertos if str(p.get("name")).startswith(AVISO_DEFENDER)
        } - {None}
        antivirus = antivirus_rodando(cliente, sorted(com_aviso)) if com_aviso else {}

    problemas = []
    for p in abertos:
        equipamento = equipamentos.get(host_do_gatilho.get(str(p.get("objectid")), ""))
        if equipamento is None:
            continue
        equipamento["problemas"] += 1
        nome = str(p.get("name") or "Problema sem nome")
        outro_antivirus = antivirus.get(equipamento["id"]) if nome.startswith(AVISO_DEFENDER) else None
        problemas.append({
            "id": str(p.get("eventid")),
            "nome": nome,
            "severidade": min(5, max(0, int(_numero(p.get("severity"))))),
            # Marca dos modelos oficiais do Zabbix para antivírus, firewall e atualizações.
            "seguranca": not outro_antivirus and {"tag": "scope", "value": "security"} in (p.get("tags") or []),
            "outro_antivirus": outro_antivirus,
            "reconhecido": str(p.get("acknowledged")) == "1",
            "desde": hora(p.get("clock")),
            "equipamento": {k: equipamento[k] for k in ("id", "nome", "tipo", "local")},
        })
    # Ordenação estável: dentro da mesma gravidade continua do mais novo ao mais antigo.
    problemas.sort(key=lambda p: -p["severidade"])
    return {
        "lido_em": hora(time.time()),
        "problemas": problemas,
        "equipamentos": sorted(equipamentos.values(), key=lambda e: (e["tipo"], e["local"] or "", e["nome"])),
    }


def _ler_e_guardar() -> dict:
    global _cache
    try:
        dados = _ler()
    except (ZabbixIndisponivel, ZabbixRecusou) as erro:
        logger.warning("Zabbix: %s (%s)", type(erro).__name__, erro)
        _cache = (time.monotonic(), erro)
        raise
    _cache = (time.monotonic(), dados)
    return dados


def _reler_por_tras() -> None:
    """Uma releitura por vez, sem segurar quem abriu a tela."""
    if not _relendo.acquire(blocking=False):
        return

    def _reler() -> None:
        try:
            _ler_e_guardar()
        except (ZabbixIndisponivel, ZabbixRecusou):
            pass  # já guardada: a próxima leitura mostra a falha
        except Exception:
            logger.exception("Falha inesperada ao reler o Zabbix.")
        finally:
            _relendo.release()

    try:
        threading.Thread(target=_reler, name="zabbix-releitura", daemon=True).start()
    except RuntimeError:
        _relendo.release()


def resumo() -> dict:
    """Problemas e equipamentos, sem os links que a TI tirou da lista."""
    dados = leitura()
    fora = {link["id"] for link in LinkInternetDBManager().fora_da_lista()}
    if not fora:
        return dados
    return {
        **dados,
        "equipamentos": [e for e in dados["equipamentos"] if e["id"] not in fora],
        "problemas": [p for p in dados["problemas"] if p["equipamento"]["id"] not in fora],
    }


def leitura() -> dict:
    """Tudo o que o Zabbix diz agora, reaproveitado entre todas as telas abertas.

    Até 30 s a leitura vale como está. Daí até 2 minutos ela ainda é entregue na hora, e uma nova
    é feita por trás (ler tudo leva alguns segundos). Mais velha que isso, a tela espera a nova.
    """
    if not configurado():
        raise ZabbixNaoConfigurado()
    with _trava_cache:
        if _cache is not None:
            momento, valor = _cache
            idade = time.monotonic() - momento
            if isinstance(valor, Exception):
                if idade < CACHE_FALHA_SEGUNDOS:
                    raise type(valor)(*valor.args)
            elif idade < CACHE_VELHO_SEGUNDOS:
                if idade >= CACHE_SEGUNDOS:
                    _reler_por_tras()
                return valor
        return _ler_e_guardar()


def nivel_do_problema(severidade: int, niveis: list[dict]) -> Optional[dict]:
    """Nível de maior `severidade_min` que não passa da gravidade do problema."""
    cobrem = [n for n in niveis if n["severidade_min"] <= severidade]
    return max(cobrem, key=lambda n: n["severidade_min"], default=None)
