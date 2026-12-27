"""Links de internet pelo ping do Zabbix: disponibilidade, latência e quedas, nas últimas 24 horas ou por período.

Tudo sai das leituras de cada minuto (`history`), que o Zabbix guarda por 31 dias. As médias por
hora (`trend`) não servem aqui: sem resposta, o Zabbix grava tempo 0, e o 0 entra na média delas.
"""
from __future__ import annotations

import time
from typing import Optional

from app.services import quedas as _quedas
from app.services import zabbix
from app.services.zabbix_graficos import HORA, NOMES_QUEDA, guardado

CACHE_SEGUNDOS = 60
CACHE_QUEDAS_SEGUNDOS = 300
# período: (janela, passo) em segundos.
PERIODOS = {
    "1h": (HORA, 60), "6h": (6 * HORA, 300), "24h": (24 * HORA, 900),
    "3d": (3 * 24 * HORA, HORA), "7d": (7 * 24 * HORA, HORA),
}
PING, LATENCIA, PERDA = "icmpping", "icmppingsec", "icmppingloss"
# history 3 = inteiro (respondeu ou não); 0 = decimal (tempo e perda).
TIPOS = {PING: 3, LATENCIA: 0, PERDA: 0}
# 7 dias de ping a cada minuto dão 10 mil valores por link e medida.
LIMITE_VALORES = 1_000_000


def _ms(segundos: Optional[float]) -> Optional[float]:
    return None if segundos is None else round(1000 * segundos, 1)


def _media(valores: list[float]) -> Optional[float]:
    return sum(valores) / len(valores) if valores else None


def _leituras(cliente, hostids: list[str], chaves: tuple[str, ...], inicio: int) -> dict[tuple[str, str], list]:
    """`{(hostid, chave): [(clock, valor)]}`."""
    itens = zabbix.chamar(cliente, "item.get", {
        "output": ["itemid", "hostid", "key_"], "hostids": hostids, "filter": {"key_": list(chaves)},
    })
    dono = {str(i.get("itemid")): (str(i.get("hostid")), i.get("key_")) for i in itens}
    lidas: dict[tuple[str, str], list] = {}
    for tipo in (3, 0):
        ids = [i for i, (_, chave) in dono.items() if TIPOS.get(chave) == tipo]
        if not ids:
            continue
        for h in zabbix.chamar(cliente, "history.get", {
            "output": ["itemid", "clock", "value"], "history": tipo, "itemids": ids,
            "time_from": inicio, "limit": LIMITE_VALORES,
        }):
            quem = dono.get(str(h.get("itemid")))
            if quem:
                lidas.setdefault(quem, []).append((int(h.get("clock") or 0), float(h.get("value") or 0)))
    return lidas


def _resumir(lidas: dict[tuple[str, str], list], hostid: str, inicio: int, passo: int, total: int) -> dict:
    def por_ponto(chave: str) -> list[list[float]]:
        pontos: list[list[float]] = [[] for _ in range(total)]
        for clock, valor in lidas.get((hostid, chave), []):
            if 0 <= (ponto := (clock - inicio) // passo) < total:
                pontos[ponto].append(valor)
        return pontos

    pings = por_ponto(PING)
    # Sem resposta, o Zabbix grava tempo 0: não é um link rápido.
    tempos = [[v for v in ponto if v > 0] for ponto in por_ponto(LATENCIA)]
    visitas = [v for ponto in pings for v in ponto]
    respostas = [v for ponto in tempos for v in ponto]
    perda = _media([v for _, v in lidas.get((hostid, PERDA), [])])
    respondeu = _media([float(v >= 1) for v in visitas])
    primeira = min((clock for clock, _ in lidas.get((hostid, PING), [])), default=None)
    return {
        "disponibilidade_pct": None if respondeu is None else round(100 * respondeu, 2),
        "perda_pct": None if perda is None else round(perda, 2),
        "media_ms": _ms(_media(respostas)),
        "menor_ms": _ms(min(respostas, default=None)),
        "maior_ms": _ms(max(respostas, default=None)),
        # Uma ou duas leituras a menos no começo são atraso, não falta de histórico.
        "leituras_desde": zabbix.hora(primeira) if primeira and primeira > inicio + max(2 * passo, 300) else None,
        "serie": [
            {
                "inicio": zabbix.hora(inicio + p * passo),
                "tempo_ms": _ms(_media(tempos[p])),
                "pico_ms": _ms(max(tempos[p], default=None)),
                "visitas": len(pings[p]),
                "falhas": sum(v < 1 for v in pings[p]),
            }
            for p in range(total)
        ],
    }


def _janela(periodo: str) -> tuple[int, int, int]:
    """Começo, passo e quantidade de pontos; o último ponto é o que está em andamento."""
    janela, passo = PERIODOS[periodo]
    return (int(time.time()) // passo + 1) * passo - janela, passo, janela // passo


def _ler_mudancas(cliente, hostids: list[str]) -> dict[str, tuple[bool, str]]:
    """`{hostid: (fora do ar, desde quando)}`, de quem já mudou alguma vez."""
    gatilhos = zabbix.chamar(cliente, "trigger.get", {
        "output": ["value", "lastchange"], "selectHosts": ["hostid"], "hostids": hostids,
        "search": {"description": list(NOMES_QUEDA)}, "searchByAny": True,
    })
    return {
        str(g["hosts"][0].get("hostid")): (str(g.get("value")) == "1", zabbix.hora(g["lastchange"]))
        for g in gatilhos if g.get("hosts") and int(g.get("lastchange") or 0)
    }


def _ler_dia(hostids: list[str]) -> dict:
    if not hostids:
        return {}
    inicio, passo, total = _janela("24h")
    with zabbix.abrir_cliente() as cliente:
        lidas = _leituras(cliente, hostids, (PING, LATENCIA), inicio)
        mudancas = _ler_mudancas(cliente, hostids)
    return {h: {**_resumir(lidas, h, inicio, passo, total), "mudanca": mudancas.get(h)} for h in hostids}


def _links() -> list[dict]:
    return [e for e in zabbix.resumo()["equipamentos"] if e["tipo"] == "Links"]


def localizar(link_id: str) -> Optional[dict]:
    return next((e for e in _links() if e["id"] == link_id), None)


def links() -> list[dict]:
    equipamentos = _links()
    # Os ids fazem parte da chave: o link que volta à lista aparece na hora.
    ids = [e["id"] for e in equipamentos]
    lidos = guardado(("links do dia", *ids), CACHE_SEGUNDOS, lambda: _ler_dia(ids))
    resultado = []
    # A situação de agora vem do resumo, que é relido antes das 24 horas.
    for e in equipamentos:
        if e["id"] not in lidos:
            continue
        fora, desde = lidos[e["id"]]["mudanca"] or (None, None)
        # O gatilho espera três falhas seguidas; enquanto discorda da situação, a data dele é a da mudança anterior.
        resultado.append({**lidos[e["id"]], "equipamento": e, "desde": desde if fora == (e["situacao"] == "fora") else None})
    return resultado


def _achar_quedas(lidas: dict[tuple[str, str], list], hostid: str) -> list[dict]:
    pings = sorted(lidas.get((hostid, PING), []))
    return _quedas.achar(((clock, valor >= 1, None) for clock, valor in pings), time.time())


def quedas(dias: int) -> list[dict]:
    """As quedas de todos os links, a mais recente primeiro."""
    nomes = {e["id"]: e["nome"] for e in _links()}

    def ler() -> dict[str, list[dict]]:
        if not nomes:
            return {}
        with zabbix.abrir_cliente() as cliente:
            lidas = _leituras(cliente, list(nomes), (PING,), int(time.time()) - 24 * HORA * dias)
        return {i: _achar_quedas(lidas, i) for i in nomes}

    lidas = guardado(("quedas dos links", dias, *nomes), CACHE_QUEDAS_SEGUNDOS, ler)
    achadas = [{"id": i, "nome": nome, **q} for i, nome in nomes.items() for q in lidas.get(i, [])]
    return sorted(achadas, key=lambda q: q["inicio"], reverse=True)


def historico(link_id: str, periodo: str) -> Optional[dict]:
    """Um link num período; `None` = não é um link do Zabbix."""
    link = localizar(link_id)
    if link is None:
        return None

    def ler() -> dict:
        inicio, passo, total = _janela(periodo)
        with zabbix.abrir_cliente() as cliente:
            lidas = _leituras(cliente, [link_id], (PING, LATENCIA, PERDA), inicio)
        return {
            "passo_minutos": passo // 60,
            **_resumir(lidas, link_id, inicio, passo, total),
            "quedas": _achar_quedas(lidas, link_id),
        }

    return {"equipamento": link, **guardado(("link", link_id, periodo), CACHE_SEGUNDOS, ler)}
