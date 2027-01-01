"""Séries do Zabbix para os gráficos: processador, memória, rede e resposta ao ping, e as quedas.

Até 24 horas vêm das leituras (`history`); 7 e 30 dias, das médias por hora (`trend`), que o
Zabbix guarda por um ano. Só leitura, como o resto do módulo.
"""
from __future__ import annotations

import threading
import time
from collections import Counter
from datetime import datetime, timedelta
from typing import Callable, Optional

from app.core.tempo import FUSO_BRASILIA
from app.services import zabbix
from app.services.zabbix_servidores import CPU, MEMORIA
from app.services.zabbix_servidores import TIPOS as TIPOS_SERVIDOR

HORA = 3600
# período: (janela, passo) em segundos.
PERIODOS = {
    "1h": (HORA, 60), "6h": (6 * HORA, 300), "24h": (24 * HORA, 900),
    "7d": (7 * 24 * HORA, HORA), "30d": (30 * 24 * HORA, 6 * HORA),
}
GRUPOS = {"servidores": TIPOS_SERVIDOR, "links": ("Links",)}
# Reler antes de meio ponto não muda o gráfico e pesa no Zabbix.
CACHE_MINIMO_SEGUNDOS, CACHE_MAXIMO_SEGUNDOS = 60, 600
CACHE_QUEDAS_SEGUNDOS = 300
LIMITE_VALORES = 400_000
ENTRADA, SAIDA = "net.if.in[", "net.if.out["
NOMES_QUEDA = ("sem resposta ao ping", "Unavailable by ICMP ping")
MAIORES_QUEDAS = 10

_cache: dict[tuple, tuple[float, dict]] = {}
# Uma trava por leitura: a de 30 dias demora e não pode segurar a de 1 hora.
_travas: dict[tuple, threading.Lock] = {}


def guardado(chave: tuple, validade: int, ler: Callable[[], dict]) -> dict:
    """As chaves são grupo (ou link) e período, ou dias: poucas e fixas."""
    with _travas.setdefault(chave, threading.Lock()):
        if chave not in _cache or time.monotonic() - _cache[chave][0] >= validade:
            _cache[chave] = (time.monotonic(), ler())
        return _cache[chave][1]


def _medida(item: dict) -> Optional[tuple[str, float]]:
    """Nome da medida e por quanto multiplicar o valor; `None` = item que não vai para gráfico."""
    chave = str(item.get("key_"))
    if chave == CPU:
        return "cpu_pct", 1
    if chave in MEMORIA:
        return "memoria_pct", 1
    if chave == "icmppingsec":
        return "resposta_ms", 1000
    if chave == "icmppingloss":
        return "sem_resposta_pct", 1
    if item.get("units") == "bps" and chave.startswith((ENTRADA, SAIDA)):
        return ("entrada_mbps" if chave.startswith(ENTRADA) else "saida_mbps"), 1e-6
    return None


def _placa(item: dict) -> str:
    return str(item["key_"]).split("[", 1)[1]


def _ler_pontos(cliente, itens: list[dict], inicio: int, passo: int, total: int) -> dict[str, dict[int, list[float]]]:
    """`{itemid: {ponto: valores}}`."""
    pontos: dict[str, dict[int, list[float]]] = {}
    if passo >= HORA:
        lidos = zabbix.chamar(cliente, "trend.get", {
            "output": ["itemid", "clock", "value_avg"], "itemids": [i["itemid"] for i in itens],
            "time_from": inicio, "limit": LIMITE_VALORES,
        })
        campo = "value_avg"
    else:
        lidos, campo = [], "value"
        for tipo in (0, 3):  # 0 = decimal, 3 = inteiro
            ids = [i["itemid"] for i in itens if str(i.get("value_type")) == str(tipo)]
            if ids:
                lidos += zabbix.chamar(cliente, "history.get", {
                    "output": ["itemid", "clock", "value"], "history": tipo, "itemids": ids,
                    "time_from": inicio, "limit": LIMITE_VALORES,
                })
    for lido in lidos:
        try:
            ponto, valor = (int(lido["clock"]) - inicio) // passo, float(lido[campo])
        except (KeyError, TypeError, ValueError):
            continue
        if 0 <= ponto < total:
            pontos.setdefault(str(lido.get("itemid")), {}).setdefault(ponto, []).append(valor)
    return pontos


def _ler(equipamentos: list[dict], periodo: str) -> dict:
    janela, passo = PERIODOS[periodo]
    total = janela // passo
    # A média da hora só existe quando ela termina; as leituras vão até agora.
    fim = int(time.time()) // HORA * HORA if passo >= HORA else (int(time.time()) // passo + 1) * passo
    inicio = fim - janela
    resultado = {
        "passo_minutos": passo // 60,
        "momentos": [zabbix.hora(inicio + p * passo) for p in range(total)],
        "equipamentos": [],
    }
    if not equipamentos:
        return resultado
    with zabbix.abrir_cliente() as cliente:
        itens = zabbix.chamar(cliente, "item.get", {
            "output": ["itemid", "hostid", "key_", "value_type", "units"],
            "hostids": [e["id"] for e in equipamentos],
            "search": {"key_": [CPU, *MEMORIA, ENTRADA, SAIDA, "icmppingsec", "icmppingloss"]},
            "searchByAny": True, "startSearch": True, "monitored": True,
        })
        itens = [i for i in itens if _medida(i)]
        pontos = _ler_pontos(cliente, itens, inicio, passo, total) if itens else {}

    # Uma máquina tem placas virtuais e desligadas: vale a que mais trafegou no período.
    trafego: dict[str, Counter] = {}
    for i in itens:
        if i.get("units") == "bps":
            soma = sum(sum(v) for v in pontos.get(i["itemid"], {}).values())
            trafego.setdefault(i["hostid"], Counter())[_placa(i)] += soma

    medidas: dict[str, dict[str, list]] = {e["id"]: {} for e in equipamentos}
    for i in itens:
        if i.get("units") == "bps" and trafego[i["hostid"]].most_common(1)[0][0] != _placa(i):
            continue
        nome, fator = _medida(i)
        do_item = pontos.get(i["itemid"], {})
        if nome == "resposta_ms":
            # Sem resposta, o Zabbix grava tempo 0: não é um equipamento rápido.
            do_item = {p: [v for v in valores if v > 0] for p, valores in do_item.items()}
        serie = [
            round(fator * sum(v) / len(v), 2 if nome.endswith("mbps") else 1) if (v := do_item.get(p)) else None
            for p in range(total)
        ]
        if any(v is not None for v in serie):
            medidas[i["hostid"]][nome] = serie
    resultado["equipamentos"] = [{"equipamento": e, "medidas": medidas[e["id"]]} for e in equipamentos]
    return resultado


def do_grupo(grupo: str, periodo: str) -> dict:
    equipamentos = [e for e in zabbix.resumo()["equipamentos"] if e["tipo"] in GRUPOS[grupo]]
    validade = min(CACHE_MAXIMO_SEGUNDOS, max(CACHE_MINIMO_SEGUNDOS, PERIODOS[periodo][1] // 2))
    return guardado((grupo, periodo), validade, lambda: _ler(equipamentos, periodo))


def do_equipamento(equipamento: Optional[dict], periodo: str) -> dict:
    return _ler([equipamento] if equipamento else [], periodo)


def _ler_quedas(equipamentos: list[dict], dias: int) -> dict:
    # Computador desligado é rotina, não queda.
    conhecidos = {e["id"]: e for e in equipamentos if e["tipo"] != "PCs"}
    agora = int(time.time())
    hoje = datetime.fromtimestamp(agora, FUSO_BRASILIA).replace(hour=0, minute=0, second=0, microsecond=0)
    inicio = hoje - timedelta(days=dias - 1)
    with zabbix.abrir_cliente() as cliente:
        eventos = zabbix.chamar(cliente, "event.get", {
            "output": ["eventid", "clock", "r_eventid"], "selectHosts": ["hostid"],
            "source": 0, "object": 0, "value": 1, "search": {"name": list(NOMES_QUEDA)}, "searchByAny": True,
            "time_from": int(inicio.timestamp()), "limit": LIMITE_VALORES,
        })
        quedas = []
        for e in eventos:
            hosts = e.get("hosts") or [{}]
            if str(hosts[0].get("hostid")) in conhecidos:
                quedas.append((str(hosts[0]["hostid"]), int(e["clock"]), str(e.get("r_eventid"))))
        fins = {}
        ids = [fim for _, _, fim in quedas if fim not in ("0", "None")]
        if ids:
            fins = {
                str(f.get("eventid")): int(f["clock"])
                for f in zabbix.chamar(cliente, "event.get", {"output": ["eventid", "clock"], "eventids": ids})
            }
    por_dia: Counter = Counter()
    vezes: Counter = Counter()
    segundos: Counter = Counter()
    for hostid, clock, fim in quedas:
        por_dia[datetime.fromtimestamp(clock, FUSO_BRASILIA).date()] += 1
        vezes[hostid] += 1
        segundos[hostid] += max(0, fins.get(fim, agora) - clock)
    ordem = sorted(vezes, key=lambda h: (-vezes[h], -segundos[h], conhecidos[h]["nome"]))
    datas = [(inicio + timedelta(days=d)).date() for d in range(dias)]
    return {
        "por_dia": [{"dia": d, "quedas": por_dia[d]} for d in datas],
        "equipamentos": [
            {"equipamento": conhecidos[h], "quedas": vezes[h], "minutos_fora": segundos[h] // 60}
            for h in ordem[:MAIORES_QUEDAS]
        ],
    }


def quedas(dias: int) -> dict:
    equipamentos = zabbix.resumo()["equipamentos"]
    return guardado(("quedas", dias), CACHE_QUEDAS_SEGUNDOS, lambda: _ler_quedas(equipamentos, dias))
