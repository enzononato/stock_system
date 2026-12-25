"""Links de internet nas últimas 24 horas: disponibilidade, resposta e quedas, pelo ping do Zabbix."""
from __future__ import annotations

import threading
import time
from typing import Optional

from app.services import zabbix

CACHE_SEGUNDOS = 60
JANELA_SEGUNDOS = 24 * 3600
PONTO_SEGUNDOS = 15 * 60
# 24 h de ping a cada minuto dão 1.440 valores por link.
LIMITE_VALORES = 200_000

_cache: Optional[tuple[float, list[dict]]] = None
_trava_cache = threading.Lock()


def _ler(equipamentos: list[dict]) -> list[dict]:
    links = [e for e in equipamentos if e["tipo"] == "Links"]
    if not links:
        return []
    inicio = int(time.time()) - JANELA_SEGUNDOS
    with zabbix.abrir_cliente() as cliente:
        itens = zabbix.chamar(cliente, "item.get", {
            "output": ["itemid", "hostid", "key_"],
            "hostids": [e["id"] for e in links],
            "filter": {"key_": ["icmpping", "icmppingsec"]},
        })
        dono = {str(i.get("itemid")): (str(i.get("hostid")), i.get("key_")) for i in itens}
        valores: dict[tuple[str, str], dict[int, list[float]]] = {}
        # history 3 = inteiro (respondeu ou não); 0 = decimal (tempo de resposta).
        for chave, tipo in (("icmpping", 3), ("icmppingsec", 0)):
            ids = [i for i, (_, k) in dono.items() if k == chave]
            if not ids:
                continue
            for h in zabbix.chamar(cliente, "history.get", {
                "output": ["itemid", "clock", "value"], "history": tipo, "itemids": ids,
                "time_from": inicio, "limit": LIMITE_VALORES,
            }):
                quem = dono.get(str(h.get("itemid")))
                ponto = int((float(h.get("clock") or 0) - inicio) // PONTO_SEGUNDOS)
                if quem and 0 <= ponto <= JANELA_SEGUNDOS // PONTO_SEGUNDOS:
                    ponto = min(ponto, JANELA_SEGUNDOS // PONTO_SEGUNDOS - 1)
                    valores.setdefault(quem, {}).setdefault(ponto, []).append(float(h.get("value") or 0))

    resultado = []
    for e in links:
        pings = valores.get((e["id"], "icmpping"), {})
        tempos = valores.get((e["id"], "icmppingsec"), {})
        todos = [v for p in pings.values() for v in p]
        serie = []
        for p in range(JANELA_SEGUNDOS // PONTO_SEGUNDOS):
            # Sem resposta, o Zabbix grava tempo 0: não é um link rápido.
            respostas = [v for v in tempos.get(p, []) if v > 0]
            serie.append({
                "inicio": zabbix.hora(inicio + p * PONTO_SEGUNDOS),
                "tempo_ms": round(1000 * sum(respostas) / len(respostas), 1) if respostas else None,
                "visitas": len(pings.get(p, [])),
                "falhas": sum(v < 1 for v in pings.get(p, [])),
            })
        resultado.append({
            "equipamento": e,
            "disponibilidade_pct": round(100 * sum(v >= 1 for v in todos) / len(todos), 2) if todos else None,
            "serie": serie,
        })
    return resultado


def links() -> list[dict]:
    global _cache
    equipamentos = zabbix.resumo()["equipamentos"]
    with _trava_cache:
        if _cache is None or time.monotonic() - _cache[0] >= CACHE_SEGUNDOS:
            _cache = (time.monotonic(), _ler(equipamentos))
        lidos = _cache[1]
    # A situação de agora vem do resumo, que é relido antes das 24 horas.
    agora = {e["id"]: e for e in equipamentos}
    return [{**link, "equipamento": agora.get(link["equipamento"]["id"], link["equipamento"])} for link in lidos]
