"""Uso agora de processador, memória e discos dos servidores e máquinas virtuais, pelo Zabbix."""
from __future__ import annotations

import re
import threading
import time
from typing import Any, Optional

from app.services import zabbix

CACHE_SEGUNDOS = 60
# Leitura mais antiga que isto não diz como o servidor está agora.
VALIDADE_SEGUNDOS = 15 * 60
TIPOS = ("Servidores", "Maquinas virtuais", "Zabbix servers")
CPU = "system.cpu.util"
# O modelo do Windows usa o primeiro nome; o do Linux, o segundo.
MEMORIA = ("vm.memory.size[pused]", "vm.memory.utilization")
# `vfs.fs.dependent.size[C:,pused]` (Windows) ou `vfs.fs.dependent.size[/,pused]` (Linux).
DISCO = re.compile(r"^vfs\.fs\.(?:dependent\.)?size\[(.+),pused\]$")

_cache: Optional[tuple[float, list[dict]]] = None
_trava_cache = threading.Lock()


def _pct(valor: Any) -> Optional[int]:
    try:
        numero = float(valor)
    except (TypeError, ValueError):
        return None
    return round(min(100.0, max(0.0, numero))) if numero == numero else None


def _ler(equipamentos: list[dict]) -> list[dict]:
    alvos = [e for e in equipamentos if e["tipo"] in TIPOS]
    if not alvos:
        return []
    with zabbix.abrir_cliente() as cliente:
        itens = zabbix.chamar(cliente, "item.get", {
            "output": ["hostid", "key_", "lastvalue", "lastclock"],
            "hostids": [e["id"] for e in alvos],
            "search": {"key_": [CPU, *MEMORIA, "vfs.fs."]},
            "searchByAny": True,
            "startSearch": True,
            "monitored": True,
        })
    limite = time.time() - VALIDADE_SEGUNDOS
    uso = {e["id"]: {"cpu_pct": None, "memoria_pct": None, "discos": []} for e in alvos}
    for i in itens:
        dados, chave = uso.get(str(i.get("hostid"))), str(i.get("key_"))
        valor = _pct(i.get("lastvalue"))
        if dados is None or valor is None or _segundos(i.get("lastclock")) < limite:
            continue
        disco = DISCO.match(chave)
        if chave == CPU:
            dados["cpu_pct"] = valor
        elif chave in MEMORIA:
            dados["memoria_pct"] = valor
        elif disco:
            dados["discos"].append({"nome": disco.group(1), "usado_pct": valor})
    for dados in uso.values():
        dados["discos"].sort(key=lambda d: (-d["usado_pct"], d["nome"]))
    return [{"equipamento": e, **uso[e["id"]]} for e in alvos]


def _segundos(clock: Any) -> float:
    try:
        return float(clock)
    except (TypeError, ValueError):
        return 0.0


def servidores() -> list[dict]:
    global _cache
    equipamentos = zabbix.resumo()["equipamentos"]
    with _trava_cache:
        if _cache is None or time.monotonic() - _cache[0] >= CACHE_SEGUNDOS:
            _cache = (time.monotonic(), _ler(equipamentos))
        return _cache[1]
