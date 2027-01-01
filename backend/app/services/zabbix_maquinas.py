"""Computadores do Zabbix: sistema, disco, antivírus, atualizações e BitLocker.

Os valores vêm do modelo oficial "Windows by Zabbix agent active". O Zabbix só devolve o último
valor das últimas 24 horas: computador desligado há mais tempo aparece sem leitura, e sem
leitura não se afirma nada (campo `None`, sem pendência).
"""
from __future__ import annotations

import logging
import re
import threading
import time
from typing import Optional

from app.db.zabbix_vinculo_db import nome_curto
from app.services import zabbix
from app.services.zabbix import ZabbixIndisponivel, ZabbixRecusou

logger = logging.getLogger(__name__)

# Ler todas as máquinas leva de 5 a 20 s no Zabbix; os dados mudam de hora em hora.
CACHE_SEGUNDOS = 10 * 60
TIMEOUT_SEGUNDOS = 45

DIAS_SEM_ATUALIZACAO = 60
DISCO_CHEIO_PCT = 90
PRIMEIRO_BUILD_WINDOWS_11 = 22000

# Tipo no Patrimônio → grupo no Zabbix. Só os tipos cujo cadastro tem Host ou IP para comparar.
TIPOS_CONFERIDOS = {
    "Notebook": "PCs",
    "Desktop": "PCs",
    "Impressora": "Impressoras",
    "Access Point": "APs",
}

CHAVES = {
    "system.sw.os": "so",
    "vm.memory.size[total]": "memoria",
    "vfs.fs.dependent.size[C:,total]": "disco_total",
    "vfs.fs.dependent.size[C:,pused]": "disco_usado",
    "activation.license.status": "ativacao",
    "defender.rtp.enabled": "defender_tempo_real",
    "defender.av.enabled": "defender",
    "updates.security.days": "dias_atualizacao",
    'bitlocker.protection["C:"]': "bitlocker",
    "system.uptime": "ligado",
}
# Existe em todo computador com o modelo do Windows, mesmo desligado.
CHAVE_WINDOWS = "defender.rtp.enabled"

_cache: Optional[tuple[float, dict[str, dict]]] = None
_trava_cache = threading.Lock()


def _numero(valor: Optional[str]) -> Optional[float]:
    try:
        return float(valor) if valor is not None else None
    except ValueError:
        return None


def _sistema(texto: Optional[str]) -> tuple[Optional[str], Optional[int]]:
    """O Windows 11 ainda se apresenta como "Windows 10": quem diz a verdade é o número do build."""
    if not texto:
        return None, None
    builds = [int(b) for b in re.findall(r"\b(\d{5})\.\d", texto)]
    build = max(builds, default=None)
    nome = re.split(r"\s+\d{5}\.", texto, maxsplit=1)[0].strip()[:80]
    if build and build >= PRIMEIRO_BUILD_WINDOWS_11:
        nome = nome.replace("Windows 10", "Windows 11")
    return nome, build


def _montar(valores: dict[str, str], lido_em: Optional[float], outro_antivirus: Optional[str]) -> dict:
    sistema, _ = _sistema(valores.get("so"))
    memoria, total, usado, dias, ligado = (
        _numero(valores.get(c)) for c in ("memoria", "disco_total", "disco_usado", "dias_atualizacao", "ligado")
    )
    defender_leu = "defender_tempo_real" in valores
    defender = valores.get("defender_tempo_real") == "1" and valores.get("defender") != "0"
    antivirus = outro_antivirus or ("Windows Defender" if defender else None)
    # 0 = desprotegido, 1 = protegido, 2 = o Windows não informou.
    bitlocker = {"0": False, "1": True}.get(valores.get("bitlocker", ""))
    ativacao = valores.get("ativacao")

    regras = [
        ("sem_antivirus", defender_leu and antivirus is None),
        ("sem_atualizacao", dias is not None and dias > DIAS_SEM_ATUALIZACAO),
        ("windows_sem_suporte", bool(sistema and sistema.startswith("Windows 10"))),
        ("windows_nao_ativado", ativacao is not None and ativacao != "1"),
        ("sem_bitlocker", bitlocker is False),
        ("disco_cheio", usado is not None and usado > DISCO_CHEIO_PCT),
    ]
    return {
        "sistema": sistema,
        "memoria_gb": round(memoria / 2**30) if memoria else None,
        "disco_total_gb": round(total / 2**30) if total else None,
        "disco_usado_pct": round(usado) if usado is not None else None,
        "antivirus": antivirus,
        "dias_sem_atualizacao": int(dias) if dias is not None else None,
        "bitlocker": bitlocker,
        "ativado": ativacao == "1" if ativacao is not None else None,
        "ligado_desde": zabbix.hora(lido_em - ligado) if ligado and lido_em else None,
        "lido_em": zabbix.hora(lido_em) if lido_em else None,
        "pendencias": [codigo for codigo, vale in regras if vale],
    }


def _ler(hostids: Optional[list[str]] = None) -> dict[str, dict]:
    """`{hostid: máquina}`; `hostids` None = todas."""
    filtro = {"hostids": hostids} if hostids else {}
    with zabbix.abrir_cliente(TIMEOUT_SEGUNDOS) as cliente:
        itens = zabbix.chamar(cliente, "item.get", {
            "output": ["hostid", "key_", "lastvalue", "lastclock"],
            "filter": {"key_": list(CHAVES)},
            "monitored": True,
            **filtro,
        })
        antivirus = zabbix.antivirus_rodando(cliente, hostids)
    valores: dict[str, dict[str, str]] = {}
    leituras: dict[str, float] = {}
    windows = set()
    for i in itens:
        ident, chave = str(i.get("hostid")), i.get("key_")
        if chave == CHAVE_WINDOWS:
            windows.add(ident)
        momento = _numero(str(i.get("lastclock"))) or 0
        if chave not in CHAVES or not momento:
            continue
        valores.setdefault(ident, {})[CHAVES[chave]] = str(i.get("lastvalue"))
        leituras[ident] = max(leituras.get(ident, 0), momento)
    return {i: _montar(valores.get(i, {}), leituras.get(i), antivirus.get(i)) for i in windows}


def maquinas() -> dict[str, dict]:
    """Todos os computadores, relidos no máximo a cada 10 minutos."""
    global _cache
    if not zabbix.configurado():
        raise zabbix.ZabbixNaoConfigurado()
    with _trava_cache:
        if _cache is None or time.monotonic() - _cache[0] >= CACHE_SEGUNDOS:
            _cache = (time.monotonic(), _ler())
        return _cache[1]


def maquina(hostid: str) -> Optional[dict]:
    """Um computador, lido na hora. A ficha abre mesmo que esta leitura falhe."""
    try:
        return _ler([hostid]).get(hostid)
    except (ZabbixIndisponivel, ZabbixRecusou) as erro:
        logger.warning("Zabbix: leitura da máquina %s falhou (%s)", hostid, erro)
        return None


def _chaves(item: dict) -> set[tuple[str, str]]:
    """Como o cadastro se identifica no Zabbix: pelo host e, sem ele, pelo IP."""
    host = nome_curto(item.get("host"))
    if host:
        return {("host", host)}
    return {("ip", e.strip()) for e in (item.get("ip"), item.get("ip_snmp")) if e and e.strip()}


def _indexar(equipamentos: list[dict]) -> dict[tuple[str, str], list[dict]]:
    indice: dict[tuple[str, str], list[dict]] = {}
    for e in equipamentos:
        indice.setdefault(("host", nome_curto(e["nome"])), []).append(e)
        if e["ip"]:
            indice.setdefault(("ip", e["ip"]), []).append(e)
    return indice


def _candidatos(item: dict, indice: dict[tuple[str, str], list[dict]]) -> list[tuple[str, dict]]:
    achados = {e["id"]: (chave[0], e) for chave in _chaves(item) for e in indice.get(chave, [])}
    return list(achados.values())


def localizar(item: dict, equipamentos: list[dict]) -> tuple[Optional[str], Optional[dict]]:
    """Equipamento do Zabbix que corresponde ao cadastro.
    Mais de um candidato não vira palpite: devolve nenhum."""
    achados = _candidatos(item, _indexar(equipamentos))
    return achados[0] if len(achados) == 1 else (None, None)


def conferir(itens: list[dict], equipamentos: list[dict]) -> dict:
    """Diferenças entre o cadastro e o Zabbix. `itens` já vem só com os tipos de `TIPOS_CONFERIDOS`."""
    indice = _indexar(equipamentos)
    ligados: dict[str, list[dict]] = {}
    fora = []
    for item in itens:
        achados = _candidatos(item, indice)
        if len(achados) == 1:
            ligados.setdefault(achados[0][1]["id"], []).append(item)
            continue
        motivo = "ambiguo" if achados else "nao_encontrado" if _chaves(item) else "sem_identificacao"
        fora.append({**item, "motivo": motivo})
    return {
        "conferidos": sum(len(i) == 1 for i in ligados.values()),
        "sem_cadastro": [
            e for e in equipamentos if e["tipo"] in TIPOS_CONFERIDOS.values() and e["id"] not in ligados
        ],
        "fora_do_zabbix": fora,
        "repetidos": [
            {"equipamento": e, "itens": ligados[e["id"]]}
            for e in equipamentos if len(ligados.get(e["id"], [])) > 1
        ],
    }
