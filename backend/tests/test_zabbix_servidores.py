"""Processador, memória e discos dos servidores, pelo Zabbix."""
import json
import time

import httpx
import pytest

pytestmark = pytest.mark.integration


@pytest.fixture
def zabbix(monkeypatch):
    from app.services import zabbix as servico
    from app.services import zabbix_servidores

    agora = int(time.time())
    hosts = [
        {"hostid": i, "host": n, "name": n, "maintenance_status": "0", "active_available": "1",
         "hostgroups": [{"name": g}], "interfaces": []}
        for i, n, g in [("1", "SRV-ERP", "Servidores"), ("2", "VM-WEB", "Maquinas virtuais"), ("3", "PC-1", "PCs/JUAZEIRO")]
    ]
    itens = [
        ("1", "system.cpu.util", "12.4", 60),
        ("1", "vm.memory.size[pused]", "81.6", 60),
        ("1", "vfs.fs.dependent.size[C:,pused]", "40.2", 60),
        ("1", "vfs.fs.dependent.size[D:,pused]", "93.7", 60),
        ("1", "vfs.fs.dependent.size[C:,total]", "500000", 60),
        ("2", "system.cpu.util", "99", 7200),
        ("2", "vm.memory.utilization", "lixo", 60),
    ]
    pedidos = []

    def responder(request: httpx.Request) -> httpx.Response:
        corpo = json.loads(request.content)
        metodo, p = corpo["method"], corpo["params"]
        pedidos.append(metodo)
        r = hosts if metodo == "host.get" else []
        if metodo == "item.get" and "hostids" in p:
            assert sorted(p["hostids"]) == ["1", "2"]
            r = [{"hostid": h, "key_": k, "lastvalue": v, "lastclock": str(agora - s)} for h, k, v, s in itens]
        return httpx.Response(200, json={"jsonrpc": "2.0", "result": r, "id": 1})

    monkeypatch.setattr(servico.settings, "ZABBIX_URL", "http://zabbix-teste")
    monkeypatch.setattr(servico.settings, "ZABBIX_TOKEN", "token")
    monkeypatch.setattr(servico, "_transporte", httpx.MockTransport(responder))
    monkeypatch.setattr(servico, "_cache", None)
    monkeypatch.setattr(zabbix_servidores, "_cache", None)
    return pedidos


def test_uso_dos_servidores(client_tecnico, zabbix):
    resp = client_tecnico.get("/api/zabbix/servidores")
    assert resp.status_code == 200, resp.text
    por_nome = {s["equipamento"]["nome"]: s for s in resp.json()}
    assert set(por_nome) == {"SRV-ERP", "VM-WEB"}
    erp = por_nome["SRV-ERP"]
    assert (erp["cpu_pct"], erp["memoria_pct"]) == (12, 82)
    assert erp["discos"] == [{"nome": "D:", "usado_pct": 94}, {"nome": "C:", "usado_pct": 40}]
    # Leitura velha ou ilegível não vira número.
    assert (por_nome["VM-WEB"]["cpu_pct"], por_nome["VM-WEB"]["memoria_pct"], por_nome["VM-WEB"]["discos"]) == (None, None, [])


def test_servidores_reaproveita_a_leitura_e_so_para_a_ti(client_gestor, client_aprendiz, zabbix):
    client_gestor.get("/api/zabbix/servidores")
    total = len(zabbix)
    client_gestor.get("/api/zabbix/servidores")
    assert len(zabbix) == total
    assert client_aprendiz.get("/api/zabbix/servidores").status_code == 403
