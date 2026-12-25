"""Links de internet nas últimas 24 horas, pelo histórico de ping do Zabbix."""
import json
import time

import httpx
import pytest

pytestmark = pytest.mark.integration


@pytest.fixture
def zabbix(monkeypatch):
    from app.services import zabbix as servico
    from app.services import zabbix_links

    agora = int(time.time())
    hosts = [
        {"hostid": i, "host": n, "name": n, "maintenance_status": "0", "active_available": "0",
         "hostgroups": [{"name": g}], "interfaces": []}
        for i, n, g in [("1", "Internet Juazeiro", "Links"), ("2", "Internet nova", "Links"), ("3", "AP", "APs/JUAZEIRO")]
    ]
    itens = [
        {"itemid": "10", "hostid": "1", "key_": "icmpping"}, {"itemid": "11", "hostid": "1", "key_": "icmppingsec"},
    ]
    historico = {
        3: [("10", 7200, 1), ("10", 7190, 1), ("10", 7180, 0), ("10", 30, 1)],
        0: [("11", 7200, 0.02), ("11", 7190, 0.04), ("11", 7180, 0), ("11", 30, 0.01)],
    }
    pedidos = []

    def responder(request: httpx.Request) -> httpx.Response:
        corpo = json.loads(request.content)
        metodo, p = corpo["method"], corpo["params"]
        pedidos.append(metodo)
        if metodo == "host.get":
            r = hosts
        elif metodo == "history.get":
            r = [{"itemid": i, "clock": str(agora - s), "value": str(v)} for i, s, v in historico[p["history"]]]
        elif metodo == "item.get" and "hostids" in p:
            assert sorted(p["hostids"]) == ["1", "2"]
            r = itens
        else:
            r = []
        return httpx.Response(200, json={"jsonrpc": "2.0", "result": r, "id": 1})

    monkeypatch.setattr(servico.settings, "ZABBIX_URL", "http://zabbix-teste")
    monkeypatch.setattr(servico.settings, "ZABBIX_TOKEN", "token")
    monkeypatch.setattr(servico, "_transporte", httpx.MockTransport(responder))
    monkeypatch.setattr(servico, "_cache", None)
    monkeypatch.setattr(zabbix_links, "_cache", None)
    return pedidos


def test_links_com_disponibilidade_resposta_e_quedas(client_tecnico, zabbix):
    resp = client_tecnico.get("/api/zabbix/links")
    assert resp.status_code == 200, resp.text
    juazeiro, nova = resp.json()
    assert juazeiro["equipamento"]["nome"] == "Internet Juazeiro"
    assert juazeiro["disponibilidade_pct"] == 75.0
    assert len(juazeiro["serie"]) == 96
    cheios = [p for p in juazeiro["serie"] if p["visitas"]]
    assert sum(p["falhas"] for p in cheios) == 1
    # O tempo 0 do ping sem resposta não entra na média.
    assert [p["tempo_ms"] for p in cheios if p["tempo_ms"]] in ([30.0, 10.0], [20.0, 40.0, 10.0])
    assert (nova["disponibilidade_pct"], {p["tempo_ms"] for p in nova["serie"]}) == (None, {None})


def test_links_reaproveita_a_leitura_e_so_para_a_ti(client_gestor, client_aprendiz, zabbix):
    client_gestor.get("/api/zabbix/links")
    total = len(zabbix)
    client_gestor.get("/api/zabbix/links")
    assert len(zabbix) == total
    assert client_aprendiz.get("/api/zabbix/links").status_code == 403
