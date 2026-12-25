"""Gráficos do Zabbix: séries dos servidores, dos links e de um equipamento, e as quedas do período."""
import json
import time

import httpx
import pytest

pytestmark = pytest.mark.integration

MEMORIA = "vm.memory.size[pused]"


def _host(i, nome, grupo, ativo="0"):
    return {"hostid": i, "host": nome, "name": nome, "maintenance_status": "0", "active_available": ativo,
            "hostgroups": [{"name": grupo}], "interfaces": []}


@pytest.fixture
def zabbix(monkeypatch):
    from app.services import zabbix as servico
    from app.services import zabbix_graficos

    agora = int(time.time())
    estado = {
        "agora": agora, "pedidos": [],
        "itens": [
            {"itemid": "10", "hostid": "1", "key_": "system.cpu.util", "value_type": "0", "units": "%"},
            {"itemid": "11", "hostid": "1", "key_": MEMORIA, "value_type": "0", "units": "%"},
            # Duas placas: vale a que mais trafegou. Erros e descartes não são tráfego.
            {"itemid": "12", "hostid": "1", "key_": 'net.if.in["{A}"]', "value_type": "3", "units": "bps"},
            {"itemid": "13", "hostid": "1", "key_": 'net.if.in["{B}"]', "value_type": "3", "units": "bps"},
            {"itemid": "14", "hostid": "1", "key_": 'net.if.out["{B}"]', "value_type": "3", "units": "bps"},
            {"itemid": "15", "hostid": "1", "key_": 'net.if.in["{B}",errors]', "value_type": "3", "units": ""},
            {"itemid": "16", "hostid": "1", "key_": "system.cpu.util[,system]", "value_type": "0", "units": "%"},
            {"itemid": "20", "hostid": "2", "key_": "icmppingsec", "value_type": "0", "units": "s"},
            {"itemid": "21", "hostid": "2", "key_": "icmppingloss", "value_type": "0", "units": "%"},
        ],
        # (item, segundos atrás, valor)
        "historico": {
            0: [("10", 10, 20), ("10", 20, 40), ("11", 10, 71.26), ("16", 10, 99),
                ("20", 10, 0.012), ("20", 20, 0), ("21", 10, 0), ("21", 20, 100)],
            3: [("12", 10, 1000), ("13", 10, 2_000_000), ("14", 10, 500_000), ("15", 10, 9)],
        },
        "tendencias": [], "eventos": [], "fins": [],
    }

    def responder(request: httpx.Request) -> httpx.Response:
        corpo = json.loads(request.content)
        metodo, p = corpo["method"], corpo["params"]
        estado["pedidos"].append((metodo, p))
        r = []
        if metodo == "host.get":
            r = [_host("1", "SRV-ERP", "Servidores"), _host("2", "Internet Juazeiro", "Links"), _host("3", "PC-01", "PCs/JUAZEIRO", "1")]
        elif metodo == "item.get" and "hostids" in p and "units" in p["output"]:
            r = [i for i in estado["itens"] if i["hostid"] in p["hostids"]]
        elif metodo == "history.get":
            r = [{"itemid": i, "clock": str(agora - s), "value": str(v)}
                 for i, s, v in estado["historico"][p["history"]] if i in p["itemids"]]
        elif metodo == "trend.get":
            r = [t for t in estado["tendencias"] if t["itemid"] in p["itemids"]]
        elif metodo == "event.get":
            r = estado["fins"] if "eventids" in p else estado["eventos"]
        return httpx.Response(200, json={"jsonrpc": "2.0", "result": r, "id": 1})

    monkeypatch.setattr(servico.settings, "ZABBIX_URL", "http://zabbix-teste")
    monkeypatch.setattr(servico.settings, "ZABBIX_TOKEN", "token")
    monkeypatch.setattr(servico, "_transporte", httpx.MockTransport(responder))
    monkeypatch.setattr(servico, "_cache", None)
    monkeypatch.setattr(zabbix_graficos, "_cache", {})
    return estado


def _valores(serie):
    return [v for v in serie if v is not None]


def _media(serie):
    """As duas leituras do teste podem cair em pontos vizinhos."""
    return sum(_valores(serie)) / len(_valores(serie))


def test_servidores_com_processador_memoria_e_a_placa_que_mais_trafega(client_tecnico, zabbix):
    resp = client_tecnico.get("/api/zabbix/graficos", params={"grupo": "servidores", "periodo": "1h"})
    assert resp.status_code == 200, resp.text
    dados = resp.json()
    assert (dados["passo_minutos"], len(dados["momentos"])) == (1, 60)
    [srv] = dados["equipamentos"]
    m = srv["medidas"]
    assert srv["equipamento"]["nome"] == "SRV-ERP"
    assert sorted(m) == ["cpu_pct", "entrada_mbps", "memoria_pct", "saida_mbps"]
    assert all(len(serie) == 60 for serie in m.values())
    assert _media(m["cpu_pct"]) == 30.0
    assert (_valores(m["memoria_pct"]), _valores(m["entrada_mbps"]), _valores(m["saida_mbps"])) == ([71.3], [2.0], [0.5])


def test_links_sem_contar_o_tempo_zero_de_quem_nao_respondeu(client_tecnico, zabbix):
    dados = client_tecnico.get("/api/zabbix/graficos", params={"grupo": "links", "periodo": "24h"}).json()
    assert (dados["passo_minutos"], len(dados["momentos"])) == (15, 96)
    [link] = dados["equipamentos"]
    assert _valores(link["medidas"]["resposta_ms"]) == [12.0]
    assert _media(link["medidas"]["sem_resposta_pct"]) == 50.0


def test_periodo_longo_usa_as_medias_por_hora(client_tecnico, zabbix):
    hora = zabbix["agora"] // 3600 * 3600
    zabbix["tendencias"] = [
        {"itemid": "20", "clock": str(hora - 3600), "value_avg": "0.02"},
        {"itemid": "21", "clock": str(hora - 3600), "value_avg": "0"},
        {"itemid": "20", "clock": str(hora - 7200), "value_avg": "0"},
        {"itemid": "21", "clock": str(hora - 7200), "value_avg": "100"},
    ]
    dados = client_tecnico.get("/api/zabbix/graficos", params={"grupo": "links", "periodo": "7d"}).json()
    assert (dados["passo_minutos"], len(dados["momentos"])) == (60, 168)
    m = dados["equipamentos"][0]["medidas"]
    assert m["resposta_ms"][-2:] == [None, 20.0]
    assert m["sem_resposta_pct"][-2:] == [100.0, 0.0]
    assert not [p for p, _ in zabbix["pedidos"] if p == "history.get"]


def test_repete_a_leitura_guardada_e_recusa_outros_papeis(client_gestor, client_aprendiz, zabbix):
    pedir = lambda c, **p: c.get("/api/zabbix/graficos", params={"grupo": "servidores", "periodo": "24h", **p})  # noqa: E731
    assert pedir(client_gestor).status_code == 200
    total = len(zabbix["pedidos"])
    assert pedir(client_gestor).status_code == 200
    assert len(zabbix["pedidos"]) == total
    assert pedir(client_gestor, periodo="1ano").status_code == 422
    assert pedir(client_aprendiz).status_code == 403
    assert client_aprendiz.get("/api/zabbix/quedas").status_code == 403


def test_grafico_de_um_equipamento_do_cadastro(client_tecnico, zabbix, criar_item, executar_sql):
    ligado, solto = criar_item(), criar_item()
    executar_sql("UPDATE items SET host='SRV-ERP' WHERE id=%s", (ligado["id"],))
    dados = client_tecnico.get(f"/api/zabbix/itens/{ligado['id']}/graficos", params={"periodo": "24h"}).json()
    assert _media(dados["equipamentos"][0]["medidas"]["cpu_pct"]) == 30.0
    assert client_tecnico.get(f"/api/zabbix/itens/{solto['id']}/graficos").json()["equipamentos"] == []
    assert client_tecnico.get("/api/zabbix/itens/9999/graficos").status_code == 404


def _queda(ident, hostid, atras, fim, agora):
    return {"eventid": ident, "clock": str(agora - atras), "r_eventid": fim, "hosts": [{"hostid": hostid}] if hostid else []}


def test_quedas_por_dia_e_quem_mais_caiu(client_tecnico, zabbix):
    agora = zabbix["agora"]
    zabbix["eventos"] = [
        _queda("1", "2", 7200, "91", agora), _queda("2", "2", 600, "0", agora),
        # Computador desligado não é queda, e equipamento que saiu do Zabbix não tem nome para mostrar.
        _queda("3", "3", 600, "0", agora), _queda("4", "77", 600, "0", agora), _queda("5", None, 600, "0", agora),
    ]
    zabbix["fins"] = [{"eventid": "91", "clock": str(agora - 7200 + 1800)}]
    dados = client_tecnico.get("/api/zabbix/quedas", params={"dias": 7}).json()
    assert len(dados["por_dia"]) == 7
    assert sum(d["quedas"] for d in dados["por_dia"]) == 2
    [link] = dados["equipamentos"]
    assert (link["equipamento"]["nome"], link["quedas"], link["minutos_fora"]) == ("Internet Juazeiro", 2, 40)
    assert client_tecnico.get("/api/zabbix/quedas", params={"dias": 90}).status_code == 422
