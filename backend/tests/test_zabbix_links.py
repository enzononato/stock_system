"""Links de internet pelo histórico de ping do Zabbix: últimas 24 horas, histórico por período e dados da operadora."""
import json
import time

import httpx
import pytest

pytestmark = pytest.mark.integration


@pytest.fixture
def zabbix(monkeypatch):
    from app.services import zabbix as servico
    from app.services import zabbix_graficos

    agora = int(time.time())
    hosts = [
        {"hostid": i, "host": n, "name": n, "maintenance_status": "0", "active_available": "0",
         "hostgroups": [{"name": g}], "interfaces": []}
        for i, n, g in [("1", "Internet Juazeiro", "Links"), ("2", "Internet nova", "Links"), ("3", "AP", "APs/JUAZEIRO")]
    ]
    estado = {
        "agora": agora, "pedidos": [], "inicios": [],
        "itens": [
            {"itemid": "10", "hostid": "1", "key_": "icmpping"}, {"itemid": "11", "hostid": "1", "key_": "icmppingsec"},
            {"itemid": "12", "hostid": "1", "key_": "icmppingloss"},
        ],
        # (item, segundos atrás, valor)
        "historico": {
            3: [("10", 7200, 1), ("10", 7190, 1), ("10", 7180, 0), ("10", 30, 1)],
            0: [("11", 7200, 0.02), ("11", 7190, 0.04), ("11", 7180, 0), ("11", 30, 0.01),
                ("12", 7200, 0), ("12", 7190, 20), ("12", 7180, 100), ("12", 30, 0)],
        },
        "gatilhos": [],
    }

    def responder(request: httpx.Request) -> httpx.Response:
        corpo = json.loads(request.content)
        metodo, p = corpo["method"], corpo["params"]
        estado["pedidos"].append(metodo)
        r = []
        if metodo == "host.get":
            r = hosts
        elif metodo == "history.get":
            estado["inicios"].append(p["time_from"])
            r = [{"itemid": i, "clock": str(agora - s), "value": str(v)}
                 for i, s, v in estado["historico"][p["history"]] if i in p["itemids"] and agora - s >= p["time_from"]]
        elif metodo == "trigger.get":
            r = estado["gatilhos"]
        elif metodo == "item.get" and "hostids" in p:
            assert set(p["hostids"]) <= {"1", "2"}
            r = [i for i in estado["itens"] if i["hostid"] in p["hostids"] and i["key_"] in p["filter"]["key_"]]
        return httpx.Response(200, json={"jsonrpc": "2.0", "result": r, "id": 1})

    monkeypatch.setattr(servico.settings, "ZABBIX_URL", "http://zabbix-teste")
    monkeypatch.setattr(servico.settings, "ZABBIX_TOKEN", "token")
    monkeypatch.setattr(servico, "_transporte", httpx.MockTransport(responder))
    monkeypatch.setattr(servico, "_cache", None)
    monkeypatch.setattr(zabbix_graficos, "_cache", {})
    return estado


def _hora(clock):
    from app.services.zabbix import hora

    return hora(clock)


def _ler_sql(sql):
    from app.db.database_mysql import get_cursor

    with get_cursor(commit=False) as cur:
        cur.execute(sql)
        return cur.fetchall()


# ---------- últimas 24 horas ----------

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
    assert max(p["pico_ms"] or 0 for p in cheios) == 40.0
    assert (nova["disponibilidade_pct"], {p["tempo_ms"] for p in nova["serie"]}) == (None, {None})


def test_links_reaproveita_a_leitura_e_so_para_a_ti(client_gestor, client_aprendiz, zabbix):
    client_gestor.get("/api/zabbix/links")
    total = len(zabbix["pedidos"])
    client_gestor.get("/api/zabbix/links")
    assert len(zabbix["pedidos"]) == total
    assert client_aprendiz.get("/api/zabbix/links").status_code == 403


def test_desde_quando_o_link_esta_assim(client_tecnico, zabbix):
    ha_pouco = zabbix["agora"] - 2040
    zabbix["gatilhos"] = [
        {"value": "0", "lastchange": str(ha_pouco), "hosts": [{"hostid": "1"}]},
        # Nunca mudou: o Zabbix manda 0, que não é uma data.
        {"value": "0", "lastchange": "0", "hosts": [{"hostid": "2"}]},
    ]
    zabbix["itens"].append({"itemid": "20", "hostid": "2", "key_": "icmpping"})
    juazeiro, nova = client_tecnico.get("/api/zabbix/links").json()
    assert (juazeiro["desde"], nova["desde"]) == (_hora(ha_pouco), None)


def test_gatilho_que_discorda_da_situacao_nao_vira_data(client_tecnico, zabbix):
    """O gatilho espera três falhas; até lá a data é a da mudança anterior."""
    zabbix["gatilhos"] = [{"value": "1", "lastchange": str(zabbix["agora"] - 60), "hosts": [{"hostid": "1"}]}]
    assert client_tecnico.get("/api/zabbix/links").json()[0]["desde"] is None


# ---------- histórico ----------

def test_historico_com_media_menor_maior_e_perda(client_tecnico, zabbix):
    resp = client_tecnico.get("/api/zabbix/links/1/historico", params={"periodo": "24h"})
    assert resp.status_code == 200, resp.text
    dados = resp.json()
    assert dados["equipamento"]["nome"] == "Internet Juazeiro"
    assert (dados["passo_minutos"], len(dados["serie"])) == (15, 96)
    assert (dados["disponibilidade_pct"], dados["perda_pct"]) == (75.0, 30.0)
    assert (dados["media_ms"], dados["menor_ms"], dados["maior_ms"]) == (23.3, 10.0, 40.0)
    # As leituras começaram dentro do período.
    assert dados["leituras_desde"] == _hora(zabbix["agora"] - 7200)
    assert max(p["pico_ms"] or 0 for p in dados["serie"]) == 40.0
    assert sum(p["falhas"] for p in dados["serie"]) == 1


@pytest.mark.parametrize("periodo, passo, pontos", [("1h", 1, 60), ("6h", 5, 72), ("24h", 15, 96), ("3d", 60, 72), ("7d", 60, 168)])
def test_periodos_do_historico(client_tecnico, zabbix, periodo, passo, pontos):
    dados = client_tecnico.get("/api/zabbix/links/1/historico", params={"periodo": periodo}).json()
    assert (dados["passo_minutos"], len(dados["serie"])) == (passo, pontos)
    assert dados["disponibilidade_pct"] == (100.0 if periodo == "1h" else 75.0)
    assert sum(p["visitas"] for p in dados["serie"]) == (1 if periodo == "1h" else 4)
    # A última leitura entra no fim do gráfico.
    assert dados["serie"][-1]["visitas"] + dados["serie"][-2]["visitas"] >= 1
    # Tudo sai das leituras: na média por hora do Zabbix, o tempo 0 de quem não respondeu engana.
    assert "trend.get" not in zabbix["pedidos"]


def test_historico_completo_nao_diz_quando_comecou(client_tecnico, zabbix):
    zabbix["historico"][3] = [("10", s, 1) for s in range(30, 3600, 60)]
    assert client_tecnico.get("/api/zabbix/links/1/historico", params={"periodo": "1h"}).json()["leituras_desde"] is None


def test_historico_sem_leitura_nao_inventa_numero(client_tecnico, zabbix):
    dados = client_tecnico.get("/api/zabbix/links/2/historico").json()
    campos = ("disponibilidade_pct", "perda_pct", "media_ms", "menor_ms", "maior_ms", "leituras_desde")
    assert [dados[c] for c in campos] == [None] * 6


def test_historico_so_de_link_e_so_para_a_ti(client_gestor, client_aprendiz, zabbix):
    assert client_gestor.get("/api/zabbix/links/3/historico").status_code == 404
    assert client_gestor.get("/api/zabbix/links/99/historico").status_code == 404
    assert client_gestor.get("/api/zabbix/links/1/historico", params={"periodo": "1ano"}).status_code == 422
    assert client_aprendiz.get("/api/zabbix/links/1/historico").status_code == 403


def _pings(zabbix, foras, ate=200):
    zabbix["historico"][3] = [("10", 60 * m, 0 if m in foras else 1) for m in range(ate, 0, -1)]


def test_quedas_do_link_no_historico_e_de_todos(client_tecnico, client_aprendiz, zabbix):
    # Cinco minutos fora, uma falha sozinha (não é queda) e dois minutos que ainda não acabaram.
    _pings(zabbix, {100, 99, 98, 97, 96, 50, 2, 1})
    [agora, antes] = client_tecnico.get("/api/zabbix/links/1/historico").json()["quedas"]
    assert (agora["minutos"], agora["fim"]) == (2, None)
    assert (antes["minutos"], antes["inicio"], antes["fim"]) == (
        5, _hora(zabbix["agora"] - 6000), _hora(zabbix["agora"] - 5700),
    )
    todas = client_tecnico.get("/api/zabbix/links/quedas").json()
    assert [(q["id"], q["nome"], q["minutos"]) for q in todas] == [("1", "Internet Juazeiro", 2), ("1", "Internet Juazeiro", 5)]
    assert client_aprendiz.get("/api/zabbix/links/quedas").status_code == 403


# ---------- dados da operadora ----------

def test_tecnico_guarda_a_operadora_do_link(client_tecnico, zabbix):
    dados = {"operadora": "  NOC  Sertão Fibra ", "contato": "(74) 3541-0000", "endereco": "10.99.50.1:8080"}
    resp = client_tecnico.put("/api/zabbix/links/1", json=dados)
    assert resp.status_code == 200, resp.text
    # Roteador na rede da empresa costuma abrir em http.
    esperado = {"operadora": "NOC Sertão Fibra", "contato": "(74) 3541-0000", "endereco": "http://10.99.50.1:8080"}
    assert resp.json() == esperado
    juazeiro, nova = client_tecnico.get("/api/zabbix/links").json()
    assert {c: juazeiro[c] for c in esperado} == esperado
    assert {nova[c] for c in esperado} == {None}
    [linha] = _ler_sql("SELECT entidade, entidade_id, acao FROM audit_log WHERE entidade = 'link_internet'")
    assert (linha["entidade_id"], linha["acao"]) == ("1", "editar")


def test_operadora_em_branco_apaga_e_repetir_nao_gera_registro(client_tecnico, zabbix):
    client_tecnico.put("/api/zabbix/links/1", json={"operadora": "Vivo"})
    client_tecnico.put("/api/zabbix/links/1", json={"operadora": "Vivo"})
    assert client_tecnico.put("/api/zabbix/links/1", json={"operadora": " "}).json()["operadora"] is None
    assert _ler_sql("SELECT COUNT(*) AS n FROM links_internet")[0]["n"] == 0
    assert _ler_sql("SELECT COUNT(*) AS n FROM audit_log WHERE entidade = 'link_internet'")[0]["n"] == 2


@pytest.mark.parametrize("dados", [
    {"endereco": "javascript:alert(1)"}, {"endereco": "ftp://10.0.0.1"}, {"endereco": "http://admin:123@10.0.0.1"},
    {"operadora": "x" * 81}, {"contato": "x" * 121}, {"senha": "123"},
])
def test_dados_invalidos_da_operadora(client_tecnico, zabbix, dados):
    assert client_tecnico.put("/api/zabbix/links/1", json=dados).status_code == 422


def test_operadora_so_de_link_e_so_para_a_ti(client_gestor, client_aprendiz, zabbix):
    assert client_gestor.put("/api/zabbix/links/3", json={"operadora": "Vivo"}).status_code == 404
    assert client_aprendiz.put("/api/zabbix/links/1", json={"operadora": "Vivo"}).status_code == 403


# ---------- fora da lista ----------

def test_tirar_um_link_da_lista_e_trazer_de_volta(client_tecnico, client_aprendiz, zabbix):
    def ids():
        return [link["equipamento"]["id"] for link in client_tecnico.get("/api/zabbix/links").json()]

    assert ids() == ["1", "2"]
    assert client_tecnico.put("/api/zabbix/links/2/fora-da-lista").status_code == 204
    assert ids() == ["1"]
    # Some também do mapa, das quedas, do histórico e dos alertas, que leem o mesmo resumo.
    assert "2" not in [e["id"] for e in client_tecnico.get("/api/zabbix/resumo").json()["equipamentos"]]
    assert client_tecnico.get("/api/zabbix/links/2/historico").status_code == 404
    assert client_tecnico.get("/api/zabbix/links/fora-da-lista").json() == [{"id": "2", "nome": "Internet nova"}]

    assert client_tecnico.delete("/api/zabbix/links/2/fora-da-lista").status_code == 204
    assert ids() == ["1", "2"]
    assert client_tecnico.delete("/api/zabbix/links/2/fora-da-lista").status_code == 404
    acoes = [r["acao"] for r in _ler_sql("SELECT acao FROM audit_log WHERE entidade = 'link_internet' ORDER BY id")]
    assert acoes == ["tirar_da_lista", "devolver_a_lista"]

    # Só link sai da lista: servidor e access point não.
    assert client_tecnico.put("/api/zabbix/links/3/fora-da-lista").status_code == 404
    assert client_aprendiz.put("/api/zabbix/links/1/fora-da-lista").status_code == 403
    assert client_aprendiz.get("/api/zabbix/links/fora-da-lista").status_code == 403
