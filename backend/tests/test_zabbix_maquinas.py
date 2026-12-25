"""Zabbix ligado ao cadastro: ficha do equipamento e segurança por computador."""
import json
import time

import httpx
import pytest

pytestmark = pytest.mark.integration

AGORA = int(time.time())
WIN11 = "Windows 10 Pro 26100.1.amd64fre.ge_release.240331-1435 Build 26200.7171"
WIN10 = "Windows 10 Pro 19041.1.amd64fre.vb_release.191206-1406 Build 19045.6456"


def _host(ident, nome, ip, grupo="PCs/JUAZEIRO"):
    return {
        "hostid": ident, "host": nome, "name": nome, "maintenance_status": "0", "active_available": "1",
        "hostgroups": [{"name": grupo}],
        "interfaces": [{"ip": ip, "dns": "", "useip": "1", "main": "1", "available": "0"}],
    }


HOSTS = [
    _host("1", "JZ-1500", "10.99.1.16"),
    _host("2", "JZ-1200", "10.99.1.20"),
    _host("3", "Impressora - JUAZEIRO", "10.99.0.130", "Impressoras/JUAZEIRO"),
    _host("4", "Câmera A", "10.99.0.99", "Cameras/JUAZEIRO"),
    _host("5", "Câmera B", "10.99.0.99", "Cameras/JUAZEIRO"),
    _host("6", "JZ-9999", "10.99.1.99"),
]


def _leituras(hostid, **valores):
    chaves = {
        "so": "system.sw.os", "memoria": "vm.memory.size[total]", "disco": "vfs.fs.dependent.size[C:,total]",
        "uso": "vfs.fs.dependent.size[C:,pused]", "ativado": "activation.license.status",
        "rtp": "defender.rtp.enabled", "av": "defender.av.enabled", "dias": "updates.security.days",
        "bitlocker": 'bitlocker.protection["C:"]', "ligado": "system.uptime",
    }
    return [
        {"hostid": hostid, "key_": chave, "lastvalue": str(valores.get(nome, "0")),
         "lastclock": str(AGORA - 60) if nome in valores else "0"}
        for nome, chave in chaves.items()
    ]


VALORES = [
    *_leituras("1", so=WIN11, memoria=16849293312, disco=510939623424, uso=74.03, ativado=1, rtp=0, av=0,
               dias=13, bitlocker=1, ligado=172800),
    *_leituras("2", so=WIN10, memoria=8 * 2**30, disco=240 * 2**30, uso=95.5, ativado=5, rtp=0, av=1,
               dias=104, bitlocker=0, ligado=60),
    *_leituras("6"),  # desligado há mais de um dia: o Zabbix não devolve valor
]
ANTIVIRUS = [
    {"hostid": "1", "key_": 'service.info["EPSecurityService",state]', "lastvalue": "0", "lastclock": str(AGORA)},
    {"hostid": "2", "key_": 'service.info["AVP21.27",state]', "lastvalue": "6", "lastclock": str(AGORA)},  # parado
]
PROBLEMAS = [
    {"eventid": str(20 + i), "objectid": gatilho, "name": nome, "severity": "3", "clock": str(AGORA),
     "acknowledged": "0", "tags": [{"tag": "scope", "value": "security"}]}
    for i, (gatilho, nome) in enumerate([
        ("101", "Windows: Defender real-time protection is off"),
        ("102", "Windows: Defender real-time protection is off"),
        ("103", "Windows: SecureBoot is disabled"),
    ])
]
GATILHOS = [
    {"triggerid": "101", "hosts": [{"hostid": "1"}]},
    {"triggerid": "102", "hosts": [{"hostid": "2"}]},
    {"triggerid": "103", "hosts": [{"hostid": "1"}]},
]


@pytest.fixture
def zabbix(monkeypatch):
    from app.services import zabbix as servico
    from app.services import zabbix_maquinas

    estado = {"pedidos": [], "falha_valores": None}

    def responder(request: httpx.Request) -> httpx.Response:
        corpo = json.loads(request.content)
        estado["pedidos"].append(corpo)
        metodo, params = corpo["method"], corpo["params"]
        if metodo == "item.get":
            if "search" in params:
                resultado = ANTIVIRUS
            elif params["filter"]["key_"][0].startswith("icmpping"):
                resultado = []
            else:
                if estado["falha_valores"]:
                    raise estado["falha_valores"]
                resultado = [v for v in VALORES if v["key_"] in params["filter"]["key_"]]
            if "hostids" in params:
                resultado = [v for v in resultado if v["hostid"] in params["hostids"]]
        else:
            resultado = {"host.get": HOSTS, "problem.get": PROBLEMAS, "trigger.get": GATILHOS}[metodo]
        return httpx.Response(200, json={"jsonrpc": "2.0", "result": resultado, "id": 1})

    monkeypatch.setattr(servico.settings, "ZABBIX_URL", "http://zabbix-teste")
    monkeypatch.setattr(servico.settings, "ZABBIX_TOKEN", "token")
    monkeypatch.setattr(servico, "_transporte", httpx.MockTransport(responder))
    monkeypatch.setattr(servico, "_cache", None)
    monkeypatch.setattr(zabbix_maquinas, "_cache", None)
    return estado


@pytest.fixture
def item(criar_item, executar_sql):
    def _criar(**colunas):
        ident = criar_item()
        ident = ident["id"] if isinstance(ident, dict) else ident
        for coluna, valor in colunas.items():
            executar_sql(f"UPDATE items SET {coluna} = %s WHERE id = %s", (valor, ident))
        return ident

    return _criar


# ── Alarme falso de antivírus ────────────────────────────────────────────────

def test_defender_desligado_por_outro_antivirus_nao_e_falha_de_seguranca(client_gestor, zabbix):
    problemas = {p["id"]: p for p in client_gestor.get("/api/zabbix/resumo").json()["problemas"]}
    assert (problemas["20"]["seguranca"], problemas["20"]["outro_antivirus"]) == (False, "Bitdefender")
    # O Kaspersky do outro computador está parado: continua sendo falha.
    assert (problemas["21"]["seguranca"], problemas["21"]["outro_antivirus"]) == (True, None)
    assert (problemas["22"]["seguranca"], problemas["22"]["outro_antivirus"]) == (True, None)


# ── Segurança por computador ─────────────────────────────────────────────────

def test_maquinas_com_antivirus_atualizacao_e_pendencias(client_tecnico, zabbix, item):
    ident = item(host="jz-1500 ", revenda="Revalle Juazeiro")
    resp = client_tecnico.get("/api/zabbix/maquinas")
    assert resp.status_code == 200, resp.text
    maquinas = {m["equipamento"]["nome"]: m for m in resp.json()["maquinas"]}
    assert set(maquinas) == {"JZ-1500", "JZ-1200", "JZ-9999"}  # só quem tem agente do Windows

    boa = maquinas["JZ-1500"]
    assert boa["sistema"] == "Windows 11 Pro"
    assert (boa["memoria_gb"], boa["disco_total_gb"], boa["disco_usado_pct"]) == (16, 476, 74)
    assert boa["antivirus"] == "Bitdefender"
    assert boa["bitlocker"] is True
    assert boa["dias_sem_atualizacao"] == 13
    assert boa["pendencias"] == []
    assert boa["item"]["id"] == ident
    assert boa["item"]["revenda"] == "Revalle Juazeiro"

    ruim = maquinas["JZ-1200"]
    assert ruim["sistema"] == "Windows 10 Pro"
    assert ruim["antivirus"] is None
    assert ruim["bitlocker"] is False
    assert ruim["pendencias"] == [
        "sem_antivirus", "sem_atualizacao", "windows_sem_suporte", "windows_nao_ativado", "sem_bitlocker",
        "disco_cheio",
    ]
    assert ruim["item"] is None

    # Sem leitura não há como afirmar nada: nem bom, nem ruim.
    vazia = maquinas["JZ-9999"]
    assert vazia["lido_em"] is None
    assert vazia["pendencias"] == []
    assert vazia["bitlocker"] is None


def test_maquinas_so_para_a_ti(client, client_aprendiz, zabbix):
    assert client_aprendiz.get("/api/zabbix/maquinas").status_code == 403
    assert client_aprendiz.get("/api/zabbix/itens/1").status_code == 403


def test_maquinas_reaproveita_a_leitura(client_gestor, zabbix):
    client_gestor.get("/api/zabbix/maquinas")
    total = len(zabbix["pedidos"])
    client_gestor.get("/api/zabbix/maquinas")
    assert len(zabbix["pedidos"]) == total


def test_maquinas_com_leitura_lenta(client_gestor, zabbix):
    zabbix["falha_valores"] = httpx.ReadTimeout("lento")
    assert client_gestor.get("/api/zabbix/maquinas").status_code == 503


# ── Ficha do equipamento ─────────────────────────────────────────────────────

def test_ficha_liga_pelo_nome_do_host(client_tecnico, zabbix, item):
    resp = client_tecnico.get(f"/api/zabbix/itens/{item(host='JZ-1200.revalle.local')}")
    assert resp.status_code == 200, resp.text
    ficha = resp.json()
    assert ficha["vinculo"] == "host"
    assert ficha["equipamento"]["ip"] == "10.99.1.20"
    assert ficha["maquina"]["disco_usado_pct"] == 96
    assert [p["id"] for p in ficha["problemas"]] == ["21"]


def test_ficha_liga_pelo_ip_quando_nao_ha_host(client_tecnico, zabbix, item):
    ficha = client_tecnico.get(f"/api/zabbix/itens/{item(host=None, ip='10.99.0.130')}").json()
    assert ficha["vinculo"] == "ip"
    assert ficha["equipamento"]["nome"] == "Impressora - JUAZEIRO"
    assert ficha["maquina"] is None


@pytest.mark.parametrize("colunas", [
    {"host": "NAO-EXISTE"},
    {"host": None, "ip": None},
    {"host": None, "ip": "10.99.0.99"},  # dois equipamentos com o mesmo IP: não dá para saber qual é
])
def test_ficha_sem_vinculo(client_tecnico, zabbix, item, colunas):
    ficha = client_tecnico.get(f"/api/zabbix/itens/{item(**colunas)}").json()
    assert ficha == {"vinculo": None, "equipamento": None, "problemas": [], "maquina": None}


def test_ficha_abre_mesmo_se_a_leitura_da_maquina_falhar(client_tecnico, zabbix, item):
    zabbix["falha_valores"] = httpx.ReadTimeout("lento")
    ficha = client_tecnico.get(f"/api/zabbix/itens/{item(host='JZ-1200')}").json()
    assert ficha["vinculo"] == "host"
    assert ficha["maquina"] is None


def test_ficha_de_item_inexistente(client_tecnico, zabbix):
    assert client_tecnico.get("/api/zabbix/itens/999999").status_code == 404


def test_dois_cadastros_com_o_mesmo_host_nao_escolhe_um(client_gestor, zabbix, item):
    item(host="JZ-1500")
    item(host="JZ-1500")
    maquinas = {m["equipamento"]["nome"]: m for m in client_gestor.get("/api/zabbix/maquinas").json()["maquinas"]}
    assert maquinas["JZ-1500"]["item"] is None


# ── Conferência do inventário ────────────────────────────────────────────────

def _conferencia(cliente):
    resp = cliente.get("/api/zabbix/conferencia")
    assert resp.status_code == 200, resp.text
    return resp.json()


def test_conferencia_mostra_o_que_falta_dos_dois_lados(client_tecnico, zabbix, item):
    item(host="jz-1500.revalle.local")
    item(tipo="Impressora", host=None, ip="10.99.0.130")
    perdido = item(host="JZ-0001", revenda="Revalle Juazeiro")
    sem_nome = item(tipo="Desktop", host=" ")
    impressora = item(tipo="Impressora", host=None, ip=None)

    dados = _conferencia(client_tecnico)
    assert dados["conferidos"] == 2
    # Câmeras não são cadastradas no Patrimônio: não entram como falta.
    assert [e["nome"] for e in dados["sem_cadastro"]] == ["JZ-1200", "JZ-9999"]
    assert {i["id"]: i["motivo"] for i in dados["fora_do_zabbix"]} == {
        perdido: "nao_encontrado", sem_nome: "sem_identificacao", impressora: "sem_identificacao",
    }
    achado = next(i for i in dados["fora_do_zabbix"] if i["id"] == perdido)
    assert (achado["host"], achado["revenda"], achado["status"]) == ("JZ-0001", "Revalle Juazeiro", "Disponível")
    assert dados["repetidos"] == []


def test_conferencia_ignora_baixados_e_tipos_que_o_zabbix_nao_acompanha(client_tecnico, zabbix, item):
    item(host="JZ-0001", is_active=0)
    item(tipo="Celular")
    item(tipo="Switch")
    dados = _conferencia(client_tecnico)
    assert dados["fora_do_zabbix"] == []
    assert dados["conferidos"] == 0


def test_conferencia_aponta_cadastro_repetido(client_gestor, zabbix, item):
    ids = [item(host="JZ-1500"), item(host="jz-1500 ")]
    dados = _conferencia(client_gestor)
    assert [(r["equipamento"]["nome"], [i["id"] for i in r["itens"]]) for r in dados["repetidos"]] == [("JZ-1500", ids)]
    assert "JZ-1500" not in [e["nome"] for e in dados["sem_cadastro"]]
    assert dados["conferidos"] == 0


def test_conferencia_ip_repetido_no_zabbix_nao_vira_palpite(client_gestor, zabbix, item):
    ident = item(tipo="Impressora", host=None, ip="10.99.0.99")
    assert [(i["id"], i["motivo"]) for i in _conferencia(client_gestor)["fora_do_zabbix"]] == [(ident, "ambiguo")]


def test_conferencia_so_para_a_ti(client_aprendiz, zabbix):
    assert client_aprendiz.get("/api/zabbix/conferencia").status_code == 403
