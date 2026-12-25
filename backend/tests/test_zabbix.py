"""Monitoramento: leitura do Zabbix (problemas e equipamentos) e níveis de falha."""
import json
import time

import httpx
import pytest

pytestmark = pytest.mark.integration

TOKEN = "token-de-teste"

HOSTS = [
    {
        "hostid": "1", "host": "jz-1500", "name": "JZ-1500", "maintenance_status": "0", "active_available": "1",
        "hostgroups": [{"name": "Discovered hosts"}, {"name": "PCs/JUAZEIRO"}],
        "interfaces": [{"ip": "10.99.1.16", "dns": "", "useip": "1", "main": "1", "type": "1", "available": "0"}],
    },
    {
        "hostid": "2", "host": "al-2040", "name": "AL-2040", "maintenance_status": "0", "active_available": "2",
        "hostgroups": [{"name": "Discovered hosts"}, {"name": "PCs/ALAGOINHAS"}],
        "interfaces": [{"ip": "10.99.71.40", "dns": "", "useip": "1", "main": "1", "type": "1", "available": "0"}],
    },
    {
        "hostid": "3", "host": "fw-jz", "name": "Firewall - JUAZEIRO", "maintenance_status": "0", "active_available": "0",
        "hostgroups": [{"name": "Firewalls"}, {"name": "Firewalls/JUAZEIRO"}],
        "interfaces": [{"ip": "10.99.0.254", "dns": "", "useip": "1", "main": "1", "type": "1", "available": "0"}],
    },
    {
        "hostid": "4", "host": "link", "name": "Internet JUAZEIRO - Google", "maintenance_status": "0",
        "active_available": "0", "hostgroups": [{"name": "Links"}],
        "interfaces": [{"ip": "8.8.8.8", "dns": "", "useip": "1", "main": "1", "type": "1", "available": "0"}],
    },
    {
        "hostid": "5", "host": "link-2", "name": "Internet sem ping", "maintenance_status": "0",
        "active_available": "0", "hostgroups": [{"name": "Links"}], "interfaces": [],
    },
    {
        "hostid": "6", "host": "cam", "name": "Câmera em manutenção", "maintenance_status": "1",
        "active_available": "0", "hostgroups": [{"name": "Cameras/PETROLINA"}], "interfaces": [],
    },
]


def _problema(eventid, objectid, nome, severidade, tags=(), reconhecido="0"):
    return {
        "eventid": eventid, "objectid": objectid, "name": nome, "severity": severidade, "clock": "1798113600",
        "acknowledged": reconhecido, "tags": [{"tag": t, "value": v} for t, v in tags],
    }


PROBLEMAS = [
    _problema("11", "101", "Windows: Firewall [Domain] is disabled", "3", [("scope", "security")]),
    _problema("12", "102", "Fora do ar: sem resposta ao ping", "4", [("scope", "availability")], "1"),
    _problema("13", "999", "Problema de item que não é mais monitorado", "5"),
    _problema("14", "101", "Aviso sem severidade", "0"),
]
GATILHOS = [
    {"triggerid": "101", "hosts": [{"hostid": "1"}]},
    {"triggerid": "102", "hosts": [{"hostid": "3"}]},
]


def _ping(hostid, valor, clock):
    return {"hostid": hostid, "lastvalue": valor, "lastclock": str(clock)}


@pytest.fixture
def zabbix(monkeypatch):
    """Zabbix de mentira: devolve o registro dos pedidos; `respostas` pode ser trocado no teste."""
    from app.services import zabbix as servico

    agora = int(time.time())
    respostas = {
        "host.get": HOSTS,
        "problem.get": PROBLEMAS,
        "trigger.get": GATILHOS,
        "antivirus": [],
        "icmpping": [_ping("3", "0", agora), _ping("4", "1", agora), _ping("5", "1", agora - 7200)],
        "icmppingsec": [_ping("3", "0", agora), _ping("4", "0.0334", agora), _ping("5", "0.01", agora - 7200)],
    }
    pedidos = []

    def responder(request: httpx.Request) -> httpx.Response:
        corpo = json.loads(request.content)
        pedidos.append((request, corpo))
        if request.headers.get("Authorization") != f"Bearer {TOKEN}":
            return httpx.Response(200, json={"jsonrpc": "2.0", "error": {"code": -32602, "data": "Not authorized."}, "id": 1})
        metodo = corpo["method"]
        params = corpo["params"]
        if metodo == "item.get":
            # A busca por antivírus usa `search`; o ping, `filter`.
            chave = "antivirus" if "search" in params else params["filter"]["key_"][0]
        else:
            chave = metodo
        resposta = respostas[chave]
        if isinstance(resposta, httpx.Response):
            return resposta
        if isinstance(resposta, Exception):
            raise resposta
        return httpx.Response(200, json={"jsonrpc": "2.0", "result": resposta, "id": corpo["id"]})

    monkeypatch.setattr(servico.settings, "ZABBIX_URL", "http://zabbix-teste/")
    monkeypatch.setattr(servico.settings, "ZABBIX_TOKEN", TOKEN)
    monkeypatch.setattr(servico, "_transporte", httpx.MockTransport(responder))
    monkeypatch.setattr(servico, "_cache", None)
    return type("Zabbix", (), {"respostas": respostas, "pedidos": pedidos, "servico": servico})


def _linhas(sql: str) -> list[dict]:
    from app.db.database_mysql import get_cursor

    with get_cursor(commit=False) as cur:
        cur.execute(sql)
        return cur.fetchall()


def _equipamentos(resp) -> dict:
    return {e["nome"]: e for e in resp.json()["equipamentos"]}


# ── Quem pode ver ────────────────────────────────────────────────────────────

def test_resumo_exige_login(client, zabbix):
    assert client.get("/api/zabbix/resumo").status_code == 401


@pytest.mark.parametrize("cliente", ["client_aprendiz", "client_porteiro"])
def test_resumo_negado_a_quem_nao_e_da_ti(request, zabbix, cliente):
    assert request.getfixturevalue(cliente).get("/api/zabbix/resumo").status_code == 403
    assert zabbix.pedidos == []


# ── Equipamentos ─────────────────────────────────────────────────────────────

def test_equipamento_traz_tipo_local_e_ip(client_tecnico, zabbix):
    resp = client_tecnico.get("/api/zabbix/resumo")
    assert resp.status_code == 200, resp.text
    assert _equipamentos(resp)["JZ-1500"] == {
        "id": "1", "nome": "JZ-1500", "tipo": "PCs", "local": "JUAZEIRO", "ip": "10.99.1.16",
        "situacao": "no_ar", "latencia_ms": None, "problemas": 2,
    }


def test_situacao_vem_do_agente_ou_do_ping(client_gestor, zabbix):
    equipamentos = _equipamentos(client_gestor.get("/api/zabbix/resumo"))
    assert {n: e["situacao"] for n, e in equipamentos.items()} == {
        "JZ-1500": "no_ar",
        "AL-2040": "fora",
        "Firewall - JUAZEIRO": "fora",
        "Internet JUAZEIRO - Google": "no_ar",
        "Internet sem ping": "sem_dados",  # o último ping tem duas horas: não prova nada
        "Câmera em manutenção": "manutencao",
    }
    assert equipamentos["Internet JUAZEIRO - Google"]["latencia_ms"] == 33.4
    assert equipamentos["Internet JUAZEIRO - Google"]["local"] is None
    assert equipamentos["Firewall - JUAZEIRO"]["latencia_ms"] is None
    assert equipamentos["Firewall - JUAZEIRO"]["local"] == "JUAZEIRO"


def test_ping_lento_nao_derruba_a_tela(client_gestor, zabbix):
    zabbix.respostas["icmpping"] = httpx.ReadTimeout("lento")
    resp = client_gestor.get("/api/zabbix/resumo")
    assert resp.status_code == 200
    assert _equipamentos(resp)["Firewall - JUAZEIRO"]["situacao"] == "sem_dados"
    assert _equipamentos(resp)["JZ-1500"]["situacao"] == "no_ar"


# ── Problemas ────────────────────────────────────────────────────────────────

def test_problemas_do_mais_grave_ao_mais_leve(client_gestor, zabbix):
    problemas = client_gestor.get("/api/zabbix/resumo").json()["problemas"]
    # O 13 é de um item que saiu do monitoramento: o próprio Zabbix não o mostra.
    assert [p["id"] for p in problemas] == ["12", "11", "14"]
    assert problemas[0]["reconhecido"] is True
    assert problemas[0]["seguranca"] is False
    assert problemas[0]["equipamento"] == {
        "id": "3", "nome": "Firewall - JUAZEIRO", "tipo": "Firewalls", "local": "JUAZEIRO",
    }
    assert problemas[1]["seguranca"] is True
    assert problemas[1]["desde"] == "2026-12-24T09:00:00-03:00"


def test_antivirus_so_e_procurado_nas_maquinas_com_aviso_do_defender(client_gestor, zabbix, monkeypatch):
    """A busca em todas as máquinas pesa no Zabbix e já fez a leitura estourar o tempo."""
    def buscas():
        return [c["params"] for _, c in zabbix.pedidos if "search" in c["params"]]

    client_gestor.get("/api/zabbix/resumo")
    assert buscas() == []

    monkeypatch.setattr(zabbix.servico, "_cache", None)
    aviso = _problema("15", "101", "Windows: Defender Real-time protection is disabled", "4", [("scope", "security")])
    zabbix.respostas["problem.get"] = [*PROBLEMAS, aviso]
    chave = next(iter(zabbix.servico.SERVICOS_ANTIVIRUS))
    zabbix.respostas["antivirus"] = [{"hostid": "1", "key_": chave, "lastvalue": "0", "lastclock": "1798113600"}]
    problemas = {p["id"]: p for p in client_gestor.get("/api/zabbix/resumo").json()["problemas"]}
    assert [b["hostids"] for b in buscas()] == [["1"]]
    assert problemas["15"]["outro_antivirus"] == zabbix.servico.SERVICOS_ANTIVIRUS[chave]
    assert problemas["15"]["seguranca"] is False


def test_problema_recebe_o_nivel_cadastrado(client_gestor, zabbix, executar_sql):
    executar_sql(
        "INSERT INTO niveis_falha (nome, tom, severidade_min) VALUES ('Grave', 'danger', 4), ('Normal', 'pending', 2)"
    )
    corpo = client_gestor.get("/api/zabbix/resumo").json()
    por_id = {p["id"]: p["nivel"] for p in corpo["problemas"]}
    assert por_id["12"]["nome"] == "Grave"
    assert por_id["11"]["nome"] == "Normal"
    assert por_id["14"] is None  # abaixo do menor nível cadastrado


# ── Conversa com o Zabbix ────────────────────────────────────────────────────

def test_so_faz_leitura_e_nao_devolve_o_token(client_gestor, zabbix):
    resp = client_gestor.get("/api/zabbix/resumo")
    assert TOKEN not in resp.text
    assert {c["method"] for _, c in zabbix.pedidos} == {"host.get", "problem.get", "trigger.get", "item.get"}
    assert {str(r.url) for r, _ in zabbix.pedidos} == {"http://zabbix-teste/api_jsonrpc.php"}


def test_reaproveita_a_leitura_por_pouco_tempo(client_gestor, zabbix):
    client_gestor.get("/api/zabbix/resumo")
    total = len(zabbix.pedidos)
    client_gestor.get("/api/zabbix/resumo")
    assert len(zabbix.pedidos) == total


def test_sem_configuracao(client_gestor, zabbix, monkeypatch):
    monkeypatch.setattr(zabbix.servico.settings, "ZABBIX_TOKEN", "")
    resp = client_gestor.get("/api/zabbix/resumo")
    assert resp.status_code == 503
    assert "configurado" in resp.json()["detail"]


def test_token_recusado_diz_o_que_conferir(client_gestor, zabbix, monkeypatch):
    monkeypatch.setattr(zabbix.servico.settings, "ZABBIX_TOKEN", "vencido")
    resp = client_gestor.get("/api/zabbix/resumo")
    assert resp.status_code == 503
    assert "token" in resp.json()["detail"]
    assert "vencido" not in resp.text


@pytest.mark.parametrize("falha", [
    httpx.ConnectError("sem rota"),
    httpx.Response(403, text="asking for reauthentication"),
    httpx.Response(200, text="<html>proxy</html>"),
    httpx.Response(200, json=["inesperado"]),
    httpx.Response(200, json={"jsonrpc": "2.0", "result": "texto", "id": 1}),
])
def test_zabbix_fora_do_ar(client_gestor, zabbix, falha):
    zabbix.respostas["host.get"] = falha
    resp = client_gestor.get("/api/zabbix/resumo")
    assert resp.status_code == 503
    assert "Zabbix" in resp.json()["detail"]


# ── Níveis de falha ──────────────────────────────────────────────────────────

NIVEL = {"nome": "Crítica", "descricao": "Parar tudo e atender", "tom": "danger", "severidade_min": 5}


def test_gestor_cadastra_edita_e_apaga_nivel(client_gestor):
    criado = client_gestor.post("/api/zabbix/niveis", json=NIVEL)
    assert criado.status_code == 201, criado.text
    ident = criado.json()["id"]
    assert criado.json() == {"id": ident, **NIVEL}

    editado = client_gestor.put(f"/api/zabbix/niveis/{ident}", json={**NIVEL, "nome": "Urgente", "descricao": " "})
    assert editado.status_code == 200, editado.text
    assert editado.json()["nome"] == "Urgente"
    assert editado.json()["descricao"] is None
    assert [n["nome"] for n in client_gestor.get("/api/zabbix/niveis").json()] == ["Urgente"]

    assert client_gestor.delete(f"/api/zabbix/niveis/{ident}").status_code == 204
    assert client_gestor.get("/api/zabbix/niveis").json() == []
    acoes = _linhas("SELECT acao FROM audit_log WHERE entidade = 'nivel_falha' ORDER BY id")
    assert [a["acao"] for a in acoes] == ["criar", "editar", "apagar"]


def test_niveis_do_mais_grave_ao_mais_leve(client_gestor):
    for nome, severidade in (("Baixa", 2), ("Crítica", 5), ("Média", 3)):
        client_gestor.post("/api/zabbix/niveis", json={"nome": nome, "tom": "neutral", "severidade_min": severidade})
    assert [n["nome"] for n in client_gestor.get("/api/zabbix/niveis").json()] == ["Crítica", "Média", "Baixa"]


def test_tecnico_le_mas_nao_altera_niveis(client_tecnico):
    assert client_tecnico.get("/api/zabbix/niveis").status_code == 200
    assert client_tecnico.post("/api/zabbix/niveis", json=NIVEL).status_code == 403
    assert client_tecnico.put("/api/zabbix/niveis/1", json=NIVEL).status_code == 403
    assert client_tecnico.delete("/api/zabbix/niveis/1").status_code == 403


def test_aprendiz_nao_ve_niveis(client_aprendiz):
    assert client_aprendiz.get("/api/zabbix/niveis").status_code == 403


@pytest.mark.parametrize("repetido", [{"severidade_min": 4}, {"nome": "Outra"}])
def test_nivel_repetido(client_gestor, repetido):
    client_gestor.post("/api/zabbix/niveis", json=NIVEL)
    resp = client_gestor.post("/api/zabbix/niveis", json={**NIVEL, **repetido})
    assert resp.status_code == 409
    assert "Já existe" in resp.json()["detail"]


@pytest.mark.parametrize("errado", [
    {"nome": "  "}, {"nome": "x" * 41}, {"tom": "roxo"}, {"severidade_min": 6}, {"severidade_min": -1},
    {"descricao": "x" * 201}, {"extra": 1},
])
def test_nivel_invalido(client_gestor, errado):
    assert client_gestor.post("/api/zabbix/niveis", json={**NIVEL, **errado}).status_code == 422


def test_nivel_inexistente(client_gestor):
    assert client_gestor.put("/api/zabbix/niveis/999", json=NIVEL).status_code == 404
    assert client_gestor.delete("/api/zabbix/niveis/999").status_code == 404


def test_carga_inicial_nao_duplica_nem_desfaz_edicao(limpar_banco, executar_sql):
    from app.db.database_mysql import get_cursor
    from app.db.migrations import MIGRATIONS_DIR, executar_sql as executar_migracao

    texto = (MIGRATIONS_DIR / "1200_niveis_falha.sql").read_text(encoding="utf-8")
    for passo in range(2):
        with get_cursor() as cur:
            executar_migracao(cur, texto)
        if passo == 0:
            executar_sql("UPDATE niveis_falha SET nome = 'Urgente' WHERE severidade_min = 5")
    linhas = _linhas("SELECT nome, severidade_min FROM niveis_falha ORDER BY severidade_min DESC")
    assert [(r["nome"], r["severidade_min"]) for r in linhas] == [
        ("Urgente", 5), ("Alta", 4), ("Média", 3), ("Baixa", 2), ("Informativa", 0),
    ]
