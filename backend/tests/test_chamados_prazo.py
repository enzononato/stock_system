"""Prazo dos chamados: conta no expediente, para enquanto aguarda e avisa antes de vencer."""
from datetime import datetime, time, timedelta

import pytest

from app.core.expediente import Expediente, prazo

UTIL = Expediente(time(8), time(18), frozenset({1, 2, 3, 4, 5}))
SEXTA_17H = datetime(2027, 1, 8, 17, 0)


@pytest.mark.unit
@pytest.mark.parametrize("inicio, horas, expediente, pausas, esperado", [
    # Dentro do mesmo dia
    (datetime(2027, 1, 6, 9, 0), 4, UTIL, [], datetime(2027, 1, 6, 13, 0)),
    # Sexta no fim do dia: 1 h na sexta e 3 h na segunda
    (SEXTA_17H, 4, UTIL, [], datetime(2027, 1, 11, 11, 0)),
    # Sem expediente, o relógio não para
    (SEXTA_17H, 4, None, [], datetime(2027, 1, 8, 21, 0)),
    # Aberto de madrugada e no domingo: começa a contar quando a TI chega
    (datetime(2027, 1, 6, 3, 0), 1, UTIL, [], datetime(2027, 1, 6, 9, 0)),
    (datetime(2027, 1, 10, 15, 0), 10, UTIL, [], datetime(2027, 1, 11, 18, 0)),
    # Duas horas aguardando a pessoa empurram o prazo duas horas
    (datetime(2027, 1, 6, 9, 0), 4, UTIL, [(datetime(2027, 1, 6, 10, 0), datetime(2027, 1, 6, 12, 0))], datetime(2027, 1, 6, 15, 0)),
    # Espera que atravessa a noite só desconta o horário de trabalho
    (datetime(2027, 1, 6, 9, 0), 4, UTIL, [(datetime(2027, 1, 6, 12, 0), datetime(2027, 1, 7, 9, 0))], datetime(2027, 1, 7, 10, 0)),
    # Espera depois do vencimento não perdoa o atraso
    (datetime(2027, 1, 6, 9, 0), 1, UTIL, [(datetime(2027, 1, 6, 12, 0), datetime(2027, 1, 6, 13, 0))], datetime(2027, 1, 6, 10, 0)),
])
def test_conta_do_prazo(inicio, horas, expediente, pausas, esperado):
    assert prazo(inicio, horas, expediente, pausas) == esperado


@pytest.fixture
def relogio(monkeypatch):
    """Hora que o teste controla. Começa numa quarta-feira, às 9h."""
    class Relogio:
        agora = datetime(2027, 1, 6, 9, 0)

        def avancar(self, **quanto):
            self.agora += timedelta(**quanto)

    r = Relogio()
    monkeypatch.setattr("app.db.chamado_db.agora_local", lambda: r.agora)
    monkeypatch.setattr("app.services.prazos.agora_local", lambda: r.agora)
    return r


def _abrir(cliente, **extra):
    resp = cliente.post("/api/chamados", json={"titulo": "Não liga", "categoria": "computador", **extra})
    assert resp.status_code == 201, resp.text
    return resp.json()


def _andar(cliente, ident, **corpo):
    resp = cliente.post(f"/api/chamados/{ident}/andamentos", json=corpo)
    assert resp.status_code == 200, resp.text
    return resp.json()


@pytest.mark.integration
def test_cada_prioridade_tem_o_seu_prazo_e_mudar_refaz_a_conta(client_tecnico, relogio):
    c = _abrir(client_tecnico)
    assert (c["prazo_em"], c["atrasado"]) == ("2027-01-08T13:00:00", False)  # 24 h de trabalho
    relogio.avancar(hours=3)
    c = client_tecnico.put(f"/api/chamados/{c['id']}", json={"prioridade": "alta"}).json()
    assert c["prazo_em"] == "2027-01-06T17:00:00"  # 8 h desde a abertura, não desde a mudança
    c = client_tecnico.put(f"/api/chamados/{c['id']}", json={"prioridade": "urgente"}).json()
    assert c["prazo_em"] == "2027-01-06T13:00:00"


@pytest.mark.integration
def test_relogio_para_enquanto_aguarda_e_enquanto_esta_encerrado(client_tecnico, relogio):
    ident = _abrir(client_tecnico, prioridade="alta")["id"]
    relogio.avancar(hours=1)
    _andar(client_tecnico, ident, para_status="aguardando")
    relogio.avancar(days=1)  # quinta, 10h: passou do prazo original, mas parado
    c = client_tecnico.get(f"/api/chamados/{ident}").json()
    assert (c["status"], c["atrasado"]) == ("aguardando", False)
    assert client_tecnico.get("/api/chamados", params={"situacao": "atrasados"}).json()["total"] == 0

    c = _andar(client_tecnico, ident, para_status="em_atendimento")
    assert (c["prazo_em"], c["atrasado"]) == ("2027-01-07T17:00:00", False)  # usou 1 h; faltam 7 h
    relogio.avancar(hours=8)
    assert client_tecnico.get(f"/api/chamados/{ident}").json()["atrasado"] is True

    c = _andar(client_tecnico, ident, texto="Troquei", para_status="resolvido")
    assert c["atrasado"] is True
    relogio.avancar(days=5)
    c = _andar(client_tecnico, ident, para_status="aberto")
    assert c["prazo_em"] == "2027-01-07T17:00:00" and c["atrasado"] is True


@pytest.mark.integration
def test_lista_e_numeros_dos_atrasados(client_tecnico, relogio):
    atrasado = _abrir(client_tecnico, titulo="Servidor parado", prioridade="urgente")["id"]
    no_prazo = _abrir(client_tecnico, titulo="Mouse")["id"]
    fora = _abrir(client_tecnico, titulo="Rede", prioridade="urgente")["id"]
    _andar(client_tecnico, no_prazo, texto="Troquei", para_status="resolvido")
    relogio.avancar(hours=5)
    _andar(client_tecnico, fora, texto="Cabo", para_status="resolvido")

    lista = client_tecnico.get("/api/chamados", params={"situacao": "atrasados"}).json()
    assert [(c["id"], c["atrasado"]) for c in lista["items"]] == [(atrasado, True)]
    resumo = client_tecnico.get("/api/chamados/resumo").json()
    assert (resumo["atrasados"], resumo["resolvidos_30d"], resumo["no_prazo_pct"]) == (1, 2, 50)


PRAZOS = {
    "prazos": [
        {"prioridade": "urgente", "horas": 2, "corrido": False},
        {"prioridade": "alta", "horas": 8, "corrido": False},
        {"prioridade": "normal", "horas": 5, "corrido": False},
        {"prioridade": "baixa", "horas": 50, "corrido": False},
    ],
    "expediente": {"inicio": "07:30", "fim": "17:30", "dias": [1, 2, 3, 4, 5, 6]},
    "avisar_antes_min": 30,
}


@pytest.mark.integration
def test_gestor_muda_os_prazos_e_os_abertos_seguem_a_regra_nova(client_gestor, client_tecnico, client_aprendiz, relogio):
    ident = _abrir(client_tecnico)["id"]
    padrao = client_tecnico.get("/api/chamados/prazos").json()
    assert {p["prioridade"]: (p["horas"], p["corrido"]) for p in padrao["prazos"]} == {
        "urgente": (4, True), "alta": (8, False), "normal": (24, False), "baixa": (40, False),
    }
    assert padrao["expediente"] == {"inicio": "08:00", "fim": "18:00", "dias": [1, 2, 3, 4, 5]}

    assert client_aprendiz.get("/api/chamados/prazos").status_code == 403
    assert client_tecnico.put("/api/chamados/prazos", json=PRAZOS).status_code == 403
    resp = client_gestor.put("/api/chamados/prazos", json=PRAZOS)
    assert (resp.status_code, resp.json()) == (200, PRAZOS)
    assert client_tecnico.get(f"/api/chamados/{ident}").json()["prazo_em"] == "2027-01-06T14:00:00"
    acoes = client_gestor.get("/api/audit", params={"entidade": "chamado_prazos"}).json()["items"]
    assert [a["acao"] for a in acoes] == ["editar"]


@pytest.mark.integration
@pytest.mark.parametrize("mudanca", [
    {"expediente": {"inicio": "18:00", "fim": "08:00", "dias": [1]}},
    {"expediente": {"inicio": "08:00", "fim": "18:00", "dias": []}},
    {"expediente": {"inicio": "08:00", "fim": "18:00", "dias": [8]}},
    {"expediente": {"inicio": "8h", "fim": "18:00", "dias": [1]}},
    {"prazos": PRAZOS["prazos"][:3]},
    {"prazos": [*PRAZOS["prazos"][:3], {"prioridade": "baixa", "horas": 0, "corrido": False}]},
    {"avisar_antes_min": -1},
])
def test_prazos_invalidos(client_gestor, mudanca):
    assert client_gestor.put("/api/chamados/prazos", json={**PRAZOS, **mudanca}).status_code == 422


@pytest.mark.integration
def test_avisa_uma_vez_antes_de_vencer(client_tecnico, usuario_tecnico, relogio, executar_sql, monkeypatch):
    from app.services import mail, prazos

    enviados = []
    monkeypatch.setattr(mail, "send_mail", lambda para, assunto, html, text=None: enviados.append((para, assunto, html)))
    executar_sql("UPDATE usuarios SET email = 'tecnico@revalle.com.br' WHERE username = %s", (usuario_tecnico["username"],))
    executar_sql("INSERT INTO alerta_destinatarios (email) VALUES ('ti@revalle.com.br')")
    meu = _abrir(client_tecnico, titulo="Impressora <b>", prioridade="alta")["id"]
    _andar(client_tecnico, meu, assumir=True)
    _abrir(client_tecnico, titulo="Sem dono", prioridade="alta")

    prazos.conferir()
    assert enviados == []  # faltam 8 h
    relogio.avancar(hours=7, minutes=30)
    prazos.conferir()
    prazos.conferir()
    assert sorted(e[0] for e in enviados) == [["tecnico@revalle.com.br"], ["ti@revalle.com.br"]]
    do_tecnico = next(e for e in enviados if e[0] == ["tecnico@revalle.com.br"])
    assert f"#{meu}" in do_tecnico[2] and "17:00" in do_tecnico[2] and "Impressora &lt;b&gt;" in do_tecnico[2]


@pytest.mark.integration
def test_email_fora_do_ar_tenta_de_novo_e_chamado_antigo_ganha_prazo(client_tecnico, relogio, executar_sql, monkeypatch):
    from app.services import mail, prazos

    executar_sql("INSERT INTO alerta_destinatarios (email) VALUES ('ti@revalle.com.br')")
    ident = _abrir(client_tecnico, prioridade="alta")["id"]
    executar_sql("UPDATE chamados SET prazo_em = NULL")
    relogio.avancar(hours=8)

    def falha(*_, **__):
        raise mail.MailError("fora")

    monkeypatch.setattr(mail, "send_mail", falha)
    prazos.conferir()
    assert client_tecnico.get(f"/api/chamados/{ident}").json()["prazo_em"] == "2027-01-06T17:00:00"
    enviados = []
    monkeypatch.setattr(mail, "send_mail", lambda *a, **k: enviados.append(a))
    prazos.conferir()
    assert len(enviados) == 1


