"""Portal do colaborador: entra com um código do e-mail e cuida só dos próprios chamados."""
import re

import pytest

from tests.fixtures_auth import linhas_auditoria
from tests.fixtures_termos import criar_colaborador  # noqa: F401

pytestmark = pytest.mark.integration

EMAIL = "maria.souza@gmail.com"
JOAO = {"cpf": "11144477735", "nome": "João Lima", "email": "joao.lima@revalle.com.br"}


@pytest.fixture(autouse=True)
def portal_ligado(monkeypatch):
    from app.core import config
    from app.services import mail

    monkeypatch.setattr(config.settings, "CHAMADOS_PORTAL_ENABLED", True)
    mail.limpar_outbox()
    yield
    mail.limpar_outbox()


@pytest.fixture
def maria(criar_colaborador):  # noqa: F811
    return criar_colaborador()


def _caixa():
    from app.services.mail import outbox

    return outbox


def _pedir(cliente, email=EMAIL):
    resp = cliente.post("/api/portal/codigo", json={"email": email})
    assert resp.status_code == 202, resp.text
    return resp.json()


def _codigo() -> str:
    return re.search(r"\b\d{6}\b", _caixa()[-1].text).group()


def _passar_um_minuto(executar_sql):
    executar_sql("UPDATE portal_codigos SET criado_em = criado_em - INTERVAL 61 SECOND")


def _entrar(cliente, email=EMAIL):
    _pedir(cliente, email)
    resp = cliente.post("/api/portal/entrar", json={"email": email, "codigo": _codigo()})
    assert resp.status_code == 200, resp.text
    return resp.json()


def _abrir(cliente, **extra):
    resp = cliente.post("/api/portal/chamados", json={"titulo": "Não liga", "categoria": "computador", **extra})
    assert resp.status_code == 201, resp.text
    return resp.json()


def _errado(codigo: str) -> str:
    return f"{(int(codigo) + 1) % 10**6:06d}"


# ---------- entrada ----------

def test_desligado_nao_responde_nada(client, maria, monkeypatch):
    from app.core import config

    monkeypatch.setattr(config.settings, "CHAMADOS_PORTAL_ENABLED", False)
    assert client.post("/api/portal/codigo", json={"email": EMAIL}).status_code == 404
    assert client.get("/api/portal/eu").status_code == 404
    assert not _caixa()


def test_entra_com_o_codigo_do_email(client, maria):
    assert client.get("/api/portal/eu").status_code == 401
    _pedir(client, f"  {EMAIL.upper()} ")
    assert [m.to for m in _caixa()] == [[EMAIL]]
    resp = client.post("/api/portal/entrar", json={"email": EMAIL, "codigo": _codigo()})
    assert (resp.status_code, resp.json()["nome"]) == (200, "Maria Souza")
    cookie = resp.headers["set-cookie"].lower()
    assert all(parte in cookie for parte in ("httponly", "samesite=strict", "path=/api/portal"))
    assert "cpf" not in resp.text and "52998224725" not in resp.text
    assert client.get("/api/portal/eu").json()["nome"] == "Maria Souza"
    assert client.post("/api/portal/sair").status_code == 204
    assert client.get("/api/portal/eu").status_code == 401


@pytest.mark.parametrize("ficha", [
    None,                                                    # ninguém com esse e-mail
    {"situacao": "desligado"},                               # já saiu da empresa
])
def test_resposta_igual_para_quem_nao_pode_entrar(client, criar_colaborador, ficha):  # noqa: F811
    criar_colaborador(**JOAO)
    conhecida = _pedir(client, JOAO["email"])
    _caixa().clear()
    if ficha:
        criar_colaborador(**ficha)
    assert _pedir(client) == conhecida
    assert not _caixa()
    assert client.post("/api/portal/entrar", json={"email": EMAIL, "codigo": "123456"}).status_code == 400


def test_email_dividido_por_duas_pessoas_nao_entra(client, maria, criar_colaborador):  # noqa: F811
    criar_colaborador(**{**JOAO, "email": EMAIL})
    _pedir(client)
    assert not _caixa()


def test_codigo_errado_vencido_ou_repetido(client, maria, executar_sql):
    _pedir(client)
    codigo = _codigo()
    tentar = lambda c: client.post("/api/portal/entrar", json={"email": EMAIL, "codigo": c})  # noqa: E731
    respostas = [tentar(_errado(codigo)) for _ in range(5)]
    # Depois de 5 erros nem o certo serve, e a resposta é sempre a mesma.
    respostas.append(tentar(codigo))
    assert {(r.status_code, r.json()["detail"]) for r in respostas} == {(400, "Código inválido ou vencido. Confira ou peça outro.")}

    _passar_um_minuto(executar_sql)
    _pedir(client)
    executar_sql("UPDATE portal_codigos SET expira_em = criado_em - INTERVAL 1 MINUTE")
    assert tentar(_codigo()).status_code == 400

    _passar_um_minuto(executar_sql)
    _pedir(client)
    assert tentar(_codigo()).status_code == 200
    assert tentar(_codigo()).status_code == 400


def test_pedir_de_novo_respeita_o_intervalo_e_o_limite_do_dia(client, maria, executar_sql):
    _pedir(client)
    _pedir(client)
    assert len(_caixa()) == 1
    for _ in range(14):
        _passar_um_minuto(executar_sql)
        _pedir(client)
    assert len(_caixa()) == 10


def test_codigo_que_nao_saiu_pode_ser_pedido_de_novo(client, maria, monkeypatch):
    from app.services import mail, portal

    def cai(*a, **k):
        raise mail.MailError("servidor fora")

    with monkeypatch.context() as m:
        m.setattr(portal.mail, "send_mail", cai)
        _pedir(client)
    _pedir(client)
    assert len(_caixa()) == 1


def test_limite_de_pedidos_por_endereco(client, maria, monkeypatch):
    from app.core import config

    monkeypatch.setattr(config.settings, "PORTAL_RATE_LIMIT", "2/minute")
    codigos = [client.post("/api/portal/codigo", json={"email": "x@revalle.com.br"}).status_code for _ in range(3)]
    assert codigos == [202, 202, 429]


def test_corpo_grande_nem_e_lido(client):
    resp = client.post("/api/portal/codigo", json={"email": "x" * 70_000})
    assert resp.status_code == 413


@pytest.mark.parametrize("mudanca", ["situacao = 'desligado'", "email = 'outra@revalle.com.br'"])
def test_quem_saiu_ou_trocou_de_email_perde_a_entrada(client, maria, executar_sql, mudanca):
    _entrar(client)
    executar_sql(f"UPDATE colaboradores SET {mudanca}")
    assert client.get("/api/portal/eu").status_code == 401


def test_a_entrada_do_portal_nao_abre_o_sistema(client, client_tecnico, maria):
    _entrar(client)
    passe = client.cookies.get("portal_chamados")
    assert client.get("/api/chamados", headers={"Authorization": f"Bearer {passe}"}).status_code == 401
    # E o login do sistema não serve de entrada no portal.
    client.cookies.clear()
    assert client_tecnico.get("/api/portal/eu").status_code == 401
    forjado = client.get("/api/portal/eu", headers={"Cookie": "portal_chamados=qualquer.coisa.aqui"})
    assert (forjado.status_code, forjado.json()["detail"]) == (401, "Entre de novo para continuar.")


# ---------- chamados ----------

@pytest.fixture
def notebook(criar_item, executar_sql, maria):
    item = criar_item(tipo="Notebook", brand="Dell", model="Latitude")
    executar_sql("UPDATE items SET colaborador_id = %s, status = 'Indisponível' WHERE id = %s", (maria["id"], item["id"]))
    return item


def test_abre_com_o_proprio_equipamento_e_avisa_a_ti(client, client_gestor, client_tecnico, maria, notebook, item_disponivel):
    client_gestor.put("/api/alertas/destinatarios", json={"emails": ["ti@revalle.com.br"]})
    eu = _entrar(client)
    assert [e["id"] for e in eu["equipamentos"]] == [notebook["id"]]
    _caixa().clear()

    alheio = client.post("/api/portal/chamados", json={"titulo": "X", "categoria": "outro", "item_id": item_disponivel["id"]})
    assert alheio.status_code == 422

    c = _abrir(client, item_id=notebook["id"], descricao=" Fica preto ", parado=True)
    assert (c["status"], c["descricao"], c["passos"]) == ("aberto", "Fica preto", [])
    assert not {"responsavel", "aberto_por", "prioridade", "colaborador_id"} & c.keys()
    assert [(m.to, f"#{c['id']}" in m.subject) for m in _caixa()] == [(["ti@revalle.com.br"], True)]

    na_ti = client_tecnico.get(f"/api/chamados/{c['id']}").json()
    assert (na_ti["origem"], na_ti["prioridade"], na_ti["aberto_por"]) == ("portal", "alta", "Maria Souza")
    assert (na_ti["colaborador_id"], na_ti["item_id"]) == (maria["id"], notebook["id"])
    assert na_ti["prazo_em"]
    registro = linhas_auditoria("chamado", "criar")[-1]
    assert (registro["username"], registro["papel"], registro["usuario_id"]) == ("Maria Souza", "Colaborador", None)


def test_so_ve_o_que_ela_mesma_abriu(client, client_tecnico, maria, criar_colaborador):  # noqa: F811
    da_ti = client_tecnico.post("/api/chamados", json={
        "titulo": "Anotação da TI", "categoria": "outro", "colaborador_id": maria["id"],
    }).json()
    _entrar(client)
    meu = _abrir(client)
    assert [c["id"] for c in client.get("/api/portal/chamados").json()] == [meu["id"]]
    assert client.get(f"/api/portal/chamados/{da_ti['id']}").status_code == 404

    criar_colaborador(**JOAO)
    _entrar(client, JOAO["email"])
    assert client.get("/api/portal/chamados").json() == []
    assert client.get(f"/api/portal/chamados/{meu['id']}").status_code == 404
    assert client.post(f"/api/portal/chamados/{meu['id']}/respostas", json={"texto": "oi"}).status_code == 404


def test_conversa_com_a_ti(client, client_tecnico, maria):
    _entrar(client)
    ident = _abrir(client)["id"]
    _caixa().clear()
    na_ti = f"/api/chamados/{ident}/andamentos"
    client_tecnico.post(na_ti, json={"assumir": True})
    client_tecnico.post(na_ti, json={"texto": "Já é a terceira vez", "interno": True})
    assert not _caixa()  # assumir e nota da TI não viram e-mail
    client_tecnico.post(na_ti, json={"texto": "Qual luz acende?", "para_status": "aguardando"})
    assert [m.to for m in _caixa()] == [[EMAIL]]
    assert "Qual luz acende?" in _caixa()[0].text and f"/ajuda/{ident}" in _caixa()[0].text

    c = client.get(f"/api/portal/chamados/{ident}").json()
    assert [(p["texto"], p["para_status"], p["meu"]) for p in c["passos"]] == [
        (None, "em_atendimento", False), ("Qual luz acende?", "aguardando", False),
    ]
    assert "terceira" not in str(c)

    # A resposta dela tira o chamado da espera.
    c = client.post(f"/api/portal/chamados/{ident}/respostas", json={"texto": "A laranja"}).json()
    assert (c["status"], c["passos"][-1]["texto"], c["passos"][-1]["meu"]) == ("em_atendimento", "A laranja", True)
    visto_pela_ti = client_tecnico.get(f"/api/chamados/{ident}").json()["andamentos"]
    assert [(a["interno"], a["pelo_colaborador"]) for a in visto_pela_ti] == [
        (False, False), (True, False), (False, False), (False, True),
    ]
    assert visto_pela_ti[-1]["por_usuario"] == "Maria Souza"


def test_resolvido_so_volta_se_ela_disser_que_nao_resolveu(client, client_tecnico, maria):
    _entrar(client)
    ident = _abrir(client)["id"]
    responder = lambda **corpo: client.post(f"/api/portal/chamados/{ident}/respostas", json=corpo)  # noqa: E731
    assert responder(texto="  ").status_code == 422
    client_tecnico.post(f"/api/chamados/{ident}/andamentos", json={"texto": "Trocada a fonte", "para_status": "resolvido"})
    assert responder(texto="obrigada").status_code == 409
    assert responder(texto="Continua igual", reabrir=True).json()["status"] == "aberto"
    client_tecnico.post(f"/api/chamados/{ident}/andamentos", json={"texto": "Repetido", "para_status": "cancelado"})
    assert responder(texto="De novo", reabrir=True).status_code == 409


def test_nao_empilha_chamados_sem_fim(client, maria):
    _entrar(client)
    for _ in range(10):
        _abrir(client)
    resp = client.post("/api/portal/chamados", json={"titulo": "Mais um", "categoria": "outro"})
    assert resp.status_code == 409


def test_a_ti_sabe_se_o_portal_esta_ligado(client_tecnico, monkeypatch):
    from app.core import config

    assert client_tecnico.get("/api/chamados/resumo").json()["portal_ligado"] is True
    monkeypatch.setattr(config.settings, "CHAMADOS_PORTAL_ENABLED", False)
    assert client_tecnico.get("/api/chamados/resumo").json()["portal_ligado"] is False
