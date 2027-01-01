"""Chamados da TI: abrir, atender, encerrar e consultar."""
import pytest

pytestmark = pytest.mark.integration


@pytest.fixture
def pessoa(client_gestor, unidade):
    resp = client_gestor.post("/api/colaboradores", json={
        "cpf": "52998224725", "nome": "Ana Souza", "cargo": "Vendedora", "unidade_id": unidade["id"],
    })
    assert resp.status_code == 201, resp.text
    return resp.json()


def _abrir(cliente, **extra):
    resp = cliente.post("/api/chamados", json={"titulo": "Não liga", "categoria": "computador", **extra})
    assert resp.status_code == 201, resp.text
    return resp.json()


def _andar(cliente, chamado_id, **corpo):
    return cliente.post(f"/api/chamados/{chamado_id}/andamentos", json=corpo)


def test_so_a_ti_mexe_em_chamados(client_aprendiz, client_porteiro):
    for cliente in (client_aprendiz, client_porteiro):
        assert cliente.get("/api/chamados").status_code == 403
        assert cliente.post("/api/chamados", json={"titulo": "X", "categoria": "outro"}).status_code == 403


def test_abre_ligado_a_pessoa_e_ao_equipamento(client_tecnico, pessoa, item_disponivel, unidade):
    c = _abrir(client_tecnico, colaborador_id=pessoa["id"], item_id=item_disponivel["id"], prioridade="alta", descricao=" Tela preta ")
    assert (c["status"], c["prioridade"], c["descricao"]) == ("aberto", "alta", "Tela preta")
    assert (c["colaborador_nome"], c["item_id"], c["responsavel"]) == ("Ana Souza", item_disponivel["id"], None)
    # Sem unidade informada, vale a da pessoa.
    assert (c["unidade_id"], c["unidade_nome"]) == (unidade["id"], unidade["nome"])
    assert c["andamentos"] == []


@pytest.mark.parametrize("corpo", [
    {"titulo": "  "}, {"titulo": "x" * 151}, {"categoria": "naves"}, {"prioridade": "ontem"},
    {"colaborador_id": 9999}, {"item_id": 9999}, {"descricao": "x" * 2001},
])
def test_dados_invalidos(client_tecnico, corpo):
    resp = client_tecnico.post("/api/chamados", json={"titulo": "Teste", "categoria": "rede", **corpo})
    assert resp.status_code == 422, resp.text


def test_atendimento_do_inicio_ao_fim(client_tecnico, client_gestor, usuario_tecnico):
    ident = _abrir(client_gestor)["id"]
    c = _andar(client_tecnico, ident, assumir=True).json()
    assert (c["status"], c["responsavel"]) == ("em_atendimento", usuario_tecnico["username"])
    c = _andar(client_tecnico, ident, texto="Pedi a fonte nova", para_status="aguardando").json()
    assert (c["status"], c["andamentos"][-1]["texto"]) == ("aguardando", "Pedi a fonte nova")

    sem_solucao = _andar(client_tecnico, ident, para_status="resolvido")
    assert (sem_solucao.status_code, sem_solucao.json()["detail"]) == (422, "Conte como o chamado foi resolvido.")
    c = _andar(client_tecnico, ident, texto="Troquei a fonte", para_status="resolvido").json()
    assert (c["status"], c["solucao"], c["encerrado_por"]) == ("resolvido", "Troquei a fonte", usuario_tecnico["username"])
    assert c["encerrado_em"]
    assert [a["para_status"] for a in c["andamentos"]] == ["em_atendimento", "aguardando", "resolvido"]

    # Voltou a dar problema: reabre e a solução antiga fica só na conversa.
    c = _andar(client_tecnico, ident, texto="Desligou de novo", para_status="em_atendimento").json()
    assert (c["status"], c["encerrado_em"], c["solucao"]) == ("em_atendimento", None, None)


def test_andamento_vazio_e_chamado_inexistente(client_tecnico):
    ident = _abrir(client_tecnico)["id"]
    assert _andar(client_tecnico, ident).status_code == 422
    assert _andar(client_tecnico, ident, para_status="cancelado").status_code == 422
    assert _andar(client_tecnico, 999, texto="oi").status_code == 404
    assert client_tecnico.get("/api/chamados/999").status_code == 404
    assert client_tecnico.put("/api/chamados/999", json={"titulo": "x"}).status_code == 404


def test_lista_filtra_e_poe_o_urgente_primeiro(client_tecnico, client_gestor, pessoa, item_disponivel):
    a = _abrir(client_gestor, titulo="Mouse", prioridade="baixa")["id"]
    b = _abrir(client_gestor, titulo="Servidor parado", prioridade="urgente", colaborador_id=pessoa["id"], item_id=item_disponivel["id"])["id"]
    c = _abrir(client_gestor, titulo="Resolvido já")["id"]
    _andar(client_gestor, c, texto="ok", para_status="resolvido")
    _andar(client_tecnico, a, assumir=True)

    def ids(**params):
        r = client_tecnico.get("/api/chamados", params=params).json()
        assert r["total"] == len(r["items"])
        return [x["id"] for x in r["items"]]

    assert ids() == [b, a]  # sem filtro: só os abertos
    assert ids(situacao="encerrados") == [c]
    assert sorted(ids(situacao="todos")) == [a, b, c]
    assert ids(meus=True) == [a]
    assert ids(colaborador_id=pessoa["id"]) == [b]
    assert ids(item_id=item_disponivel["id"]) == [b]
    assert ids(busca="ana sou") == [b]
    assert ids(busca=f"#{a}") == [a]
    assert ids(busca="100%") == []


def test_resumo(client_tecnico):
    _abrir(client_tecnico, prioridade="urgente")
    b = _abrir(client_tecnico, categoria="rede")["id"]
    _andar(client_tecnico, b, texto="cabo", para_status="resolvido")
    r = client_tecnico.get("/api/chamados/resumo").json()
    assert (r["abertos"], r["urgentes"], r["sem_responsavel"], r["resolvidos_30d"]) == (1, 1, 1, 1)
    assert r["tempo_medio_horas"] == 0
    assert r["por_categoria"] == [{"categoria": "computador", "total": 1}, {"categoria": "rede", "total": 1}]


def test_edicao_e_auditoria(client_tecnico, client_gestor, pessoa):
    ident = _abrir(client_tecnico, colaborador_id=pessoa["id"])["id"]
    r = client_tecnico.put(f"/api/chamados/{ident}", json={"prioridade": "urgente", "colaborador_id": None})
    assert (r.status_code, r.json()["prioridade"], r.json()["colaborador_id"]) == (200, "urgente", None)
    assert client_tecnico.put(f"/api/chamados/{ident}", json={}).status_code == 400
    acoes = [x["acao"] for x in client_gestor.get("/api/audit", params={"entidade": "chamado"}).json()["items"]]
    assert sorted(acoes) == ["criar", "editar"]
