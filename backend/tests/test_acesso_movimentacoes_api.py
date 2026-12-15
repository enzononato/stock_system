def test_movimentacao_gera_tarefa_de_bloqueio_e_retorno(
    client_tecnico, client_aprendiz, client_gestor
):
    colaborador = client_gestor.post(
        "/api/colaboradores", json={"cpf": "52998224725", "nome": "Pessoa de Teste"}
    ).json()
    sistema = client_gestor.post("/api/acessos/sistemas", json={"nome": "VPN"}).json()
    url = "/api/acessos/movimentacoes"
    dados = {
        "colaborador_id": colaborador["id"], "sistema_id": sistema["id"],
        "tipo": "ferias", "inicio": "2030-07-01", "retorno": "2030-07-15",
    }
    assert client_aprendiz.post(url, json=dados).status_code == 403
    resp = client_tecnico.post(url, json=dados)
    assert resp.status_code == 201, resp.text
    tarefas = resp.json()
    assert [(t["acao"], t["prazo"]) for t in tarefas] == [
        ("bloquear", "2030-07-01"), ("liberar", "2030-07-15"),
    ]
    tarefa = tarefas[0]["id"]
    assert client_tecnico.patch(f"{url}/{tarefa}/concluir").status_code == 200
    assert client_tecnico.patch(f"{url}/{tarefa}/concluir").status_code == 200
    pendentes = client_tecnico.get(url, params={"ate": "2030-07-15"}).json()
    assert [t["id"] for t in pendentes] == [tarefas[1]["id"]]
