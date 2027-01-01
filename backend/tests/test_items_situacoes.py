"""Contagem de equipamentos por situação (`GET /api/items/situacoes`)."""


def test_conta_por_situacao_com_os_filtros_da_tela(client_aprendiz, criar_item, executar_sql):
    a = criar_item(tipo="Notebook")["id"]
    b = criar_item(tipo="Notebook")["id"]
    criar_item(tipo="Desktop")
    baixado = criar_item(tipo="Notebook")["id"]
    executar_sql("UPDATE items SET status = 'Disponível'")
    executar_sql("UPDATE items SET status = 'Indisponível' WHERE id = %s", (b,))
    executar_sql("UPDATE items SET is_active = 0 WHERE id = %s", (baixado,))

    assert client_aprendiz.get("/api/items/situacoes").json() == {"Disponível": 2, "Indisponível": 1}
    r = client_aprendiz.get("/api/items/situacoes", params={"tipo": "Notebook"})
    assert r.json() == {"Disponível": 1, "Indisponível": 1}
    r = client_aprendiz.get("/api/items/situacoes", params={"search": str(a)})
    assert r.json()["Disponível"] >= 1
    assert client_aprendiz.get("/api/items/situacoes", params={"revenda": "Nenhuma"}).json() == {}


def test_situacoes_exige_login(client):
    assert client.get("/api/items/situacoes").status_code == 401
