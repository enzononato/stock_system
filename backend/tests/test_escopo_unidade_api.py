def test_vinculo_da_unidade_restringe_estoque_com_o_mesmo_token(
    client_gestor, client_aprendiz, client_tecnico, usuario_aprendiz, criar_unidade, criar_item
):
    origem, outra = criar_unidade(), criar_unidade()
    local = criar_item(revenda=origem["nome"])
    externo = criar_item(revenda=outra["nome"])

    assert client_aprendiz.get("/api/items").status_code == 403
    url = f"/api/users/{usuario_aprendiz['id']}/unidade"
    assert client_tecnico.put(url, json={"unidade_id": origem["id"]}).status_code == 403
    assert client_gestor.put(url, json={"unidade_id": origem["id"]}).status_code == 200

    estoque = client_aprendiz.get("/api/items", params={"revenda": outra["nome"]})
    assert estoque.status_code == 200
    assert estoque.json()["total"] == 1
    assert [item["id"] for item in estoque.json()["items"]] == [local["id"]]
    assert client_aprendiz.get(f"/api/items/{externo['id']}").status_code == 404
    assert client_tecnico.get(f"/api/items/{externo['id']}").status_code == 200

    assert client_gestor.put(url, json={"unidade_id": outra["id"]}).status_code == 200
    assert client_aprendiz.get(f"/api/items/{local['id']}").status_code == 404
    assert client_aprendiz.get(f"/api/items/{externo['id']}").status_code == 200
