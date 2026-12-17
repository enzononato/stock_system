import pytest
pytestmark = pytest.mark.integration

def test_cadastro_verificacao_e_historico(client_gestor, client_tecnico, criar_unidade):
    unidade=criar_unidade()
    base={"tipo":"camera","nome":"Portão","unidade_id":unidade["id"],"ip":"10.0.0.10"}
    resposta=client_tecnico.post("/api/infraestrutura",json=base)
    assert resposta.status_code==201, resposta.text
    id=resposta.json()["id"]
    lista=client_gestor.get("/api/infraestrutura").json()
    assert lista["items"][0]["status"]=="nao_verificado"
    url=f"/api/infraestrutura/{id}/verificacoes"
    assert client_tecnico.post(url,json={"status":"operacional","observacao":"Imagem e gravação conferidas pelo TI"}).status_code==201
    assert client_tecnico.get(url).json()[0]["verificado_por"]
    assert client_gestor.get("/api/infraestrutura").json()["items"][0]["status"]=="operacional"
    assert client_tecnico.put(f"/api/infraestrutura/{id}",json=base).status_code==200
    assert client_gestor.get("/api/infraestrutura").json()["items"][0]["status"]=="nao_verificado"
    assert len(client_tecnico.get(url).json())==1

def test_escopo_e_gravador_da_mesma_unidade(client_gestor,client_aprendiz,usuario_aprendiz,criar_unidade):
    uma,outra=criar_unidade(),criar_unidade()
    base={"tipo":"gravador","nome":"NVR","unidade_id":outra["id"]}
    id=client_gestor.post("/api/infraestrutura",json=base).json()["id"]
    assert client_aprendiz.post("/api/infraestrutura",json=base).status_code==403
    assert client_aprendiz.get("/api/infraestrutura").status_code==403
    assert client_gestor.put(f"/api/users/{usuario_aprendiz['id']}/unidade",json={"unidade_id":uma["id"]}).status_code==200
    assert client_aprendiz.get("/api/infraestrutura").json()["total"]==0
    assert client_aprendiz.get(f"/api/infraestrutura/{id}/verificacoes").status_code==404
    assert client_gestor.post("/api/infraestrutura",json={**base,"tipo":"camera","unidade_id":uma["id"],"gravador_id":id}).status_code==422
    assert client_gestor.post("/api/infraestrutura",json={**base,"ip":"inválido"}).status_code==422
    assert client_gestor.post(f"/api/infraestrutura/{id}/verificacoes",json={"status":"operacional","observacao":"  "}).status_code==422
