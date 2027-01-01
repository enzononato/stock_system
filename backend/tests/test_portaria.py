"""Agente de portaria (papel `Portaria`): só câmeras, login e o próprio perfil.

O bloqueio é por padrão: `get_current_user` recusa o porteiro, e só as rotas que usam
`usuario_qualquer_papel` o aceitam. O teste de varredura garante que uma rota nova
também nasça fechada para ele.
"""
import re

import pytest
from fastapi.routing import APIRoute

from tests.fixtures_auth import linhas_auditoria  # noqa: F401

pytestmark = pytest.mark.integration

# Rotas autenticadas que o porteiro PODE usar.
LIBERADAS = re.compile(r"^/api/(auth/me|perfil(/.*)?|cameras(/.*)?)$")


def _rotas_autenticadas(app):
    for rota in app.routes:
        if not isinstance(rota, APIRoute):
            continue
        for metodo in sorted(rota.methods - {"HEAD", "OPTIONS"}):
            yield metodo, re.sub(r"\{[^}]+\}", "1", rota.path), rota.path


def test_porteiro_bloqueado_em_tudo_que_nao_e_camera(_fastapi_app, client, client_porteiro):
    verificadas = 0
    for metodo, caminho, modelo in _rotas_autenticadas(_fastapi_app):
        # No portal quem entra é o colaborador, com o código do e-mail: login do sistema não vale lá.
        if LIBERADAS.match(modelo) or modelo.startswith("/api/portal/"):
            continue
        anonimo = client.request(metodo, caminho)
        if anonimo.status_code != 401:
            continue  # rota pública (login, webhook, coletor...): não é do escopo
        resp = client_porteiro.request(metodo, caminho)
        assert resp.status_code == 403, f"{metodo} {modelo} → {resp.status_code}: {resp.text[:200]}"
        verificadas += 1
    assert verificadas > 50  # a varredura de fato passou pelo sistema


def test_mensagem_do_bloqueio(client_porteiro):
    resp = client_porteiro.get("/api/items")
    assert resp.status_code == 403
    assert resp.json()["detail"] == "O Agente de portaria só tem acesso às câmeras."


def test_porteiro_ve_me_e_perfil(client_porteiro):
    me = client_porteiro.get("/api/auth/me")
    assert me.status_code == 200, me.text
    assert me.json()["role"] == "Portaria"
    assert client_porteiro.get("/api/perfil").status_code == 200
    # As ações do perfil (que gravam auditoria) também valem para ele.
    assert client_porteiro.post("/api/perfil/2fa/iniciar", json={}).status_code != 403


def _usuarios(client_gestor) -> dict:
    return {u["email"]: u for u in client_gestor.get("/api/users").json()}


def test_gestor_cria_porteiro_com_cidades(client_gestor):
    resp = client_gestor.post(
        "/api/users",
        json={
            "email": "porteiro2@revalle.com.br",
            "role": "Portaria",
            "grupos_cameras": ["Juazeiro", " Juazeiro ", ""],
        },
    )
    assert resp.status_code == 200, resp.text
    porteiro = _usuarios(client_gestor)["porteiro2@revalle.com.br"]
    assert porteiro["role"] == "Portaria"
    assert porteiro["grupos_cameras"] == ["Juazeiro"]


def test_cidades_so_valem_para_porteiro(client_gestor):
    resp = client_gestor.post(
        "/api/users",
        json={"email": "tec2@revalle.com.br", "role": "Técnico", "grupos_cameras": ["Juazeiro"]},
    )
    assert resp.status_code == 200, resp.text
    assert _usuarios(client_gestor)["tec2@revalle.com.br"]["grupos_cameras"] == []


def test_gestor_troca_cidades_do_porteiro(client_gestor, usuario_porteiro):
    resp = client_gestor.put(
        f"/api/users/{usuario_porteiro['id']}/grupos-cameras",
        json={"grupos": ["Petrolina", "Juazeiro", "Petrolina"]},
    )
    assert resp.status_code == 200, resp.text
    assert resp.json()["grupos_cameras"] == ["Juazeiro", "Petrolina"]
    assert _usuarios(client_gestor)[usuario_porteiro["email"]]["grupos_cameras"] == ["Juazeiro", "Petrolina"]
    auditoria = linhas_auditoria("usuario", "editar_cidades_cameras")
    assert len(auditoria) == 1
    assert auditoria[0]["entidade_id"] == str(usuario_porteiro["id"])


def test_trocar_cidades_de_quem_nao_e_porteiro_da_400(client_gestor, usuario_tecnico):
    resp = client_gestor.put(
        f"/api/users/{usuario_tecnico['id']}/grupos-cameras", json={"grupos": ["Juazeiro"]}
    )
    assert resp.status_code == 400
    assert resp.json()["detail"] == "Só o Agente de portaria tem cidades de câmeras."


def test_trocar_cidades_de_usuario_inexistente_da_404(client_gestor):
    assert client_gestor.put("/api/users/999999/grupos-cameras", json={"grupos": []}).status_code == 404


def test_tecnico_nao_troca_cidades(client_tecnico, usuario_porteiro):
    resp = client_tecnico.put(
        f"/api/users/{usuario_porteiro['id']}/grupos-cameras", json={"grupos": ["Juazeiro"]}
    )
    assert resp.status_code == 403
