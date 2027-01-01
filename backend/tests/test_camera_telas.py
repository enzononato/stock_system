"""Telas de câmeras salvas por pessoa (nome, divisão da grade e câmeras)."""
import pytest

from tests.fixtures_auth import linhas_auditoria  # noqa: F401

pytestmark = pytest.mark.integration

URL = "/api/cameras/telas"


def _tela(**extra):
    return {"nome": "Portaria Juazeiro", "divisao": 4, "cameras": ["cam_10_0_5_9", "cam_10_0_5_133"], **extra}


def test_criar_listar_renomear_apagar(client_tecnico):
    criada = client_tecnico.post(URL, json=_tela(nome="  Portaria Juazeiro  "))
    assert criada.status_code == 201, criada.text
    corpo = criada.json()
    assert corpo["nome"] == "Portaria Juazeiro"
    assert corpo["divisao"] == 4
    assert corpo["cameras"] == ["cam_10_0_5_9", "cam_10_0_5_133"]
    assert linhas_auditoria("camera_tela", "criar")

    client_tecnico.post(URL, json=_tela(nome="Armazém", divisao=1, cameras=["cam_10_0_5_9"]))
    lista = client_tecnico.get(URL).json()["telas"]
    assert [t["nome"] for t in lista] == ["Armazém", "Portaria Juazeiro"]

    editada = client_tecnico.put(f"{URL}/{corpo['id']}", json=_tela(nome="Portaria", divisao=9))
    assert editada.status_code == 200, editada.text
    assert editada.json()["nome"] == "Portaria"
    assert editada.json()["divisao"] == 9

    assert client_tecnico.delete(f"{URL}/{corpo['id']}").status_code == 204
    assert [t["nome"] for t in client_tecnico.get(URL).json()["telas"]] == ["Armazém"]
    assert linhas_auditoria("camera_tela", "apagar")


@pytest.mark.parametrize(
    "campos",
    [
        {"nome": "   "},
        {"nome": "x" * 61},
        {"divisao": 0},
        {"divisao": 33},
        {"cameras": []},
        {"cameras": ["cam_10_0_5_9_hd"]},
        {"cameras": ["../api/streams"]},
        {"cameras": ["cam_10_0_5_9", "cam_10_0_5_9"]},
        {"divisao": 32, "cameras": [f"cam_10_0_5_{i}" for i in range(33)]},
    ],
)
def test_validacoes(client_tecnico, campos):
    assert client_tecnico.post(URL, json=_tela(**campos)).status_code == 422


@pytest.mark.parametrize("quantidade", [2, 5, 7, 15, 32])
def test_salva_qualquer_quantidade_ate_32(client_tecnico, quantidade):
    ids = [f"cam_10_0_5_{i}" for i in range(quantidade)]
    resp = client_tecnico.post(URL, json=_tela(divisao=quantidade, cameras=ids))
    assert resp.status_code == 201, resp.text
    assert resp.json()["cameras"] == ids


def test_nome_repetido_da_409(client_tecnico):
    client_tecnico.post(URL, json=_tela())
    resp = client_tecnico.post(URL, json=_tela(nome="portaria juazeiro"))
    assert resp.status_code == 409
    assert resp.json()["detail"] == "Você já tem uma tela com esse nome."


def test_renomear_para_nome_de_outra_tela_da_409(client_tecnico):
    client_tecnico.post(URL, json=_tela(nome="A"))
    b = client_tecnico.post(URL, json=_tela(nome="B")).json()
    assert client_tecnico.put(f"{URL}/{b['id']}", json=_tela(nome="A")).status_code == 409


def test_limite_de_50_telas(client_tecnico, monkeypatch):
    from app.routers import cameras as rota

    monkeypatch.setattr(rota, "LIMITE_TELAS", 2)
    client_tecnico.post(URL, json=_tela(nome="1"))
    client_tecnico.post(URL, json=_tela(nome="2"))
    resp = client_tecnico.post(URL, json=_tela(nome="3"))
    assert resp.status_code == 400
    assert resp.json()["detail"] == "Limite de 2 telas salvas por pessoa."


def test_tela_de_outro_usuario_da_404(client_tecnico, client_gestor):
    tela = client_tecnico.post(URL, json=_tela()).json()
    assert client_gestor.get(URL).json()["telas"] == []
    assert client_gestor.put(f"{URL}/{tela['id']}", json=_tela()).status_code == 404
    assert client_gestor.delete(f"{URL}/{tela['id']}").status_code == 404


def test_porteiro_salva_tela(client_porteiro):
    assert client_porteiro.post(URL, json=_tela()).status_code == 201
    assert len(client_porteiro.get(URL).json()["telas"]) == 1


def test_jovem_aprendiz_nao_tem_telas(client_aprendiz):
    assert client_aprendiz.get(URL).status_code == 403


def test_mais_cameras_do_que_quadros_vira_pagina(client_tecnico):
    resp = client_tecnico.post(URL, json=_tela(divisao=6, cameras=[f"cam_10_0_5_{i}" for i in range(14)]))
    assert resp.status_code == 201 and resp.json()["divisao"] == 6


@pytest.mark.parametrize("divisao", [25, 32])
def test_tela_com_ate_32_cameras(client_tecnico, divisao):
    ids = [f"cam_10_0_5_{i}" for i in range(divisao)]
    resp = client_tecnico.post(URL, json=_tela(divisao=divisao, cameras=ids))
    assert resp.status_code == 201, resp.text
    assert resp.json()["cameras"] == ids


def test_pode_ter_mais_cameras_do_que_quadros(client_tecnico):
    """A tela mostra uma página por vez."""
    resp = client_tecnico.post(URL, json=_tela(divisao=1, cameras=["cam_10_0_5_9", "cam_10_0_5_133"]))
    assert resp.status_code == 201, resp.text
