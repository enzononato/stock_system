"""Nome das câmeras trocado pela equipe (substitui o que vem da ponte)."""
import pytest

from tests.test_cameras import ponte  # noqa: F401  (fixture)

pytestmark = pytest.mark.integration

URL = "/api/cameras/nomes/cam_10_0_5_9"


def _camera(client, ident="cam_10_0_5_9"):
    return next(c for c in client.get("/api/cameras").json()["cameras"] if c["id"] == ident)


def test_renomear_vale_para_todos_e_guarda_o_original(client_tecnico, client_gestor, ponte):  # noqa: F811
    resp = client_tecnico.put(URL, json={"nome": "  Portão da rua  "})
    assert resp.status_code == 200, resp.text
    assert resp.json() == {"id": "cam_10_0_5_9", "nome": "Portão da rua"}
    assert _camera(client_gestor) == {
        "id": "cam_10_0_5_9", "nome": "Portão da rua", "grupo": "Portaria", "nome_original": "Portaria externo",
    }
    assert "nome_original" not in _camera(client_gestor, "cam_10_0_5_133")


def test_trocar_de_novo_e_voltar_ao_original(client_gestor, ponte):  # noqa: F811
    client_gestor.put(URL, json={"nome": "A"})
    client_gestor.put(URL, json={"nome": "B"})
    assert _camera(client_gestor)["nome"] == "B"
    assert client_gestor.put(URL, json={"nome": "  "}).json() == {"id": "cam_10_0_5_9", "nome": None}
    assert _camera(client_gestor) == {"id": "cam_10_0_5_9", "nome": "Portaria externo", "grupo": "Portaria"}


def test_validacoes(client_gestor, ponte):  # noqa: F811
    assert client_gestor.put(URL, json={"nome": "x" * 81}).status_code == 422
    assert client_gestor.put("/api/cameras/nomes/qualquer", json={"nome": "A"}).status_code == 422
    assert client_gestor.put(URL + "_hd", json={"nome": "A"}).status_code == 422


def test_porteiro_aprendiz_e_anonimo_nao_renomeiam(client, client_porteiro, client_aprendiz, ponte):  # noqa: F811
    assert client.put(URL, json={"nome": "A"}).status_code == 401
    assert client_porteiro.put(URL, json={"nome": "A"}).status_code == 403
    assert client_aprendiz.put(URL, json={"nome": "A"}).status_code == 403


def test_renomear_fica_na_auditoria(client_gestor, ponte):  # noqa: F811
    from app.db.database_mysql import get_cursor

    client_gestor.put(URL, json={"nome": "Portão da rua"})
    with get_cursor(commit=False) as cur:
        cur.execute("SELECT entidade_id, acao FROM audit_log WHERE entidade = 'camera'")
        assert cur.fetchall() == [{"entidade_id": "cam_10_0_5_9", "acao": "renomear"}]
