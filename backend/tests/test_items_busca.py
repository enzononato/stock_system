"""Busca do estoque (GET /api/items?search=...), usada também na tela de empréstimo.

Casos relatados em produção (19/12/2026):
- "59" não achava o equipamento de ID 59, só os que tinham "59" no host;
- "Dell Latitude" e "Dell L" não achavam nada, porque marca e modelo ficam em
  colunas separadas e a busca procurava a frase inteira dentro de cada coluna.
"""
import pytest

pytestmark = pytest.mark.integration


def _ids(client, search, **params):
    resp = client.get("/api/items", params={"search": search, "limit": 100, **params})
    assert resp.status_code == 200, resp.text
    return [i["id"] for i in resp.json()["items"]]


def test_numero_acha_o_equipamento_pelo_id_e_ele_vem_primeiro(client_gestor, criar_item):
    alvo = criar_item(brand="Dell", model="Latitude 3420", host="RP-1039")
    alvo_id = str(alvo["id"])
    # Outro equipamento com o mesmo número dentro do host (como o RP-1159 de produção).
    outro = criar_item(brand="Dell", model="Optiplex 3070", host=f"HOST-{alvo_id}{alvo_id}")

    ids = _ids(client_gestor, alvo_id)

    assert ids[0] == alvo["id"]
    assert outro["id"] in ids


def test_numero_com_cerquilha_acha_pelo_id(client_gestor, criar_item):
    alvo = criar_item(brand="HP", model="ProBook 440")
    assert _ids(client_gestor, f"#{alvo['id']}")[0] == alvo["id"]


@pytest.mark.parametrize("termo", ["Dell Latitude", "dell l", "latitude 3420", "  Dell   Latitude  "])
def test_varias_palavras_procuram_em_marca_e_modelo_juntos(client_gestor, criar_item, termo):
    latitude = criar_item(brand="Dell", model="Latitude 3420")
    vostro = criar_item(brand="Dell", model="Vostro 3470")
    lenovo = criar_item(brand="Lenovo", model="ThinkPad Latitude")

    ids = _ids(client_gestor, termo)

    assert latitude["id"] in ids
    assert vostro["id"] not in ids
    if termo.strip().lower().startswith("dell"):
        assert lenovo["id"] not in ids


def test_busca_pelo_tipo_combinado_com_a_marca(client_gestor, criar_item):
    notebook = criar_item(tipo="Notebook", brand="Dell", model="Latitude 3420")
    desktop = criar_item(tipo="Desktop", brand="Dell", model="Optiplex 3070")

    ids = _ids(client_gestor, "notebook dell")

    assert notebook["id"] in ids
    assert desktop["id"] not in ids


def test_total_conta_o_mesmo_que_a_busca(client_gestor, criar_item):
    for _ in range(3):
        criar_item(brand="Dell", model="Latitude 3550")
    criar_item(brand="Dell", model="Vostro 3470")

    resp = client_gestor.get("/api/items", params={"search": "dell latitude", "limit": 2})

    assert resp.status_code == 200
    assert resp.json()["total"] == 3
    assert len(resp.json()["items"]) == 2


@pytest.mark.parametrize("termo", ["%", "_", "100%", "a_b"])
def test_curinga_do_sql_e_texto_comum(client_gestor, criar_item, termo):
    criar_item(brand="Dell", model="Latitude 3420", host="NB-01")
    assert _ids(client_gestor, termo) == []


def test_busca_vazia_ou_so_espacos_lista_tudo(client_gestor, criar_item):
    a = criar_item(brand="Dell", model="Latitude 3420")
    b = criar_item(brand="HP", model="ProBook 440")
    assert set(_ids(client_gestor, "   ")) >= {a["id"], b["id"]}
