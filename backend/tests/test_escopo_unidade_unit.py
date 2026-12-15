from types import SimpleNamespace

import pytest
from fastapi import HTTPException

from app.dependencies import CurrentUser
from app.routers.items import get_item, list_items
from app.routers.painel import resumo_do_painel


@pytest.mark.unit
def test_estoque_usa_unidade_da_conta_para_resultados_e_total():
    def listar(**filtros):
        assert filtros["revenda"] == "JUAZEIRO"
        return [], 0

    user = CurrentUser(1, "aprendiz", "Jovem Aprendiz", 1, "JUAZEIRO")
    assert list_items(direcao="desc", revenda="SERRINHA", user=user, inv=SimpleNamespace(list_items=listar)) == {"items": [], "total": 0}


@pytest.mark.unit
def test_painel_de_tecnico_aceita_unidade_solicitada():
    user = CurrentUser(1, "tecnico", "Técnico")
    db = SimpleNamespace(resumo=lambda revenda: revenda)
    assert resumo_do_painel(user, db, "SERRINHA") == "SERRINHA"




@pytest.mark.unit
def test_item_de_outra_unidade_nao_e_exposto():
    user = CurrentUser(1, "aprendiz", "Jovem Aprendiz", 1, "JUAZEIRO")
    inv = SimpleNamespace(get_item=lambda _: {"revenda": "SERRINHA"})
    with pytest.raises(HTTPException) as exc:
        get_item(42, user=user, inv=inv)
    assert exc.value.status_code == 404


@pytest.mark.unit
def test_painel_recusa_conta_sem_unidade_antes_de_consultar_dados():
    user = CurrentUser(1, "aprendiz", "Jovem Aprendiz")
    with pytest.raises(HTTPException) as exc:
        resumo_do_painel(user, SimpleNamespace(resumo=lambda _: pytest.fail("Consulta fora do escopo")), None)
    assert exc.value.status_code == 403
