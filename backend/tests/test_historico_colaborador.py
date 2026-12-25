"""Histórico do colaborador: RH, equipamentos, termos, acessos, linhas e chamados num lugar só."""
import pytest

from tests.acessos_helpers import CPF_JOAO, CPF_MARIA, criar_acesso, criar_colaborador, criar_sistema
from tests.fixtures_linhas import dados_linha, nova_linha  # noqa: F401

pytestmark = pytest.mark.integration


def _historico(cliente, colaborador_id):
    resp = cliente.get(f"/api/colaboradores/{colaborador_id}/historico")
    assert resp.status_code == 200, resp.text
    corpo = resp.json()
    assert corpo["fontes_com_erro"] == []
    return corpo


def _titulos(corpo):
    return [e["titulo"] for e in corpo["eventos"]]


def _operacao(executar_sql, item_id, operacao, quando, cpf=None):
    executar_sql(
        "INSERT INTO history (item_id, operador, usuario, cpf, data_operacao, operation) "
        "VALUES (%s, 'tecnico.teste', 'X', %s, %s, %s)", (item_id, cpf, quando, operacao),
    )


def test_so_a_ti_ve_e_quem_nao_existe_da_404(client_aprendiz, client_tecnico):
    maria = criar_colaborador()
    assert client_aprendiz.get(f"/api/colaboradores/{maria}/historico").status_code == 403
    assert client_tecnico.get("/api/colaboradores/9999/historico").status_code == 404


def test_sem_nada_registrado(client_tecnico):
    corpo = _historico(client_tecnico, criar_colaborador())
    assert corpo["eventos"] == []
    assert corpo["resumo"] == {"equipamentos": 0, "acessos": 0, "linhas": 0, "chamados": 0}


def test_datas_do_rh_do_mais_recente_ao_mais_antigo(client_tecnico, executar_sql):
    maria = criar_colaborador(situacao="desligado")
    executar_sql("UPDATE colaboradores SET admissao='2020-03-02', demissao='2026-01-30' WHERE id=%s", (maria,))
    corpo = _historico(client_tecnico, maria)
    assert _titulos(corpo) == ["Desligamento na empresa", "Admissão na empresa"]
    assert corpo["eventos"][1]["ocorrido_em"].startswith("2020-03-02")


def test_equipamento_devolucao_vai_para_quem_estava_com_ele(client_tecnico, criar_item, executar_sql):
    maria, joao = criar_colaborador(), criar_colaborador("João Lima", CPF_JOAO)
    item = criar_item()
    item_id = item["id"]
    # O registro antigo guarda o CPF com pontos e a devolução não guarda CPF nenhum.
    _operacao(executar_sql, item_id, "Empréstimo", "2026-01-10", "111.444.777-35")
    _operacao(executar_sql, item_id, "Confirmação Empréstimo", "2026-01-11", "111.444.777-35")
    _operacao(executar_sql, item_id, "Confirmação Devolução", "2026-02-01")
    _operacao(executar_sql, item_id, "Empréstimo", "2026-03-01", CPF_JOAO)
    _operacao(executar_sql, item_id, "Confirmação Devolução", "2026-04-01")

    eventos = _historico(client_tecnico, maria)["eventos"]
    assert [(e["tipo"], e["ocorrido_em"][:10]) for e in eventos] == [
        ("devolucao_confirmada", "2026-02-01"), ("emprestimo_confirmado", "2026-01-11"), ("emprestimo", "2026-01-10"),
    ]
    assert all(e["origem"] == "equipamento" and e["referencia_id"] == item_id for e in eventos)
    assert [e["ocorrido_em"][:10] for e in _historico(client_tecnico, joao)["eventos"]] == ["2026-04-01", "2026-03-01"]


def test_operacao_estornada_nao_entra(client_tecnico, criar_item, executar_sql):
    maria = criar_colaborador()
    _operacao(executar_sql, criar_item()["id"], "Empréstimo", "2026-01-10", CPF_MARIA)
    executar_sql("UPDATE history SET is_reversed=1")
    assert _historico(client_tecnico, maria)["eventos"] == []


def test_acessos_e_eventos_de_admissao(client_tecnico):
    maria = criar_colaborador()
    ad = criar_sistema("Sistema Um")
    criar_acesso(maria, ad, "maria.silva")
    criar_acesso(maria, ad, "maria.antiga", status="desativado")
    resp = client_tecnico.post("/api/acessos/eventos", json={
        "colaborador_id": maria, "tipo": "mudanca_funcao", "cargo_anterior": "Vendedor", "cargo_novo": "Supervisor",
    })
    assert resp.status_code == 201, resp.text
    corpo = _historico(client_tecnico, maria)
    titulos = _titulos(corpo)
    assert titulos.count("Acesso criado: Sistema Um") == 2
    assert titulos.count("Acesso desativado: Sistema Um") == 1
    evento = next(e for e in corpo["eventos"] if e["tipo"] == "evento_aberto")
    assert (evento["titulo"], evento["descricao"], evento["referencia_id"]) == (
        "Mudança de função aberta", "Vendedor → Supervisor", resp.json()["id"],
    )
    assert corpo["resumo"]["acessos"] == 1


def test_linha_com_a_pessoa_e_a_troca(client_gestor, nova_linha):  # noqa: F811
    maria, joao = criar_colaborador(), criar_colaborador("João Lima", CPF_JOAO)
    linha = nova_linha(colaborador_id=maria)
    assert _historico(client_gestor, maria)["resumo"]["linhas"] == 1
    assert len(_historico(client_gestor, maria)["eventos"]) == 1
    assert client_gestor.put(f"/api/linhas/{linha['id']}", json={"colaborador_id": joao}).status_code == 200
    assert _titulos(_historico(client_gestor, joao))[0].startswith("Recebeu a linha ")
    assert _titulos(_historico(client_gestor, maria))[0].startswith("Deixou a linha ")


def test_troca_de_linha_com_nome_repetido_nao_vira_palpite(client_gestor, nova_linha):  # noqa: F811
    maria = criar_colaborador()
    linha = nova_linha()
    assert client_gestor.put(f"/api/linhas/{linha['id']}", json={"colaborador_id": maria}).status_code == 200
    assert len(_historico(client_gestor, maria)["eventos"]) == 1
    xara = criar_colaborador("Maria Silva", CPF_JOAO)
    assert _historico(client_gestor, xara)["eventos"] == []


def test_chamados_abertos_e_resolvidos(client_tecnico):
    maria = criar_colaborador()
    c = client_tecnico.post("/api/chamados", json={
        "titulo": "Sem internet", "categoria": "rede", "colaborador_id": maria,
    }).json()
    assert _historico(client_tecnico, maria)["resumo"]["chamados"] == 1
    client_tecnico.post(f"/api/chamados/{c['id']}/andamentos", json={"para_status": "resolvido", "texto": "Cabo trocado"})
    corpo = _historico(client_tecnico, maria)
    assert corpo["resumo"]["chamados"] == 0
    assert [(e["titulo"], e["descricao"]) for e in corpo["eventos"]] == [
        (f"Chamado #{c['id']} resolvido", "Cabo trocado"), (f"Chamado #{c['id']} aberto", "Sem internet"),
    ]


def test_uma_fonte_com_falha_nao_derruba_as_outras(client_tecnico, executar_sql, monkeypatch):
    from app.services import historico_colaborador as h

    maria = criar_colaborador()
    executar_sql("UPDATE colaboradores SET admissao='2020-03-02' WHERE id=%s", (maria,))

    def quebrada(_):
        raise RuntimeError("falhou")

    monkeypatch.setattr(h, "FONTES", (h.fonte_rh, quebrada))
    corpo = client_tecnico.get(f"/api/colaboradores/{maria}/historico").json()
    assert _titulos(corpo) == ["Admissão na empresa"]
    assert corpo["fontes_com_erro"] == ["quebrada"]
