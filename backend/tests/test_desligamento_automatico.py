"""Abertura automática do evento de desligamento depois da sincronização (modo api)."""
from datetime import date, timedelta

import pytest

from tests.acessos_helpers import (
    CPF_JOAO,
    CPF_MARIA,
    auditoria,
    contar,
    criar_acesso,
    criar_colaborador,
    criar_sistema,
    vincular_item,
)
from tests.test_colaboradores_sync_api import _base, _por_cpf, _reg, colab_db, fonte_api  # noqa: F401

pytestmark = pytest.mark.integration

HOJE = date(2026, 12, 21)


def _desligado(colaborador_id: int, dias_atras: int = 1) -> dict:
    return {"id": colaborador_id, "demissao": HOJE - timedelta(days=dias_atras)}


def _eventos(colaborador_id: int) -> list[dict]:
    from app.db.database_mysql import get_cursor

    with get_cursor(commit=False) as cur:
        cur.execute(
            "SELECT * FROM acesso_eventos WHERE colaborador_id = %s ORDER BY id", (colaborador_id,)
        )
        return list(cur.fetchall())


def _abrir(desligados: list[dict]) -> int:
    from app.services.desligamento_automatico import abrir_eventos_de_desligamento

    return abrir_eventos_de_desligamento(desligados, hoje=HOJE)


@pytest.fixture
def com_equipamento(criar_item):
    def _montar(colaborador_id: int) -> dict:
        item = criar_item()
        vincular_item(item["id"], colaborador_id=colaborador_id)
        return item

    return _montar


def test_abre_evento_para_desligado_recente_com_equipamento(limpar_banco, com_equipamento):
    c = criar_colaborador(situacao="desligado")
    com_equipamento(c)

    assert _abrir([{"id": c, "demissao": date(2026, 12, 5)}]) == 1

    (evento,) = _eventos(c)
    assert evento["tipo"] == "desligamento"
    assert evento["status"] == "aberto"
    assert evento["aberto_por"] == "sistema"
    assert evento["observacao"] == (
        "Aberto automaticamente: desligamento informado pelo Tangerino (demissão em 05/12/2026)."
    )


def test_abre_evento_para_desligado_com_acesso_ativo_e_cria_tarefas_desativar(limpar_banco):
    c = criar_colaborador(situacao="desligado")
    ad, vpn = criar_sistema("AD"), criar_sistema("VPN")
    criar_acesso(c, ad, "maria.silva")
    criar_acesso(c, vpn, "msilva")

    assert _abrir([_desligado(c)]) == 1

    (evento,) = _eventos(c)
    assert evento["aberto_por"] == "sistema"
    from app.db.database_mysql import get_cursor

    with get_cursor(commit=False) as cur:
        cur.execute(
            "SELECT acao, status, login FROM acesso_tarefas WHERE evento_id = %s ORDER BY login",
            (evento["id"],),
        )
        tarefas = cur.fetchall()
    assert [(t["acao"], t["status"], t["login"]) for t in tarefas] == [
        ("desativar", "pendente", "maria.silva"),
        ("desativar", "pendente", "msilva"),
    ]


def test_nao_abre_sem_equipamento_nem_acesso(limpar_banco):
    c = criar_colaborador(situacao="desligado")
    # Acesso já desativado não conta.
    criar_acesso(c, criar_sistema("AD"), "maria.silva", status="desativado")

    assert _abrir([_desligado(c)]) == 0
    assert _eventos(c) == []


def test_nao_abre_desligamento_antigo(limpar_banco, com_equipamento):
    c = criar_colaborador(situacao="desligado")
    com_equipamento(c)

    assert _abrir([_desligado(c, dias_atras=31)]) == 0
    assert _eventos(c) == []
    # No limite (30 dias) ainda abre.
    assert _abrir([_desligado(c, dias_atras=30)]) == 1


def test_nao_abre_sem_data_de_demissao_nem_no_futuro(limpar_banco, com_equipamento):
    c = criar_colaborador(situacao="desligado")
    com_equipamento(c)

    assert _abrir([{"id": c, "demissao": None}]) == 0
    assert _abrir([{"id": c, "demissao": HOJE + timedelta(days=1)}]) == 0
    assert _eventos(c) == []


def test_nao_reabre_quando_ja_ha_evento_aberto(limpar_banco, com_equipamento):
    c = criar_colaborador(situacao="desligado")
    com_equipamento(c)

    assert _abrir([_desligado(c)]) == 1
    assert _abrir([_desligado(c)]) == 0
    assert len(_eventos(c)) == 1


def test_erro_num_colaborador_nao_impede_os_outros(limpar_banco, com_equipamento, monkeypatch):
    from app.db.acesso_evento_db import AcessoEventoDBManager

    primeiro = criar_colaborador(nome="Primeiro")
    segundo = criar_colaborador(nome="Segundo", cpf=CPF_JOAO)
    com_equipamento(primeiro)
    com_equipamento(segundo)

    original = AcessoEventoDBManager.abrir

    def abrir(self, ctx, **kw):
        if kw["colaborador_id"] == primeiro:
            raise RuntimeError("falha qualquer")
        return original(self, ctx, **kw)

    monkeypatch.setattr(AcessoEventoDBManager, "abrir", abrir)

    assert _abrir([_desligado(primeiro), _desligado(segundo)]) == 1
    assert _eventos(primeiro) == []
    assert len(_eventos(segundo)) == 1


def test_hoje_padrao_e_a_data_de_brasilia(limpar_banco, com_equipamento):
    from app.core.tempo import agora_local
    from app.services.desligamento_automatico import abrir_eventos_de_desligamento

    c = criar_colaborador(situacao="desligado")
    com_equipamento(c)

    assert abrir_eventos_de_desligamento([{"id": c, "demissao": agora_local().date()}]) == 1


def test_sincronizacao_api_completa_abre_evento(colab_db, fonte_api, com_equipamento, monkeypatch):  # noqa: F811
    from app.core import config as _config
    from app.core.tempo import agora_local
    from app.db.colaborador_db import executar_sincronizacao
    from app.services import colaboradores_api
    from app.services.audit import AuditContext

    monkeypatch.setattr(_config.settings, "COLABORADORES_DATABASE_URL", "")
    colab_db.sincronizar(_base(10), fonte="api")
    pessoa = _por_cpf(colab_db, 1)
    com_equipamento(pessoa["id"])

    ontem = agora_local().date() - timedelta(days=1)
    registros = _base(10)
    registros[0] = _reg(1, situacao="desligado", demissao=ontem)
    monkeypatch.setattr(colaboradores_api, "ler_todos", lambda: registros)

    resumo = executar_sincronizacao(colab_db, AuditContext.sistema())

    assert resumo.desligados == 1
    assert resumo.eventos_abertos == 1
    (evento,) = _eventos(pessoa["id"])
    assert evento["tipo"] == "desligamento"
    assert evento["observacao"].endswith(f"(demissão em {ontem:%d/%m/%Y}).")
    # O resumo auditado já traz o evento aberto.
    assert auditoria("colaborador", "sincronizar")[-1]["depois"]["eventos_abertos"] == 1

    # Segunda execução: ninguém novo desligado, nenhum evento novo.
    resumo = executar_sincronizacao(colab_db, AuditContext.sistema())
    assert resumo.eventos_abertos == 0
    assert contar("acesso_eventos", "colaborador_id = %s", (pessoa["id"],)) == 1


def test_falha_ao_abrir_eventos_nao_derruba_a_sincronizacao(
    colab_db, fonte_api, monkeypatch  # noqa: F811
):
    from app.core import config as _config
    from app.db import colaborador_db
    from app.db.colaborador_db import executar_sincronizacao
    from app.services import colaboradores_api
    from app.services.audit import AuditContext

    monkeypatch.setattr(_config.settings, "COLABORADORES_DATABASE_URL", "")
    colab_db.sincronizar(_base(10), fonte="api")
    registros = _base(10)
    registros[0] = _reg(1, situacao="desligado", demissao=date.today())
    monkeypatch.setattr(colaboradores_api, "ler_todos", lambda: registros)

    def quebra(*_a, **_k):
        raise RuntimeError("explodiu")

    monkeypatch.setattr(colaborador_db, "abrir_eventos_de_desligamento", quebra)

    resumo = executar_sincronizacao(colab_db, AuditContext.sistema())

    assert resumo.desligados == 1
    assert resumo.eventos_abertos == 0
    assert colab_db.ultima_sync()["status"] == "ok"


# ── Passe de recuperação (a cada execução no modo api) ─────────────────────

@pytest.fixture
def sync_api(colab_db, fonte_api, monkeypatch):  # noqa: F811
    """Monta o cadastro com 10 ativos e devolve `rodar(registros)`, que executa a
    sincronização completa no modo api com a fonte trocada por `registros`."""
    from app.core import config as _config
    from app.db.colaborador_db import executar_sincronizacao
    from app.services import colaboradores_api
    from app.services.audit import AuditContext

    monkeypatch.setattr(_config.settings, "COLABORADORES_DATABASE_URL", "")
    colab_db.sincronizar(_base(10), fonte="api")

    def rodar(registros):
        monkeypatch.setattr(colaboradores_api, "ler_todos", lambda: registros)
        return executar_sincronizacao(colab_db, AuditContext.sistema())

    return rodar


def _desligando_pessoa_1(dias_atras: int = 1):
    from app.core.tempo import agora_local

    demissao = agora_local().date() - timedelta(days=dias_atras)
    registros = _base(10)
    registros[0] = _reg(1, situacao="desligado", demissao=demissao)
    return registros, demissao


def test_evento_cancelado_pelo_tecnico_nao_reabre(sync_api, colab_db, com_equipamento):  # noqa: F811
    from app.db.acesso_db import AcessoDBManager
    from app.db.acesso_evento_db import AcessoEventoDBManager
    from app.services.audit import AuditContext

    pessoa = _por_cpf(colab_db, 1)["id"]
    com_equipamento(pessoa)
    registros, _ = _desligando_pessoa_1()

    assert sync_api(registros).eventos_abertos == 1
    (evento,) = _eventos(pessoa)
    AcessoEventoDBManager(AcessoDBManager()).cancelar(
        AuditContext.sistema(), evento["id"], motivo="Já tratado por fora."
    )

    assert sync_api(registros).eventos_abertos == 0
    assert [e["status"] for e in _eventos(pessoa)] == ["cancelado"]


def test_quem_ficou_sem_evento_recebe_na_execucao_seguinte(
    sync_api, colab_db, com_equipamento, monkeypatch  # noqa: F811
):
    from app.db.acesso_evento_db import AcessoEventoDBManager

    pessoa = _por_cpf(colab_db, 1)["id"]
    com_equipamento(pessoa)
    registros, demissao = _desligando_pessoa_1()
    original = AcessoEventoDBManager.abrir
    falhas = []

    def abrir_falha_uma_vez(self, ctx, **kw):
        if not falhas:
            falhas.append(kw["colaborador_id"])
            raise RuntimeError("queda momentânea")
        return original(self, ctx, **kw)

    monkeypatch.setattr(AcessoEventoDBManager, "abrir", abrir_falha_uma_vez)

    resumo = sync_api(registros)
    assert resumo.desligados == 1
    assert resumo.eventos_abertos == 0
    assert _eventos(pessoa) == []

    # Segunda execução: ninguém "acabou de ser desligado", mas o passe de recuperação abre.
    resumo = sync_api(registros)
    assert resumo.desligados == 0
    assert resumo.eventos_abertos == 1
    (evento,) = _eventos(pessoa)
    assert evento["tipo"] == "desligamento"
    assert evento["observacao"].endswith(f"(demissão em {demissao:%d/%m/%Y}).")


def test_deadlock_e_avisado_e_tenta_de_novo(sync_api, colab_db, com_equipamento, monkeypatch, caplog):  # noqa: F811
    import logging

    from app.db.acesso_db import MSG_DEADLOCK, Conflito
    from app.db.acesso_evento_db import AcessoEventoDBManager

    pessoa = _por_cpf(colab_db, 1)["id"]
    com_equipamento(pessoa)
    registros, _ = _desligando_pessoa_1()
    original = AcessoEventoDBManager.abrir
    chamadas = []

    def abrir_com_deadlock(self, ctx, **kw):
        chamadas.append(1)
        if len(chamadas) == 1:
            raise Conflito(MSG_DEADLOCK)
        return original(self, ctx, **kw)

    monkeypatch.setattr(AcessoEventoDBManager, "abrir", abrir_com_deadlock)

    with caplog.at_level(logging.WARNING, logger="app.services.desligamento_automatico"):
        assert sync_api(registros).eventos_abertos == 0
    avisos = [r.getMessage() for r in caplog.records if r.name == "app.services.desligamento_automatico"]
    assert any("Deadlock" in m and str(pessoa) in m for m in avisos)

    assert sync_api(registros).eventos_abertos == 1


def test_evento_de_admissao_aberto_avisa_e_desligamento_abre_depois(
    sync_api, colab_db, com_equipamento, caplog  # noqa: F811
):
    import logging

    from app.db.acesso_db import AcessoDBManager
    from app.db.acesso_evento_db import AcessoEventoDBManager
    from app.db.database_mysql import get_cursor
    from app.services.audit import AuditContext

    pessoa = _por_cpf(colab_db, 1)
    com_equipamento(pessoa["id"])
    with get_cursor() as cur:
        cur.execute(
            "INSERT INTO acesso_eventos (colaborador_id, tipo, cargo_anterior, cargo_novo, status, "
            "observacao, aberto_por, aberto_em) VALUES (%s, 'admissao', NULL, 'AUXILIAR', 'aberto', "
            "NULL, 'tecnico', NOW())",
            (pessoa["id"],),
        )
        admissao_id = cur.lastrowid
    registros, _ = _desligando_pessoa_1()

    with caplog.at_level(logging.WARNING, logger="app.services.desligamento_automatico"):
        assert sync_api(registros).eventos_abertos == 0
    avisos = [r.getMessage() for r in caplog.records if r.name == "app.services.desligamento_automatico"]
    assert any(str(pessoa["id"]) in m and str(admissao_id) in m and "admissao" in m for m in avisos)
    assert all(pessoa["cpf"] not in m for m in avisos)
    assert [e["tipo"] for e in _eventos(pessoa["id"])] == ["admissao"]

    AcessoEventoDBManager(AcessoDBManager()).cancelar(
        AuditContext.sistema(), admissao_id, motivo="Admissão não seguiu."
    )

    assert sync_api(registros).eventos_abertos == 1
    assert [(e["tipo"], e["status"]) for e in _eventos(pessoa["id"])] == [
        ("admissao", "cancelado"),
        ("desligamento", "aberto"),
    ]


def test_desligado_antigo_nunca_recebe_evento(sync_api, colab_db, com_equipamento):  # noqa: F811
    pessoa = _por_cpf(colab_db, 1)["id"]
    com_equipamento(pessoa)
    registros, _ = _desligando_pessoa_1(dias_atras=40)

    assert sync_api(registros).eventos_abertos == 0
    assert sync_api(registros).eventos_abertos == 0
    assert _eventos(pessoa) == []
    assert _por_cpf(colab_db, 1)["situacao"] == "desligado"


def test_execucao_sem_nada_novo_nao_abre_nem_audita(sync_api, colab_db, com_equipamento):  # noqa: F811
    pessoa = _por_cpf(colab_db, 1)["id"]
    com_equipamento(pessoa)
    registros, _ = _desligando_pessoa_1()

    assert sync_api(registros).eventos_abertos == 1
    auditadas = len(auditoria("colaborador", "sincronizar"))

    for _ in range(2):
        resumo = sync_api(registros)
        assert (resumo.desligados, resumo.atualizados, resumo.eventos_abertos) == (0, 0, 0)
    assert contar("acesso_eventos", "colaborador_id = %s", (pessoa,)) == 1
    assert len(auditoria("colaborador", "sincronizar")) == auditadas


def test_recuperacao_ignora_cadastro_manual_e_quem_esta_ativo(limpar_banco, com_equipamento):
    """O passe de recuperação só olha `origem='rh'` já desligado no cadastro."""
    from app.db.database_mysql import get_cursor
    from app.services.desligamento_automatico import abrir_eventos_de_desligamento

    manual = criar_colaborador(situacao="desligado")  # origem='manual'
    ativo_rh = criar_colaborador(nome="Joao", cpf=CPF_JOAO)
    with get_cursor() as cur:
        cur.execute("UPDATE colaboradores SET origem = 'rh' WHERE id = %s", (ativo_rh,))
    com_equipamento(manual)
    com_equipamento(ativo_rh)
    demissoes = {CPF_MARIA: HOJE - timedelta(days=1), CPF_JOAO: HOJE - timedelta(days=1)}
    assert abrir_eventos_de_desligamento([], demissoes_por_cpf=demissoes, hoje=HOJE) == 0

    with get_cursor() as cur:
        cur.execute("UPDATE colaboradores SET situacao = 'desligado' WHERE id = %s", (ativo_rh,))
    assert abrir_eventos_de_desligamento([], demissoes_por_cpf=demissoes, hoje=HOJE) == 1
    assert _eventos(manual) == []
    assert len(_eventos(ativo_rh)) == 1


def test_rota_de_sincronizacao_devolve_eventos_abertos(
    client_gestor, colab_db, fonte_api, com_equipamento, monkeypatch  # noqa: F811
):
    from app.core import config as _config
    from app.services import colaboradores_api

    monkeypatch.setattr(_config.settings, "COLABORADORES_DATABASE_URL", "")
    colab_db.sincronizar(_base(10), fonte="api")
    com_equipamento(_por_cpf(colab_db, 1)["id"])
    registros, _ = _desligando_pessoa_1()
    monkeypatch.setattr(colaboradores_api, "ler_todos", lambda: registros)

    resp = client_gestor.post("/api/colaboradores/sincronizar")

    assert resp.status_code == 200
    corpo = resp.json()
    assert (corpo["desligados"], corpo["eventos_abertos"]) == (1, 1)
    assert "desligados_agora" not in corpo
