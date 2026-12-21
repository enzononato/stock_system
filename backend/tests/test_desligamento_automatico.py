"""Abertura automática do evento de desligamento depois da sincronização (modo api)."""
from datetime import date, timedelta

import pytest

from tests.acessos_helpers import (
    CPF_JOAO,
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
