"""Sincronização de colaboradores no modo `api` (Tangerino + Sólides).

Os registros são montados à mão (o mesmo `ColaboradorRH` que a fonte da API devolve),
sem rede: a leitura das APIs em si é testada em `test_colaboradores_api.py`.
"""
import threading
import time
from datetime import date

import pytest

from app.core import config as _config
from app.services.colaboradores_source import ColaboradoresSourceError, ColaboradorRH, cpf_valido

MSG_QUEDA = (
    "A base de colaboradores devolveu muito menos ativos que o esperado; "
    "sincronização cancelada para não desligar pessoas por engano."
)


def _cpf(n: int) -> str:
    """CPF válido a partir de um número pequeno (base de 9 dígitos 1000000nn)."""
    digitos = [int(d) for d in f"{100000000 + n:09d}"]
    for tamanho in (9, 10):
        soma = sum(d * p for d, p in zip(digitos, range(tamanho + 1, 1, -1)))
        digitos.append((soma * 10 % 11) % 10)
    cpf = "".join(map(str, digitos))
    assert cpf_valido(cpf)
    return cpf


def _reg(n: int, *, situacao: str = "ativo", demissao: date | None = None, **campos) -> ColaboradorRH:
    """Registro como a fonte `api` devolve: sem matrícula, telefone nem gestor."""
    dados = dict(
        cpf=_cpf(n),
        nome=f"Pessoa {n:02d}",
        cargo="AUXILIAR",
        setor=None,
        unidade=None,
        matricula=None,
        email=None,
        telefone=None,
        situacao=situacao,
        gestor_nome=None,
        demissao=demissao,
    )
    dados.update(campos)
    return ColaboradorRH(**dados)


def _base(n: int) -> list[ColaboradorRH]:
    return [_reg(i) for i in range(1, n + 1)]


@pytest.fixture
def colab_db(_test_schema, limpar_banco):
    from app.db.colaborador_db import ColaboradorDBManager

    return ColaboradorDBManager()


@pytest.fixture
def fonte_api(monkeypatch):
    monkeypatch.setattr(_config.settings, "COLABORADORES_FONTE", "api")
    monkeypatch.setattr(_config.settings, "TANGERINO_TOKEN", "tok-teste")
    from app.services import colaboradores_api

    colaboradores_api.limpar_cache()
    yield
    colaboradores_api.limpar_cache()


def _por_cpf(db, n: int):
    return db.obter_por_cpf(_cpf(n))


def _total_colaboradores(db) -> int:
    _, total = db.listar(limit=1, offset=0)
    return total


# ── Regras do modo api ──────────────────────────────────────────────────────

@pytest.mark.integration
def test_modo_api_nao_cria_demitido_novo(colab_db):
    resumo = colab_db.sincronizar(
        [_reg(1), _reg(2, situacao="desligado", demissao=date(2020, 3, 1))], fonte="api"
    )

    assert resumo.criados == 1
    assert _por_cpf(colab_db, 1) is not None
    assert _por_cpf(colab_db, 2) is None
    assert resumo.desligados_agora == []


@pytest.mark.integration
def test_modo_api_ausente_nao_desliga(colab_db):
    colab_db.sincronizar(_base(5), fonte="api")

    resumo = colab_db.sincronizar(_base(4), fonte="api")

    assert resumo.desligados == 0
    assert resumo.desligados_agora == []
    assert _por_cpf(colab_db, 5)["situacao"] == "ativo"


@pytest.mark.integration
def test_modo_api_desliga_e_lista_desligados_agora(colab_db):
    registros = _base(10)
    registros[2] = _reg(3, situacao="afastado")
    colab_db.sincronizar(registros, fonte="api")
    id_ativo = _por_cpf(colab_db, 1)["id"]
    id_afastado = _por_cpf(colab_db, 3)["id"]

    registros = _base(10)
    registros[0] = _reg(1, situacao="desligado", demissao=date(2026, 12, 18))
    registros[2] = _reg(3, situacao="desligado", demissao=None)
    # Demissão futura (aviso prévio) não desliga: a fonte manda `ativo` com a data preenchida.
    registros[4] = _reg(5, situacao="ativo", demissao=date(2027, 1, 15))
    resumo = colab_db.sincronizar(registros, fonte="api")

    assert sorted(resumo.desligados_agora, key=lambda d: d["id"]) == sorted(
        [
            {"id": id_ativo, "demissao": date(2026, 12, 18)},
            {"id": id_afastado, "demissao": None},
        ],
        key=lambda d: d["id"],
    )
    assert resumo.desligados == 2
    assert resumo.eventos_abertos == 0
    assert _por_cpf(colab_db, 1)["situacao"] == "desligado"
    assert _por_cpf(colab_db, 3)["situacao"] == "desligado"
    assert _por_cpf(colab_db, 5)["situacao"] == "ativo"

    # Quem já estava desligado não entra de novo.
    resumo = colab_db.sincronizar(registros, fonte="api")
    assert resumo.desligados_agora == []
    assert resumo.desligados == 0


@pytest.mark.integration
def test_modo_api_readmissao_volta_a_ativo(colab_db):
    colab_db.sincronizar(_base(5), fonte="api")
    registros = _base(5)
    registros[0] = _reg(1, situacao="desligado", demissao=date(2026, 12, 1))
    colab_db.sincronizar(registros, fonte="api")
    assert _por_cpf(colab_db, 1)["situacao"] == "desligado"

    resumo = colab_db.sincronizar(_base(5), fonte="api")

    assert _por_cpf(colab_db, 1)["situacao"] == "ativo"
    assert resumo.desligados_agora == []


@pytest.mark.integration
def test_modo_api_preserva_telefone_matricula_gestor_e_superior(colab_db, executar_sql):
    colab_db.sincronizar([_reg(1, email="pessoa1@revalle.com.br"), _reg(2, nome="Chefe Real")], fonte="api")
    pessoa = _por_cpf(colab_db, 1)
    chefe = _por_cpf(colab_db, 2)
    # Gravados pela fonte antiga (RH): o gestor do RH não casa com o superior atual, então
    # um realinhamento pelo gestor (modo postgres) limparia o superior.
    executar_sql(
        "UPDATE colaboradores SET telefone=%s, matricula=%s, gestor_nome_rh=%s, superior_id=%s, "
        "superior_manual=0, telefone_manual=0, email_manual=0 WHERE id=%s",
        ("74999990001", "1001", "Gestor Antigo do RH", chefe["id"], pessoa["id"]),
    )

    # Mesmo registro, agora sem e-mail (a API não trouxe): nada disso pode ser apagado.
    colab_db.sincronizar([_reg(1, cargo="ANALISTA"), _reg(2, nome="Chefe Real")], fonte="api")

    depois = _por_cpf(colab_db, 1)
    assert depois["cargo"] == "ANALISTA"  # o resto segue a fonte
    assert depois["telefone"] == "74999990001"
    assert depois["matricula"] == "1001"
    assert depois["email"] == "pessoa1@revalle.com.br"
    assert depois["gestor_nome_rh"] == "Gestor Antigo do RH"
    assert depois["superior_id"] == chefe["id"]


@pytest.mark.integration
def test_modo_api_email_novo_da_fonte_substitui(colab_db):
    colab_db.sincronizar([_reg(1, email="velho@revalle.com.br")], fonte="api")

    colab_db.sincronizar([_reg(1, email="novo@revalle.com.br")], fonte="api")

    assert _por_cpf(colab_db, 1)["email"] == "novo@revalle.com.br"


# ── Proteção de queda ───────────────────────────────────────────────────────

@pytest.mark.integration
def test_queda_grande_cancela_sem_gravar(colab_db):
    colab_db.sincronizar(_base(10), fonte="api")
    antes = _por_cpf(colab_db, 1)

    # 7 ativos (6 do cadastro + 1 novo) e 3 demitidos: abaixo de 80% de 10.
    registros = [_reg(1, nome="Nome Trocado"), *_base(6)[1:], _reg(50)]
    registros += [_reg(n, situacao="desligado", demissao=date(2026, 12, 20)) for n in (7, 8, 9)]
    with pytest.raises(ColaboradoresSourceError) as erro:
        colab_db.sincronizar(registros, fonte="api")

    assert str(erro.value) == MSG_QUEDA
    assert _por_cpf(colab_db, 1)["nome"] == antes["nome"]
    assert _por_cpf(colab_db, 50) is None
    for n in (7, 8, 9, 10):
        assert _por_cpf(colab_db, n)["situacao"] == "ativo"
    assert _total_colaboradores(colab_db) == 10


@pytest.mark.integration
def test_queda_pequena_segue(colab_db):
    colab_db.sincronizar(_base(10), fonte="api")
    registros = [*_base(9), _reg(10, situacao="desligado", demissao=date(2026, 12, 20))]

    resumo = colab_db.sincronizar(registros, fonte="api")

    assert _por_cpf(colab_db, 10)["situacao"] == "desligado"
    assert len(resumo.desligados_agora) == 1


@pytest.mark.integration
def test_queda_conta_so_ativos_de_origem_rh(colab_db, executar_sql):
    colab_db.sincronizar(_base(12), fonte="api")
    # 2 do RH já desligados e 3 manuais: nenhum deles entra na conta (restam 10 ativos do RH).
    executar_sql(
        "UPDATE colaboradores SET situacao='desligado' WHERE cpf IN (%s, %s)", (_cpf(11), _cpf(12))
    )
    for n in (60, 61, 62):
        colab_db.criar_manual({"cpf": _cpf(n), "nome": f"Manual {n}"})

    colab_db.sincronizar(_base(8), fonte="api")  # 8 >= 80% de 10: segue

    assert _por_cpf(colab_db, 1)["situacao"] == "ativo"


@pytest.mark.integration
def test_modo_postgres_nao_tem_protecao_de_queda(colab_db):
    colab_db.sincronizar(_base(10))

    resumo = colab_db.sincronizar(_base(2))  # fonte postgres: regra antiga

    assert resumo.desligados == 8
    assert resumo.desligados_agora == []


# ── Unidade por vários nomes ────────────────────────────────────────────────

@pytest.mark.integration
def test_alias_com_varios_nomes(colab_db, criar_unidade):
    ribeira = criar_unidade(nome="Revalle Ribeira", alias_rh="RV-RP; Revalle Ribeira do Pombal")

    assert colab_db.resolver_unidade_id("RV-RP") == ribeira["id"]
    assert colab_db.resolver_unidade_id("revalle  RIBEIRA do Pombal") == ribeira["id"]
    assert colab_db.resolver_unidade_id("RV") is None

    colab_db.sincronizar([_reg(1, unidade="Revalle Ribeira do Pombal")], fonte="api")
    assert _por_cpf(colab_db, 1)["unidade_id"] == ribeira["id"]


# ── Escolha da fonte ────────────────────────────────────────────────────────

@pytest.mark.unit
def test_fonte_configurada(monkeypatch):
    from app.services.colaboradores_source import fonte_configurada

    s = _config.settings
    monkeypatch.setattr(s, "COLABORADORES_FONTE", "")
    monkeypatch.setattr(s, "TANGERINO_TOKEN", "tok")
    assert fonte_configurada() == "api"
    monkeypatch.setattr(s, "TANGERINO_TOKEN", "  ")
    assert fonte_configurada() == "postgres"
    monkeypatch.setattr(s, "COLABORADORES_FONTE", "api")
    assert fonte_configurada() == "api"
    monkeypatch.setattr(s, "TANGERINO_TOKEN", "tok")
    monkeypatch.setattr(s, "COLABORADORES_FONTE", " Postgres ")
    assert fonte_configurada() == "postgres"


@pytest.mark.unit
def test_ler_da_fonte_escolhe_a_api(monkeypatch, fonte_api):
    from app.services import colaboradores_api, colaboradores_source

    monkeypatch.setattr(colaboradores_api, "ler_todos", lambda: [_reg(1)])
    monkeypatch.setattr(colaboradores_source, "ler_todos", lambda: pytest.fail("leu o Postgres"))

    assert [r.cpf for r in colaboradores_source.ler_da_fonte()] == [_cpf(1)]


@pytest.mark.unit
def test_job_a_cada_15_min_com_api(monkeypatch, fonte_api):
    from app import jobs
    from app.services import scheduler

    scheduler.limpar_jobs()
    try:
        monkeypatch.setattr(_config.settings, "COLABORADORES_DATABASE_URL", "")
        monkeypatch.setattr(_config.settings, "COLABORADORES_SYNC_MINUTOS", 15)
        jobs.registrar_jobs()
        job = scheduler.jobs_registrados()["sincronizar_colaboradores"]
        assert job.a_cada_segundos == 900
        assert job.diariamente_as is None
    finally:
        scheduler.limpar_jobs()


@pytest.mark.unit
@pytest.mark.parametrize("minutos", [0, -5])
def test_job_com_intervalo_menor_que_1_minuto_usa_1(monkeypatch, fonte_api, caplog, minutos):
    import logging

    from app import jobs
    from app.services import scheduler

    jobs._minutos_fora_do_limite_avisados.discard(minutos)
    scheduler.limpar_jobs()
    try:
        monkeypatch.setattr(_config.settings, "COLABORADORES_DATABASE_URL", "")
        monkeypatch.setattr(_config.settings, "COLABORADORES_SYNC_MINUTOS", minutos)
        with caplog.at_level(logging.WARNING, logger="app.jobs"):
            jobs.registrar_jobs()
            jobs.registrar_jobs()
        assert scheduler.jobs_registrados()["sincronizar_colaboradores"].a_cada_segundos == 60
        avisos = [r for r in caplog.records if r.name == "app.jobs" and "COLABORADORES_SYNC_MINUTOS" in r.getMessage()]
        assert len(avisos) == 1  # avisa uma vez só
    finally:
        scheduler.limpar_jobs()


@pytest.mark.unit
def test_testes_nunca_apontam_para_as_apis_reais():
    assert _config.settings.TANGERINO_EMPLOYER_BASE == "http://tangerino.invalid"
    assert _config.settings.SOLIDES_BASE == "http://solides.invalid"


@pytest.mark.unit
def test_cache_da_consulta_por_cpf_le_a_api_uma_vez_com_requisicoes_simultaneas(monkeypatch, fonte_api):
    from app.services import colaboradores_api

    leituras = []

    def ler_devagar():
        leituras.append(1)
        time.sleep(0.2)
        return [_reg(1)]

    monkeypatch.setattr(colaboradores_api, "ler_todos", ler_devagar)
    resultados = []
    threads = [
        threading.Thread(target=lambda: resultados.append(colaboradores_api.buscar_por_cpf(_cpf(1))))
        for _ in range(5)
    ]
    for t in threads:
        t.start()
    for t in threads:
        t.join()

    assert len(leituras) == 1
    assert [r.nome for r in resultados] == ["Pessoa 01"] * 5


# ── Rotas e execução completa com a fonte api ───────────────────────────────

@pytest.mark.integration
def test_consulta_cpf_usa_fonte_api(client_gestor, monkeypatch, fonte_api):
    from app.services import colaboradores_api, colaboradores_source

    monkeypatch.setattr(colaboradores_api, "buscar_por_cpf", lambda cpf: _reg(1, nome="Da API"))
    monkeypatch.setattr(colaboradores_source, "buscar_por_cpf", lambda cpf: pytest.fail("consultou o Postgres"))

    resp = client_gestor.get(f"/api/colaboradores/cpf/{_cpf(1)}")

    assert resp.status_code == 200
    assert resp.json()["nome"] == "Da API"
    assert resp.json()["local"] is False


@pytest.mark.integration
def test_status_configurado_com_fonte_api(client_gestor, monkeypatch, fonte_api):
    monkeypatch.setattr(_config.settings, "COLABORADORES_DATABASE_URL", "")

    assert client_gestor.get("/api/colaboradores/sincronizacao").json()["configurado"] is True


@pytest.mark.integration
def test_executar_sincronizacao_com_fonte_api(colab_db, monkeypatch, fonte_api):
    from app.db.colaborador_db import executar_sincronizacao
    from app.services import colaboradores_api
    from app.services.audit import AuditContext

    monkeypatch.setattr(colaboradores_api, "ler_todos", lambda: _base(3))
    monkeypatch.setattr(_config.settings, "COLABORADORES_DATABASE_URL", "")

    resumo = executar_sincronizacao(colab_db, AuditContext.sistema())

    assert resumo.criados == 3
    assert colab_db.ultima_sync()["status"] == "ok"


@pytest.mark.integration
def test_falha_da_api_nao_grava_nada(colab_db, monkeypatch, fonte_api):
    from app.db.colaborador_db import executar_sincronizacao
    from app.services import colaboradores_api
    from app.services.audit import AuditContext
    from app.services.colaboradores_source import ColaboradoresIndisponivel

    colab_db.sincronizar(_base(3), fonte="api")

    def cai():
        raise ColaboradoresIndisponivel(colaboradores_api.MSG_TANGERINO)

    monkeypatch.setattr(colaboradores_api, "ler_todos", cai)
    with pytest.raises(ColaboradoresIndisponivel):
        executar_sincronizacao(colab_db, AuditContext.sistema())

    assert all(_por_cpf(colab_db, n)["situacao"] == "ativo" for n in (1, 2, 3))
    ultima = colab_db.ultima_sync()
    assert (ultima["status"], ultima["erro"]) == ("erro", colaboradores_api.MSG_TANGERINO)


@pytest.mark.integration
def test_queda_grande_fica_no_log_de_sincronizacao(colab_db, monkeypatch, fonte_api):
    from app.db.colaborador_db import executar_sincronizacao
    from app.services import colaboradores_api
    from app.services.audit import AuditContext

    colab_db.sincronizar(_base(10), fonte="api")
    monkeypatch.setattr(colaboradores_api, "ler_todos", lambda: _base(5))

    with pytest.raises(ColaboradoresSourceError):
        executar_sincronizacao(colab_db, AuditContext.sistema())

    ultima = colab_db.ultima_sync()
    assert (ultima["status"], ultima["erro"]) == ("erro", MSG_QUEDA)


# ── Rodada de revisão 1 ─────────────────────────────────────────────────────

@pytest.mark.integration
def test_modo_api_manual_nao_e_desligado_por_demissao_antiga(colab_db):
    from datetime import timedelta

    manual_id = colab_db.criar_manual({"cpf": _cpf(1), "nome": "Terceiro Manual"})

    resumo = colab_db.sincronizar(
        [_reg(1, situacao="desligado", demissao=date.today() - timedelta(days=730))], fonte="api"
    )

    linha = colab_db.obter(manual_id)
    assert (linha["origem"], linha["situacao"], linha["nome"]) == ("manual", "ativo", "Terceiro Manual")
    assert linha["sincronizado_em"] is None
    assert resumo.desligados_agora == []
    assert (resumo.atualizados, resumo.desligados) == (0, 0)


@pytest.mark.integration
def test_modo_api_manual_e_desligado_por_demissao_posterior_ao_cadastro(colab_db, executar_sql):
    from datetime import timedelta

    manual_id = colab_db.criar_manual({"cpf": _cpf(1), "nome": "Terceiro Manual"})
    executar_sql(
        "UPDATE colaboradores SET criado_em = UTC_TIMESTAMP() - INTERVAL 10 DAY WHERE id=%s", (manual_id,)
    )
    ontem = date.today() - timedelta(days=1)

    resumo = colab_db.sincronizar([_reg(1, situacao="desligado", demissao=ontem)], fonte="api")

    linha = colab_db.obter(manual_id)
    assert (linha["origem"], linha["situacao"]) == ("rh", "desligado")
    assert resumo.desligados_agora == [{"id": manual_id, "demissao": ontem}]


@pytest.mark.integration
def test_sincronizacao_sem_mudanca_nao_vai_para_a_auditoria(colab_db, monkeypatch, fonte_api):
    from app.db.colaborador_db import executar_sincronizacao
    from app.db.database_mysql import get_cursor
    from app.services import colaboradores_api
    from app.services.audit import AuditContext

    monkeypatch.setattr(colaboradores_api, "ler_todos", lambda: _base(3))
    executar_sincronizacao(colab_db, AuditContext.sistema())
    executar_sincronizacao(colab_db, AuditContext.sistema())  # nada mudou

    with get_cursor(commit=False) as cur:
        cur.execute("SELECT COUNT(*) AS n FROM audit_log WHERE entidade='colaborador' AND acao='sincronizar'")
        assert cur.fetchone()["n"] == 1
        cur.execute("SELECT COUNT(*) AS n FROM colaboradores_sync WHERE status='ok'")
        assert cur.fetchone()["n"] == 2


@pytest.mark.unit
def test_houve_mudanca():
    from app.db.colaborador_db import ResumoSync, _houve_mudanca

    assert not _houve_mudanca(ResumoSync(10, 0, 0, 0, ignorados=2))
    assert _houve_mudanca(ResumoSync(10, 1, 0, 0))
    assert _houve_mudanca(ResumoSync(10, 0, 1, 0))
    assert _houve_mudanca(ResumoSync(10, 0, 0, 1))
    assert _houve_mudanca(ResumoSync(10, 0, 0, 0, eventos_abertos=1))


@pytest.mark.unit
def test_leitura_da_sincronizacao_segura_a_trava_e_guarda_no_cache(monkeypatch, fonte_api):
    from app.services import colaboradores_api, colaboradores_source

    leituras = []

    def ler():
        assert colaboradores_api._cache_lock.locked()
        leituras.append(1)
        return [_reg(1)]

    monkeypatch.setattr(colaboradores_api, "ler_todos", ler)

    assert [r.cpf for r in colaboradores_source.ler_da_fonte("api")] == [_cpf(1)]
    # A consulta por CPF aproveita o que a sincronização leu.
    assert colaboradores_api.buscar_por_cpf(_cpf(1)).nome == "Pessoa 01"
    assert len(leituras) == 1


@pytest.mark.integration
def test_queda_maxima_acima_do_limite_vale_0_9(colab_db, monkeypatch, caplog):
    import logging

    from app.db import colaborador_db

    colab_db.sincronizar(_base(10), fonte="api")
    monkeypatch.setattr(_config.settings, "COLABORADORES_QUEDA_MAXIMA", 1.5)
    monkeypatch.setattr(colaborador_db, "_quedas_fora_do_limite_avisadas", set())
    so_demitido = [_reg(1, situacao="desligado", demissao=date(2026, 12, 20))]

    with caplog.at_level(logging.WARNING, logger="app.db.colaborador_db"):
        for _ in range(2):
            with pytest.raises(ColaboradoresSourceError, match="muito menos ativos"):
                colab_db.sincronizar(so_demitido, fonte="api")  # 0 < 10% de 10

    avisos = [r for r in caplog.records if "COLABORADORES_QUEDA_MAXIMA" in r.getMessage()]
    assert len(avisos) == 1


@pytest.mark.integration
def test_queda_maxima_negativa_vale_zero(colab_db, monkeypatch):
    colab_db.sincronizar(_base(10), fonte="api")
    monkeypatch.setattr(_config.settings, "COLABORADORES_QUEDA_MAXIMA", -0.5)

    colab_db.sincronizar(_base(10), fonte="api")  # sem o limite, exigiria 15 ativos
    with pytest.raises(ColaboradoresSourceError):
        colab_db.sincronizar(_base(9), fonte="api")


@pytest.mark.unit
def test_fonte_invalida_avisa_uma_vez(monkeypatch, caplog):
    import logging

    from app.services import colaboradores_source

    monkeypatch.setattr(colaboradores_source, "_fontes_invalidas_avisadas", set())
    monkeypatch.setattr(_config.settings, "COLABORADORES_FONTE", "tangerino")
    monkeypatch.setattr(_config.settings, "TANGERINO_TOKEN", "tok")

    with caplog.at_level(logging.WARNING, logger="app.services.colaboradores_source"):
        assert colaboradores_source.fonte_configurada() == "api"
        assert colaboradores_source.fonte_configurada() == "api"

    assert len([r for r in caplog.records if "COLABORADORES_FONTE" in r.getMessage()]) == 1


@pytest.mark.unit
def test_suite_presa_a_fonte_postgres():
    # conftest força a fonte postgres e esvazia os tokens, mesmo com backend/.env preenchido.
    from app.services.colaboradores_source import fonte_configurada

    assert fonte_configurada() == "postgres"
    assert _config.settings.TANGERINO_TOKEN == ""
    assert _config.settings.SOLIDES_TOKEN == ""


def test_datas_do_rh_ficam_na_ficha(colab_db):
    """Admissão e demissão acompanham a fonte; admissão ausente não apaga a gravada."""
    base = _base(8)
    base[0] = _reg(1, admissao=date(2020, 3, 2))
    colab_db.sincronizar(base, fonte="api")
    assert (_por_cpf(colab_db, 1)["admissao"], _por_cpf(colab_db, 1)["demissao"]) == (date(2020, 3, 2), None)

    base[0] = _reg(1, situacao="desligado", demissao=date(2026, 12, 1))
    colab_db.sincronizar(base, fonte="api")
    assert (_por_cpf(colab_db, 1)["admissao"], _por_cpf(colab_db, 1)["demissao"]) == (date(2020, 3, 2), date(2026, 12, 1))

    # Voltou para a empresa: vale a admissão nova e some a demissão antiga.
    base[0] = _reg(1, admissao=date(2027, 1, 5))
    colab_db.sincronizar(base, fonte="api")
    assert (_por_cpf(colab_db, 1)["admissao"], _por_cpf(colab_db, 1)["demissao"]) == (date(2027, 1, 5), None)
