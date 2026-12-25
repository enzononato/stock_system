"""Sites acompanhados: cadastro, visitas e situação."""
from datetime import timedelta

import httpx
import pytest

pytestmark = pytest.mark.integration


@pytest.fixture
def rede(monkeypatch):
    """Internet de mentira: `respostas[host]` é um código ou uma exceção."""
    from app.services import sites

    respostas = {}

    def responder(pedido: httpx.Request) -> httpx.Response:
        r = respostas.get(pedido.url.host, 200)
        if isinstance(r, Exception):
            raise r
        if isinstance(r, str):
            return httpx.Response(302, headers={"Location": r})
        return httpx.Response(r)

    monkeypatch.setattr(sites, "_transporte", httpx.MockTransport(responder))
    return respostas


def _criar(cliente, nome="Portal", url="https://portal.teste", **extra):
    resp = cliente.post("/api/sites", json={"nome": nome, "url": url, **extra})
    assert resp.status_code == 201, resp.text
    return resp.json()["id"]


def _site(cliente, site_id):
    return next(s for s in cliente.get("/api/sites").json() if s["id"] == site_id)


def _visita(executar_sql, site_id, minutos, ok=True, ms=100):
    from app.services.sites import agora_utc

    executar_sql(
        "INSERT INTO site_verificacoes (site_id, verificado_em, ok, tempo_ms) VALUES (%s, %s, %s, %s)",
        (site_id, agora_utc() - timedelta(minutes=minutos), ok, ms if ok else None),
    )


def test_ti_cadastra_e_so_o_gestor_remove(client_gestor, client_tecnico, client_aprendiz):
    dados = {"nome": "Portal", "url": "portal.teste"}
    assert client_aprendiz.get("/api/sites").status_code == 403
    assert client_aprendiz.post("/api/sites", json=dados).status_code == 403
    ident = _criar(client_tecnico, url="portal.teste")
    assert client_aprendiz.put(f"/api/sites/{ident}", json=dados).status_code == 403
    assert client_tecnico.put(f"/api/sites/{ident}", json=dados).status_code == 204
    # Remover apaga o histórico junto.
    assert client_tecnico.delete(f"/api/sites/{ident}").status_code == 403
    site = _site(client_tecnico, ident)
    assert site["url"] == "https://portal.teste"
    assert (site["situacao"], site["disponibilidade_pct"], len(site["serie"])) == ("sem_dados", None, 48)


@pytest.mark.parametrize("url", [
    "", "ftp://x.com", "https://", "https://a b.com", "https://eu:senha@x.com",
    "http://localhost:8000", "http://127.0.0.1", "http://169.254.169.254/latest", "http://[::1]/", "http://x.com:99999",
])
def test_endereco_invalido(client_gestor, url):
    assert client_gestor.post("/api/sites", json={"nome": "X", "url": url}).status_code == 422


def test_nome_repetido_e_site_inexistente(client_gestor):
    _criar(client_gestor)
    assert client_gestor.post("/api/sites", json={"nome": "Portal", "url": "https://b.teste"}).status_code == 409
    assert client_gestor.put("/api/sites/999", json={"nome": "Y", "url": "https://b.teste"}).status_code == 404
    assert client_gestor.delete("/api/sites/999").status_code == 404


def test_visita_grava_resposta_e_motivo_da_falha(client_gestor, rede):
    from app.services import sites

    rede.update({
        "login.teste": 401, "erro.teste": 502, "lento.teste": httpx.ReadTimeout("x"),
        "volta.teste": "http://127.0.0.1/segredo",
    })
    ids = {h: _criar(client_gestor, h, f"https://{h}.teste") for h in ("bom", "login", "erro", "lento", "volta")}
    pausado = _criar(client_gestor, "pausado", "https://pausado.teste", ativo=False)
    assert sites.visitar_todos() == 5

    assert _site(client_gestor, ids["bom"])["situacao"] == "no_ar"
    assert _site(client_gestor, ids["login"])["situacao"] == "no_ar"  # pediu login: está de pé
    erro = _site(client_gestor, ids["erro"])
    assert (erro["situacao"], erro["http_status"], erro["erro"]) == ("instavel", 502, "O site respondeu com o erro 502")
    assert _site(client_gestor, ids["lento"])["erro"] == "Não respondeu em 10 segundos"
    assert _site(client_gestor, ids["volta"])["erro"] == "O endereço aponta para o próprio servidor"
    assert _site(client_gestor, pausado)["situacao"] == "pausado"

    sites.visitar_todos()
    assert _site(client_gestor, ids["erro"])["situacao"] == "fora"  # duas falhas seguidas


@pytest.mark.parametrize("visitas, esperada", [
    ([(3, True, 100), (2, False, 0), (1, True, 100)], "instavel"),
    ([(120, False, 0), (1, True, 100)], "no_ar"),
    ([(2, True, 5000), (1, True, 4000)], "instavel"),
    ([(20, True, 100)], "sem_dados"),
])
def test_situacao(client_gestor, executar_sql, visitas, esperada):
    ident = _criar(client_gestor)
    for minutos, ok, ms in visitas:
        _visita(executar_sql, ident, minutos, ok, ms)
    assert _site(client_gestor, ident)["situacao"] == esperada


def test_disponibilidade_e_serie_de_24_horas(client_gestor, executar_sql):
    ident = _criar(client_gestor)
    for minutos, ok, ms in [(60 * 30, False, 0), (590, True, 100), (589, True, 300), (588, False, 0), (1, True, 50)]:
        _visita(executar_sql, ident, minutos, ok, ms)
    site = _site(client_gestor, ident)
    assert site["disponibilidade_pct"] == 75.0  # a de 30 horas atrás não conta
    cheios = [(p["tempo_ms"], p["visitas"], p["falhas"]) for p in site["serie"] if p["visitas"]]
    assert cheios == [(200, 3, 1), (50, 1, 0)]


def test_trocar_o_endereco_descarta_as_visitas_antigas(client_gestor, executar_sql):
    ident = _criar(client_gestor)
    _visita(executar_sql, ident, 1)
    assert client_gestor.put(f"/api/sites/{ident}", json={"nome": "Novo", "url": "https://portal.teste"}).status_code == 204
    assert _site(client_gestor, ident)["situacao"] == "no_ar"
    client_gestor.put(f"/api/sites/{ident}", json={"nome": "Novo", "url": "https://outro.teste"})
    assert _site(client_gestor, ident)["situacao"] == "sem_dados"
    assert client_gestor.delete(f"/api/sites/{ident}").status_code == 204
    assert client_gestor.get("/api/sites").json() == []


def test_visitas_com_mais_de_30_dias_sao_apagadas(client_gestor, executar_sql, rede):
    from app.db.site_db import SiteDBManager
    from app.services import sites

    ident = _criar(client_gestor)
    _visita(executar_sql, ident, 31 * 24 * 60)
    sites.visitar_todos()
    assert len(SiteDBManager().visitas_desde(sites.agora_utc() - timedelta(days=60))) == 1


def test_tarefa_agendada_a_cada_minuto():
    from app import jobs
    from app.services import scheduler

    scheduler.limpar_jobs()
    try:
        jobs.registrar_jobs()
        assert scheduler.jobs_registrados()["visitar_sites"].a_cada_segundos == 60
    finally:
        scheduler.limpar_jobs()
