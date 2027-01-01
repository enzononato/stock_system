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
        if isinstance(r, httpx.Response):
            return r
        return httpx.Response(r)

    monkeypatch.setattr(sites, "_transporte", httpx.MockTransport(responder))
    monkeypatch.setattr(sites.settings, "SITES_PROXY", "")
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


# ---------- a rede que não deixa visitar ----------

def test_visita_que_a_rede_barrou_nao_e_queda_do_site(client_gestor, rede):
    from app.services import sites

    ident = _criar(client_gestor)
    sites.visitar_todos()
    rede["portal.teste"] = httpx.ProxyError("407 Proxy Authentication Required")
    sites.visitar_todos()
    site = _site(client_gestor, ident)
    assert site["aviso"] == "O proxy da rede pediu usuário e senha para abrir este endereço"
    # A visita que não saiu não conta: nem falha, nem tempo no ar.
    assert (site["situacao"], site["disponibilidade_pct"], sum(p["visitas"] for p in site["serie"])) == ("no_ar", 100.0, 1)
    rede["portal.teste"] = 407
    sites.visitar_todos()
    assert _site(client_gestor, ident)["aviso"].startswith("O proxy da rede pediu")
    rede["portal.teste"] = httpx.ProxyError("403 Forbidden")
    sites.visitar_todos()
    assert _site(client_gestor, ident)["aviso"] == "O proxy da rede não deixou abrir este endereço"
    rede["portal.teste"] = 200
    sites.visitar_todos()
    assert _site(client_gestor, ident)["aviso"] is None


def test_visita_usa_o_proxy_configurado(monkeypatch):
    from app.services import sites

    usados = []

    class Cliente(httpx.Client):
        def __init__(self, **kw):
            usados.append(kw.pop("proxy"))
            super().__init__(**{**kw, "transport": httpx.MockTransport(lambda _: httpx.Response(200))})

    monkeypatch.setattr(sites.httpx, "Client", Cliente)
    monkeypatch.setattr(sites, "endereco_proibido", lambda _: False)
    for proxy in ("", " http://proxy.teste:3128 "):
        monkeypatch.setattr(sites.settings, "SITES_PROXY", proxy)
        assert sites.visitar("https://portal.teste")["ok"] is True
    assert usados == [None, "http://proxy.teste:3128"]


def test_proxy_fora_do_ar_nao_derruba_todos_os_sites():
    from app.services.sites import _aviso

    recusou = httpx.ConnectError("[Errno 111] Connection refused")
    assert _aviso(recusou, "http://proxy.teste:3128") == "O proxy da rede não respondeu"
    # Sem proxy no caminho, quem recusou foi o site; certificado vencido e erro 503 também são dele.
    assert _aviso(recusou, None) is None
    assert _aviso(httpx.ConnectError("certificate verify failed"), "http://proxy.teste:3128") is None
    assert _aviso(httpx.ProxyError("503 Service Unavailable"), "http://proxy.teste:3128") is None


# ---------- histórico e quedas ----------

def test_historico_do_site(client_gestor, client_aprendiz, executar_sql):
    ident = _criar(client_gestor)
    # Fora do ar entre 60 e 57 minutos atrás; uma falha sozinha aos 30.
    for m in range(100, 0, -1):
        _visita(executar_sql, ident, m, ok=m not in (60, 59, 58, 30), ms=400 if m == 10 else 100)
    resp = client_gestor.get(f"/api/sites/{ident}/historico", params={"periodo": "24h"})
    assert resp.status_code == 200, resp.text
    h = resp.json()
    assert (h["passo_minutos"], len(h["serie"])) == (15, 96)
    assert (h["disponibilidade_pct"], h["menor_ms"], h["maior_ms"], h["media_ms"]) == (96.0, 100, 400, 103.1)
    assert (sum(p["visitas"] for p in h["serie"]), sum(p["falhas"] for p in h["serie"])) == (100, 4)
    assert max(p["pico_ms"] or 0 for p in h["serie"]) == 400
    assert h["leituras_desde"] is not None
    # Uma falha sozinha é instabilidade, não queda.
    [q] = h["quedas"]
    assert (q["minutos"], q["fim"] is not None) == (3, True)
    assert client_gestor.get("/api/sites/999/historico").status_code == 404
    assert client_gestor.get(f"/api/sites/{ident}/historico", params={"periodo": "1ano"}).status_code == 422
    assert client_aprendiz.get(f"/api/sites/{ident}/historico").status_code == 403


@pytest.mark.parametrize("periodo, passo, pontos", [
    ("1h", 1, 60), ("6h", 5, 72), ("24h", 15, 96), ("3d", 60, 72), ("7d", 60, 168), ("30d", 360, 120),
])
def test_periodos_do_historico_do_site(client_gestor, executar_sql, periodo, passo, pontos):
    ident = _criar(client_gestor)
    _visita(executar_sql, ident, 1)
    h = client_gestor.get(f"/api/sites/{ident}/historico", params={"periodo": periodo}).json()
    assert (h["passo_minutos"], len(h["serie"]), sum(p["visitas"] for p in h["serie"])) == (passo, pontos, 1)


def test_ultimas_quedas_de_todos_os_sites(client_gestor, client_tecnico, client_aprendiz, executar_sql):
    portal, vendas = _criar(client_gestor), _criar(client_gestor, "Vendas", "https://vendas.teste")
    for m in range(200, 0, -1):
        _visita(executar_sql, portal, m, ok=not 100 <= m < 110)
        _visita(executar_sql, vendas, m, ok=m > 5)
    quedas = client_tecnico.get("/api/sites/quedas").json()
    # A mais recente primeiro; a que ainda não acabou vem sem fim.
    assert [(q["id"], q["nome"], q["minutos"], q["fim"] is None) for q in quedas] == [
        (str(vendas), "Vendas", 5, True), (str(portal), "Portal", 10, False),
    ]
    assert client_aprendiz.get("/api/sites/quedas").status_code == 403


def test_sistema_desligado_no_meio_da_queda_nao_estica_o_tempo(client_gestor, executar_sql):
    ident = _criar(client_gestor)
    for m, ok in [(503, True), (502, False), (501, False), (500, False), (2, True), (1, True)]:
        _visita(executar_sql, ident, m, ok)
    [q] = client_gestor.get("/api/sites/quedas").json()
    assert (q["minutos"], q["fim"] is None) == (3, False)


class _Conexao:
    """Conexão https de mentira: só sabe dizer até quando vale o certificado."""

    def __init__(self, fim):
        self.fim = fim

    def get_extra_info(self, nome):
        return self if nome == "ssl_object" else None

    def getpeercert(self):
        return {"notAfter": self.fim}


def test_visita_guarda_a_validade_do_certificado(client_gestor, rede):
    from app.services import sites

    def com_certificado(codigo, fim, **cabecalhos):
        return httpx.Response(codigo, headers=cabecalhos, extensions={"network_stream": _Conexao(fim)})

    rede["portal.teste"] = com_certificado(302, "Mar 14 02:00:00 2027 GMT", Location="https://login.teste/")
    rede["login.teste"] = com_certificado(200, "Dec 31 12:00:00 2027 GMT")
    ident = _criar(client_gestor)
    sites.visitar_todos()
    assert _site(client_gestor, ident)["certificado_ate"] == "2027-03-13"  # 23h em Brasília
    # Sem resposta, continua valendo o que se sabia; outro endereço, outra história.
    rede["portal.teste"] = httpx.ConnectError("Connection refused")
    sites.visitar_todos()
    assert _site(client_gestor, ident)["certificado_ate"] == "2027-03-13"
    client_gestor.put(f"/api/sites/{ident}", json={"nome": "Portal", "url": "http://outro.teste", "ativo": True})
    assert _site(client_gestor, ident)["certificado_ate"] is None


def test_validade_do_dominio(client_gestor, monkeypatch, executar_sql):
    from app.services import dominios

    perguntas = []
    respostas = {
        "loja.com.br": httpx.Response(200, json={"events": [
            {"eventAction": "registration", "eventDate": "2010-01-01T00:00:00Z"},
            {"eventAction": "expiration", "eventDate": "2027-05-10T00:00:00Z"},
        ]}),
        "www.usp.br": httpx.Response(404), "usp.br": httpx.Response(200, json={"events": []}),
        "loja.com": httpx.Response(429),
    }

    def registro(pedido):
        dominio = pedido.url.path.rsplit("/", 1)[1]
        perguntas.append(dominio)
        return respostas[dominio]

    monkeypatch.setattr(dominios, "_transporte", httpx.MockTransport(registro))
    monkeypatch.setattr(dominios.settings, "SITES_PROXY", "")
    ids = {
        nome: _criar(client_gestor, nome, url) for nome, url in (
            ("Loja", "https://www.loja.com.br"), ("Loja 2", "https://www.loja.com.br/vendas"), ("USP", "https://www.usp.br"),
            ("Fora", "https://loja.com"), ("Interno", "http://10.1.2.3"), ("Intranet", "http://intranet"),
        )
    }
    dominios.conferir()
    assert sorted(perguntas) == ["loja.com", "loja.com.br", "usp.br", "www.usp.br"]
    achados = {nome: _site(client_gestor, i)["dominio_ate"] for nome, i in ids.items()}
    assert achados == {"Loja": "2027-05-10", "Loja 2": "2027-05-10", "USP": None, "Fora": None, "Interno": None, "Intranet": None}

    # No mesmo dia só insiste com quem não respondeu.
    perguntas.clear()
    respostas["loja.com"] = httpx.Response(200, json={"events": [{"eventAction": "expiration", "eventDate": "2028-01-02T03:04:05Z"}]})
    dominios.conferir()
    assert perguntas == ["loja.com"]
    assert _site(client_gestor, ids["Fora"])["dominio_ate"] == "2028-01-02"
