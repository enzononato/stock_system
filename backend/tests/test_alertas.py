"""Limites e alertas: quando avisar, quando encerrar, e-mail, chamado e cadastro."""
from datetime import datetime, timedelta

import pytest

pytestmark = pytest.mark.integration

EMAIL = "ti@revalle.com.br"


def _equip(ident, nome, tipo, local=None, situacao="no_ar", latencia=None):
    return {"id": ident, "nome": nome, "tipo": tipo, "local": local, "ip": None,
            "situacao": situacao, "latencia_ms": latencia, "problemas": 0}


class Mundo:
    """O que o Zabbix diria, e o relógio."""

    def __init__(self):
        self.agora = datetime(2026, 12, 20, 10, 0)
        self.uso = {"1": (20, 50, [{"nome": "C:", "usado_pct": 40}]), "2": (10, 30, [])}
        self.equipamentos = {
            "1": _equip("1", "SRV-ERP", "Servidores", "JUAZEIRO"),
            "2": _equip("2", "VM-ARQUIVOS", "Maquinas virtuais", "JUAZEIRO"),
            "3": _equip("3", "Internet - SENHOR-DO-BONFIM - 1.2.3.4", "Links", latencia=8.0),
            **{f"s{n}": _equip(f"s{n}", f"Switch {n}", "Switches", "SENHOR-DO-BONFIM") for n in range(4)},
            # Computador desligado é rotina: não entra na conta da unidade.
            **{f"p{n}": _equip(f"p{n}", f"PC-{n}", "PCs", "SENHOR-DO-BONFIM", "fora") for n in range(9)},
        }
        self.falha = None
        self.com_zabbix = True
        self.sites = []

    def resumo(self):
        if self.falha:
            raise self.falha
        return {"equipamentos": list(self.equipamentos.values()), "problemas": [], "lido_em": ""}

    def servidores(self):
        return [
            {"equipamento": self.equipamentos[i], "cpu_pct": cpu, "memoria_pct": mem, "discos": discos}
            for i, (cpu, mem, discos) in self.uso.items() if i in self.equipamentos
        ]

    def rodar(self, minutos=1, vezes=1):
        from app.services import alertas

        for _ in range(vezes):
            self.agora += timedelta(minutes=minutos)
            alertas.avaliar()


@pytest.fixture
def mundo(monkeypatch):
    from app.services import alertas, mail

    m = Mundo()
    monkeypatch.setattr(alertas.zabbix, "configurado", lambda: m.com_zabbix)
    monkeypatch.setattr(alertas.sites, "situacoes", lambda _db: m.sites)
    monkeypatch.setattr(alertas.zabbix, "resumo", m.resumo)
    monkeypatch.setattr(alertas.zabbix_servidores, "servidores", m.servidores)
    monkeypatch.setattr(alertas, "agora_local", lambda: m.agora)
    mail.limpar_outbox()
    yield m
    mail.limpar_outbox()


def _limite(cliente, **extra):
    corpo = {"medida": "memoria", "alvo_id": None, "alvo_nome": None, "valor": 90, "duracao_min": 5,
             "gravidade": "critico", "ativo": True, "avisar_email": True, "abrir_chamado": False, **extra}
    resp = cliente.post("/api/alertas/limites", json=corpo)
    assert resp.status_code == 201, resp.text
    return resp.json()


def _alertas(cliente):
    resp = cliente.get("/api/alertas")
    assert resp.status_code == 200, resp.text
    return resp.json()["alertas"]


def _historico(cliente):
    return cliente.get("/api/alertas/historico").json()["items"]


def _enviados():
    from app.services.mail import outbox

    return outbox


# ---------- quando avisar ----------

def test_so_vira_alerta_depois_do_tempo_e_encerra_quando_volta(client_gestor, client_tecnico, mundo):
    _limite(client_gestor)
    mundo.uso["1"] = (20, 93, [])
    mundo.rodar(vezes=5)  # 10:01 a 10:05: ainda não completou 5 minutos
    assert _alertas(client_tecnico) == []
    mundo.rodar()
    [a] = _alertas(client_tecnico)
    assert (a["medida"], a["alvo_nome"], a["valor"], a["limite"], a["gravidade"]) == ("memoria", "SRV-ERP", 93, 90, "critico")
    assert (a["desde"], a["encerrado_em"], a["local"]) == ("2026-12-20T10:01:00", None, "JUAZEIRO")

    mundo.uso["1"] = (20, 97, [])
    mundo.rodar()
    mundo.uso["1"] = (20, 91, [])
    mundo.rodar()
    [a] = _alertas(client_tecnico)
    assert (a["valor"], a["pior_valor"]) == (91, 97)

    mundo.uso["1"] = (20, 60, [])
    mundo.rodar()
    assert _alertas(client_tecnico) == []
    [h] = _historico(client_tecnico)
    assert (h["alvo_nome"], h["encerrado_em"], h["pior_valor"]) == ("SRV-ERP", "2026-12-20T10:09:00", 97)


def test_pico_curto_nao_vira_alerta_nem_historico(client_gestor, mundo):
    _limite(client_gestor)
    mundo.uso["1"] = (20, 99, [])
    mundo.rodar(vezes=3)
    mundo.uso["1"] = (20, 50, [])
    mundo.rodar()
    mundo.uso["1"] = (20, 99, [])
    mundo.rodar(vezes=4)
    assert _alertas(client_gestor) == [] and _historico(client_gestor) == []


def test_duracao_zero_avisa_na_primeira_leitura(client_gestor, mundo):
    _limite(client_gestor, medida="processador", valor=80, duracao_min=0)
    mundo.uso["2"] = (80, 10, [])
    mundo.rodar()
    assert [a["alvo_nome"] for a in _alertas(client_gestor)] == ["VM-ARQUIVOS"]


def test_disco_usa_o_mais_cheio(client_gestor, mundo):
    _limite(client_gestor, medida="disco", valor=85, duracao_min=0)
    mundo.uso["1"] = (1, 1, [{"nome": "D:", "usado_pct": 92}, {"nome": "C:", "usado_pct": 88}])
    mundo.rodar()
    [a] = _alertas(client_gestor)
    assert (a["valor"], a["detalhe"], a["texto"]) == (92, "Disco D:", "Disco D: em 92% (limite 85%).")


def test_sem_leitura_mantem_o_alerta_e_nao_cria_outro(client_gestor, mundo):
    _limite(client_gestor, duracao_min=0)
    mundo.uso["1"] = (20, 95, [])
    mundo.rodar()
    mundo.uso["1"] = (None, None, [])
    mundo.rodar(vezes=3)
    assert len(_alertas(client_gestor)) == 1


def test_buraco_na_leitura_recomeca_a_contagem(client_gestor, mundo):
    """O sistema parado por uma hora não pode contar como uma hora acima do limite."""
    _limite(client_gestor, duracao_min=10)
    mundo.uso["1"] = (20, 95, [])
    mundo.rodar()
    mundo.rodar(minutos=60)
    assert _alertas(client_gestor) == []


def test_limite_proprio_vale_no_lugar_do_geral(client_gestor, mundo):
    _limite(client_gestor, duracao_min=0)
    _limite(client_gestor, duracao_min=0, alvo_id="1", alvo_nome="SRV-ERP", valor=98, gravidade="atencao")
    mundo.uso = {"1": (1, 95, []), "2": (1, 95, [])}
    mundo.rodar()
    assert [a["alvo_nome"] for a in _alertas(client_gestor)] == ["VM-ARQUIVOS"]


def test_limite_proprio_desligado_silencia_so_aquele(client_gestor, mundo):
    _limite(client_gestor, duracao_min=0)
    _limite(client_gestor, duracao_min=0, alvo_id="1", alvo_nome="SRV-ERP", ativo=False)
    mundo.uso = {"1": (1, 95, []), "2": (1, 95, [])}
    mundo.rodar()
    assert [a["alvo_nome"] for a in _alertas(client_gestor)] == ["VM-ARQUIVOS"]


def test_desligar_ou_apagar_o_limite_encerra_o_alerta(client_gestor, mundo):
    limite = _limite(client_gestor, duracao_min=0)
    mundo.uso["1"] = (1, 95, [])
    mundo.rodar()
    assert len(_alertas(client_gestor)) == 1
    assert client_gestor.delete(f"/api/alertas/limites/{limite['id']}").status_code == 204
    mundo.rodar()
    assert _alertas(client_gestor) == []


def test_equipamento_que_saiu_do_zabbix_encerra(client_gestor, mundo):
    _limite(client_gestor, duracao_min=0)
    mundo.uso["1"] = (1, 95, [])
    mundo.rodar()
    del mundo.equipamentos["1"]
    mundo.rodar()
    assert _alertas(client_gestor) == []


# ---------- internet, servidor e energia ----------

def test_link_fora_e_link_lento(client_gestor, mundo):
    _limite(client_gestor, medida="link_fora", valor=None, duracao_min=2)
    _limite(client_gestor, medida="link_lento", valor=150, duracao_min=0, gravidade="atencao")
    mundo.equipamentos["3"]["latencia_ms"] = 180.4
    mundo.rodar()
    assert [(a["medida"], a["valor"]) for a in _alertas(client_gestor)] == [("link_lento", 180)]
    mundo.equipamentos["3"].update(situacao="fora", latencia_ms=None)
    mundo.rodar(vezes=3)
    # O crítico vem primeiro.
    assert [(a["medida"], a["valor"]) for a in _alertas(client_gestor)] == [("link_fora", None), ("link_lento", 180)]


def _site(ident, nome, situacao="no_ar", tempo=200, erro=None, **extra):
    return {
        "id": ident, "nome": nome, "situacao": situacao, "tempo_ms": tempo, "erro": erro,
        "certificado_ate": None, "dominio_ate": None, **extra,
    }


def test_site_fora_do_ar_e_site_lento(client_gestor, mundo):
    _limite(client_gestor, medida="site_fora", valor=None, duracao_min=2)
    _limite(client_gestor, medida="site_lento", valor=3000, duracao_min=0, gravidade="atencao")
    mundo.sites = [_site(1, "Portal", "fora", None, "Conexão recusada"), _site(2, "Banco", "instavel", 4200), _site(3, "ERP")]
    mundo.rodar(vezes=3)
    assert [(a["alvo_nome"], a["texto"]) for a in _alertas(client_gestor)] == [
        ("Portal", "Site fora do ar. Conexão recusada."),
        ("Banco", "Site lento: 4200 ms para abrir (limite 3000 ms)."),
    ]
    mundo.sites = [_site(1, "Portal"), _site(2, "Banco")]
    mundo.rodar()
    assert _alertas(client_gestor) == []


def test_certificado_e_dominio_perto_de_vencer(client_gestor, mundo):
    _limite(client_gestor, medida="site_certificado", valor=14, duracao_min=0, gravidade="atencao")
    _limite(client_gestor, medida="site_dominio", valor=30, duracao_min=0)
    hoje = mundo.agora.date()
    mundo.sites = [
        _site(1, "Portal", certificado_ate=hoje + timedelta(days=14), dominio_ate=hoje + timedelta(days=31)),
        _site(2, "Banco", certificado_ate=hoje + timedelta(days=15), dominio_ate=hoje - timedelta(days=2)),
        _site(3, "ERP"),
    ]
    mundo.rodar()
    achados = {a["alvo_nome"]: (a["valor"], a["texto"]) for a in _alertas(client_gestor)}
    assert achados == {
        "Portal": (14, f"Certificado de segurança perto de vencer. Vence em {hoje + timedelta(days=14):%d/%m/%Y}."),
        "Banco": (0, f"Domínio perto de vencer. Venceu em {hoje - timedelta(days=2):%d/%m/%Y}."),
    }
    # Renovou um; o outro trocou de endereço e ainda não se sabe a validade.
    mundo.sites = [_site(1, "Portal", certificado_ate=hoje + timedelta(days=90)), _site(2, "Banco")]
    mundo.rodar()
    assert _alertas(client_gestor) == []


def test_site_sem_leitura_mantem_e_pausado_encerra(client_gestor, mundo):
    _limite(client_gestor, medida="site_fora", valor=None, duracao_min=0)
    mundo.sites = [_site(1, "Portal", "fora", None)]
    mundo.rodar()
    mundo.sites = [_site(1, "Portal", "sem_dados", None)]
    mundo.rodar()
    assert len(_alertas(client_gestor)) == 1
    mundo.sites = [_site(1, "Portal", "pausado", None)]
    mundo.rodar()
    assert _alertas(client_gestor) == []


def test_sites_sao_conferidos_sem_o_zabbix(client_gestor, mundo):
    from app.services import zabbix

    _limite(client_gestor, medida="site_fora", valor=None, duracao_min=0)
    mundo.sites = [_site(1, "Portal", "fora", None)]
    mundo.falha = zabbix.ZabbixIndisponivel("fora")
    mundo.rodar()
    assert [a["alvo_nome"] for a in _alertas(client_gestor)] == ["Portal"]
    # Site removido encerra mesmo com o Zabbix fora; sem Zabbix nenhum, nada quebra.
    mundo.sites = []
    mundo.rodar()
    assert _alertas(client_gestor) == []
    mundo.com_zabbix = False
    mundo.sites = [_site(2, "Banco", "fora", None)]
    mundo.rodar()
    assert [a["alvo_nome"] for a in _alertas(client_gestor)] == ["Banco"]


def test_servidor_fora(client_gestor, mundo):
    _limite(client_gestor, medida="servidor_fora", valor=None, duracao_min=0)
    mundo.equipamentos["1"]["situacao"] = "fora"
    mundo.equipamentos["s0"]["situacao"] = "fora"
    mundo.equipamentos["2"]["situacao"] = "manutencao"
    mundo.rodar()
    assert [a["alvo_nome"] for a in _alertas(client_gestor)] == ["SRV-ERP"]


@pytest.mark.parametrize("link, frase", [
    ("no_ar", "A internet da unidade continua respondendo: parece falta de energia."),
    ("fora", "A internet da unidade também caiu: pode ser energia ou o link."),
])
def test_unidade_que_apaga_de_uma_vez(client_gestor, mundo, link, frase):
    _limite(client_gestor, medida="energia", valor=60, duracao_min=0)
    for n in range(2):
        mundo.equipamentos[f"s{n}"]["situacao"] = "fora"
    mundo.rodar()
    assert _alertas(client_gestor) == []  # metade fora não chega a 60%
    mundo.equipamentos["s2"]["situacao"] = "fora"
    mundo.equipamentos["3"]["situacao"] = link
    mundo.rodar()
    [a] = _alertas(client_gestor)
    assert (a["alvo_nome"], a["valor"], a["limite"]) == ("SENHOR-DO-BONFIM", 75, 60)
    assert a["texto"] == f"Possível falta de energia. 3 de 4 equipamentos pararam de responder. {frase}"


def test_unidade_pequena_nao_prova_falta_de_energia(client_gestor, mundo):
    _limite(client_gestor, medida="energia", valor=60, duracao_min=0)
    mundo.equipamentos["c"] = _equip("c", "Catraca", "Catracas", "PAULO-AFONSO", "fora")
    mundo.rodar()
    assert _alertas(client_gestor) == []


def test_zabbix_sem_resposta_avisa_e_nao_mexe_nos_outros(client_gestor, mundo):
    from app.services.zabbix import ZabbixIndisponivel

    _limite(client_gestor, duracao_min=0)
    _limite(client_gestor, medida="zabbix_fora", valor=None, duracao_min=2)
    mundo.uso["1"] = (1, 95, [])
    mundo.rodar()
    mundo.falha = ZabbixIndisponivel("x")
    mundo.rodar(vezes=3)
    assert sorted(a["medida"] for a in _alertas(client_gestor)) == ["memoria", "zabbix_fora"]
    mundo.falha = None
    mundo.rodar()
    assert [a["medida"] for a in _alertas(client_gestor)] == ["memoria"]


# ---------- e-mail ----------

def test_email_agrupado_no_comeco_e_no_fim(client_gestor, mundo):
    client_gestor.put("/api/alertas/destinatarios", json={"emails": [EMAIL]})
    _limite(client_gestor, duracao_min=0)
    _limite(client_gestor, medida="disco", valor=85, duracao_min=0, avisar_email=False)
    mundo.uso = {"1": (1, 95, []), "2": (1, 96, [{"nome": "C:", "usado_pct": 99}])}
    mundo.rodar(vezes=3)
    [msg] = _enviados()
    assert msg.to == [EMAIL]
    assert msg.subject == "2 alertas novos — Gestão de TI Revalle"
    assert "SRV-ERP" in msg.text and "Memória em 95% (limite 90%)" in msg.text and "Disco" not in msg.text

    mundo.uso["1"] = (1, 40, [])
    mundo.rodar(vezes=2)
    assert len(_enviados()) == 2
    assert _enviados()[1].subject == "Voltou ao normal: SRV-ERP — Gestão de TI Revalle"


def test_email_que_falhou_sai_na_proxima_vez(client_gestor, mundo, monkeypatch):
    from app.services import alertas

    client_gestor.put("/api/alertas/destinatarios", json={"emails": [EMAIL]})
    _limite(client_gestor, duracao_min=0)
    mundo.uso["1"] = (1, 95, [])
    enviar = alertas.mail.send_mail

    def quebrado(*_a, **_k):
        raise alertas.mail.MailError("fora")

    monkeypatch.setattr(alertas.mail, "send_mail", quebrado)
    mundo.rodar()
    assert len(_alertas(client_gestor)) == 1
    monkeypatch.setattr(alertas.mail, "send_mail", enviar)
    mundo.rodar(vezes=2)
    assert [m.subject for m in _enviados()] == ["Alerta: SRV-ERP — Gestão de TI Revalle"]


def test_sem_destinatario_nao_envia(client_gestor, mundo):
    _limite(client_gestor, duracao_min=0)
    mundo.uso["1"] = (1, 95, [])
    mundo.rodar()
    assert _enviados() == [] and len(_alertas(client_gestor)) == 1


def test_destinatarios(client_gestor, client_tecnico):
    url = "/api/alertas/destinatarios"
    resp = client_gestor.put(url, json={"emails": [" TI@Revalle.com.br ", EMAIL, "cpd@revalle.com.br"]})
    assert resp.status_code == 200, resp.text
    assert resp.json() == {"emails": ["cpd@revalle.com.br", EMAIL]}
    assert client_tecnico.get(url).json() == {"emails": ["cpd@revalle.com.br", EMAIL]}
    assert client_gestor.put(url, json={"emails": ["sem-arroba"]}).status_code == 422
    assert client_gestor.put(url, json={"emails": [f"a{n}@x.com" for n in range(21)]}).status_code == 422
    assert client_tecnico.put(url, json={"emails": []}).status_code == 403


def test_email_de_teste(client_gestor, client_tecnico, mundo):
    url = "/api/alertas/destinatarios/teste"
    assert client_tecnico.post(url).status_code == 403
    resp = client_gestor.post(url)
    assert (resp.status_code, resp.json()["detail"]) == (409, "Cadastre ao menos um e-mail antes de testar.")
    client_gestor.put("/api/alertas/destinatarios", json={"emails": [EMAIL]})
    assert client_gestor.post(url).status_code == 204
    assert [m.to for m in _enviados()] == [[EMAIL]]


# ---------- chamado ----------

def test_abre_chamado_uma_vez_enquanto_ele_estiver_aberto(client_gestor, mundo):
    _limite(client_gestor, medida="link_fora", valor=None, duracao_min=0, abrir_chamado=True)
    for situacao in ("fora", "no_ar", "fora"):
        mundo.equipamentos["3"]["situacao"] = situacao
        mundo.rodar()
    chamados = client_gestor.get("/api/chamados").json()["items"]
    assert [(c["titulo"], c["categoria"], c["prioridade"], c["aberto_por"]) for c in chamados] == [
        ("Internet fora do ar: Internet - SENHOR-DO-BONFIM - 1.2.3.4", "rede", "urgente", "sistema"),
    ]
    [a] = _alertas(client_gestor)
    assert a["chamado_id"] == chamados[0]["id"]
    andamentos = client_gestor.get(f"/api/chamados/{chamados[0]['id']}").json()["andamentos"]
    assert [x["texto"] for x in andamentos] == ["Voltou ao normal às 10:02.", "Aconteceu de novo às 10:03."]

    # Resolvido o chamado, uma nova queda abre outro.
    client_gestor.post(f"/api/chamados/{chamados[0]['id']}/andamentos", json={"texto": "ok", "para_status": "resolvido"})
    for situacao in ("no_ar", "fora"):
        mundo.equipamentos["3"]["situacao"] = situacao
        mundo.rodar()
    assert len(client_gestor.get("/api/chamados").json()["items"]) == 1
    assert client_gestor.get("/api/chamados", params={"situacao": "todos"}).json()["total"] == 2


# ---------- cadastro dos limites ----------

def test_cadastro_de_limite(client_gestor, client_tecnico):
    criado = _limite(client_gestor, alvo_id="1", alvo_nome=" SRV-ERP ")
    assert (criado["alvo_id"], criado["alvo_nome"], criado["valor"]) == ("1", "SRV-ERP", 90)
    url = f"/api/alertas/limites/{criado['id']}"
    corpo = {k: v for k, v in criado.items() if k != "id"}
    assert client_gestor.put(url, json={**corpo, "valor": 80}).json()["valor"] == 80
    assert [x["valor"] for x in client_tecnico.get("/api/alertas/limites").json()] == [80]

    repetido = client_gestor.post("/api/alertas/limites", json=corpo)
    assert (repetido.status_code, repetido.json()["detail"]) == (409, "Já existe um limite de Memória para SRV-ERP.")
    assert client_tecnico.post("/api/alertas/limites", json=corpo).status_code == 403
    assert client_tecnico.put(url, json=corpo).status_code == 403
    assert client_tecnico.delete(url).status_code == 403
    assert client_gestor.delete(url).status_code == 204
    assert client_gestor.delete(url).status_code == 404
    assert client_gestor.put(url, json=corpo).status_code == 404


@pytest.mark.parametrize("corpo", [
    {"medida": "temperatura"}, {"valor": None}, {"valor": 0}, {"valor": 101}, {"duracao_min": -1}, {"duracao_min": 1441},
    {"gravidade": "leve"}, {"medida": "link_lento", "valor": 0}, {"alvo_id": "1", "alvo_nome": None},
    {"medida": "zabbix_fora", "valor": None, "alvo_id": "1", "alvo_nome": "X"},
])
def test_limite_invalido(client_gestor, corpo):
    base = {"medida": "memoria", "valor": 90, "duracao_min": 5, "gravidade": "critico"}
    resp = client_gestor.post("/api/alertas/limites", json={**base, **corpo})
    assert resp.status_code == 422, resp.text


def test_medida_sem_valor_ignora_o_numero(client_gestor):
    assert _limite(client_gestor, medida="link_fora", valor=70)["valor"] is None


def test_so_a_ti_ve_os_alertas(client_aprendiz):
    for url in ("", "/historico", "/limites", "/destinatarios"):
        assert client_aprendiz.get(f"/api/alertas{url}").status_code == 403


def test_alteracoes_ficam_na_auditoria(client_gestor):
    from app.db.database_mysql import get_cursor

    criado = _limite(client_gestor)
    client_gestor.delete(f"/api/alertas/limites/{criado['id']}")
    client_gestor.put("/api/alertas/destinatarios", json={"emails": [EMAIL]})
    with get_cursor(commit=False) as cur:
        cur.execute("SELECT entidade, acao FROM audit_log WHERE entidade LIKE '%alerta%' ORDER BY id")
        linhas = cur.fetchall()
    assert [(x["entidade"], x["acao"]) for x in linhas] == [
        ("limite_alerta", "criar"), ("limite_alerta", "apagar"), ("destinatarios_alerta", "editar"),
    ]


# ---------- agendamento ----------

@pytest.fixture
def nunca_conferido(executar_sql):
    """`scheduler_execucoes` não é zerada entre os testes: a linha do job sai antes e depois."""
    apagar = "DELETE FROM scheduler_execucoes WHERE nome = 'avaliar_alertas'"
    executar_sql(apagar)
    yield
    executar_sql(apagar)


def test_diz_quando_conferiu_pela_ultima_vez(client_gestor, executar_sql, nunca_conferido):
    assert client_gestor.get("/api/alertas").json() == {"alertas": [], "conferido_em": None}
    executar_sql("INSERT INTO scheduler_execucoes (nome, ultima_execucao, ultimo_status) VALUES ('avaliar_alertas', '2026-12-20 13:00:00', 'ok')")
    # O agendador grava em UTC; a tela recebe com o fuso.
    assert client_gestor.get("/api/alertas").json()["conferido_em"] == "2026-12-20T13:00:00Z"


def test_job_roda_mesmo_sem_o_zabbix(monkeypatch):
    """Os sites são conferidos pelo próprio sistema."""
    from app import jobs
    from app.services import scheduler

    try:
        scheduler.limpar_jobs()
        jobs.registrar_jobs()
        assert "avaliar_alertas" in scheduler.jobs_registrados()
    finally:
        scheduler.limpar_jobs()


def test_da_para_desligar_so_alguns_jobs(monkeypatch):
    from app import jobs
    from app.services import scheduler

    monkeypatch.setattr(jobs._config.settings, "SCHEDULER_JOBS_DESLIGADOS", "visitar_sites, outro")
    try:
        scheduler.limpar_jobs()
        jobs.registrar_jobs()
        registrados = scheduler.jobs_registrados()
        assert "visitar_sites" not in registrados and "limpar_coletas" in registrados
    finally:
        scheduler.limpar_jobs()
