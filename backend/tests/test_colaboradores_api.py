"""Fonte de colaboradores pelas APIs do Tangerino e da Sólides (sem rede: httpx.MockTransport)."""
from datetime import date, datetime

import httpx
import pytest

from app.core import config as _config
from app.core.tempo import FUSO_BRASILIA
from app.services import colaboradores_api as api
from app.services.colaboradores_source import ColaboradoresIndisponivel, cpf_valido

pytestmark = pytest.mark.unit

TOKEN_T = "tok-secreto"
TOKEN_S = "sol-secreto"
HOJE = date(2026, 12, 21)


def _cpf(base: int) -> str:
    """CPF válido de 11 dígitos a partir de um número de 9 dígitos."""
    digitos = [int(d) for d in f"{base:09d}"]
    for tamanho in (9, 10):
        soma = sum(d * p for d, p in zip(digitos, range(tamanho + 1, 1, -1)))
        digitos.append((soma * 10 % 11) % 10)
    cpf = "".join(map(str, digitos))
    assert cpf_valido(cpf)
    return cpf


CPF_A, CPF_B, CPF_C, CPF_D = _cpf(123456789), _cpf(987654321), _cpf(111222333), _cpf(444555666)


def ms(dia: date) -> int:
    return int(datetime(dia.year, dia.month, dia.day, 12, 0, tzinfo=FUSO_BRASILIA).timestamp() * 1000)


def func(id_, nome, cpf, *, admissao=date(2024, 1, 10), demissao=None, cargo_id=1, filial_id=10, email=None):
    return {
        "id": id_,
        "name": nome,
        "cpf": cpf,
        "email": email,
        "admissionDate": ms(admissao) if admissao else None,
        "resignationDate": ms(demissao) if demissao else None,
        "jobRoleDTO": {"id": cargo_id},
        "company": {"id": filial_id},
    }


def pagina(content, total_pages=1, total_elements=None):
    return {
        "content": content,
        "totalPages": total_pages,
        "totalElements": len(content) if total_elements is None else total_elements,
    }


class FakeApis:
    """Roteia as chamadas simuladas e guarda cada requisição feita."""

    def __init__(self):
        self.ativos: list[dict] = [pagina([])]  # uma entrada por página (page=1 -> índice 0)
        self.demitidos: list[dict] = [pagina([])]
        self.cargos = pagina([{"id": 1, "description": "Analista de TI"}, {"id": 2, "description": "Motorista"}])
        self.filiais = [{"id": 10, "fantasyName": "Revalle Juazeiro"}, {"id": 11, "descriptionName": "Revalle Bonfim"}]
        self.solides: list[dict] | int = []
        self.respostas_employee: list[httpx.Response] | None = None  # sobrepõe ativos (sequência de respostas)
        self.requisicoes: list[httpx.Request] = []

    def __call__(self, req: httpx.Request) -> httpx.Response:
        self.requisicoes.append(req)
        host, caminho = req.url.host, req.url.path
        if host == "app.solides.com":
            if isinstance(self.solides, int):
                return httpx.Response(self.solides, json={"erro": "x"})
            return httpx.Response(200, json=self.solides)
        if req.headers.get("Authorization") != TOKEN_T:
            return httpx.Response(401, json={"message": "token inválido"})
        if caminho == "/employee/find-all":
            if self.respostas_employee is not None and "showFired" not in req.url.params:
                return self.respostas_employee.pop(0)
            fonte = self.demitidos if req.url.params.get("showFired") == "1" else self.ativos
            indice = int(req.url.params.get("page", "1")) - 1
            return httpx.Response(200, json=fonte[indice])
        if caminho == "/job-role/find-all":
            return httpx.Response(200, json=self.cargos)
        if caminho == "/companies":
            return httpx.Response(200, json=self.filiais)
        return httpx.Response(404)

    def chamadas(self, caminho: str) -> list[httpx.Request]:
        return [r for r in self.requisicoes if r.url.path == caminho]


@pytest.fixture
def apis(monkeypatch):
    monkeypatch.setattr(_config.settings, "TANGERINO_TOKEN", TOKEN_T)
    monkeypatch.setattr(_config.settings, "SOLIDES_TOKEN", TOKEN_S)
    monkeypatch.setattr(_config.settings, "TANGERINO_EMPLOYER_BASE", "https://employer.tangerino.com.br")
    monkeypatch.setattr(_config.settings, "SOLIDES_BASE", "https://app.solides.com/pt-BR/api/v1")
    monkeypatch.setattr(api.time, "sleep", lambda s: None)
    api.limpar_cache()
    return FakeApis()


def ler(apis: FakeApis, **kw):
    return api.ler_todos(transport=httpx.MockTransport(apis), hoje=kw.pop("hoje", HOJE), **kw)


def por_cpf(lista):
    return {c.cpf: c for c in lista}


def test_pagina_desde_1_e_junta_ativos_e_demitidos(apis):
    apis.ativos = [
        pagina([func(1, "Ana", CPF_A)], total_pages=2, total_elements=2),
        pagina([func(2, "Bia", CPF_B)], total_pages=2, total_elements=2),
    ]
    apis.demitidos = [pagina([func(3, "Caio", CPF_C, demissao=date(2026, 12, 1))])]

    resultado = ler(apis)

    assert {c.nome for c in resultado} == {"Ana", "Bia", "Caio"}
    primeira = apis.chamadas("/employee/find-all")[0]
    assert primeira.url.params["page"] == "1" and primeira.url.params["size"] == "1000"
    assert "showFired" not in primeira.url.params
    paginas_ativos = [r.url.params["page"] for r in apis.chamadas("/employee/find-all") if "showFired" not in r.url.params]
    assert paginas_ativos == ["1", "2"]
    demitidos = [r for r in apis.chamadas("/employee/find-all") if r.url.params.get("showFired") == "1"]
    assert len(demitidos) == 1 and demitidos[0].url.params["page"] == "1"
    assert por_cpf(resultado)[CPF_C].situacao == "desligado"


def test_pagina_faltando_cancela(apis):
    apis.ativos = [pagina([func(1, "Ana", CPF_A)], total_pages=1, total_elements=3)]
    with pytest.raises(ColaboradoresIndisponivel):
        ler(apis)


def test_pagina_de_demitidos_faltando_cancela(apis):
    apis.ativos = [pagina([func(1, "Ana", CPF_A)])]
    apis.demitidos = [pagina([func(3, "Caio", CPF_C, demissao=date(2026, 12, 1))], total_elements=2)]
    with pytest.raises(ColaboradoresIndisponivel):
        ler(apis)


def test_resposta_sem_content_cancela(apis):
    apis.ativos = [{"erro": "formato novo"}]
    with pytest.raises(ColaboradoresIndisponivel):
        ler(apis)


def test_token_invalido_cancela_sem_vazar_token(apis, monkeypatch):
    monkeypatch.setattr(_config.settings, "TANGERINO_TOKEN", "tok-errado-secreto")
    with pytest.raises(ColaboradoresIndisponivel) as e:
        ler(apis)
    assert "tok-errado-secreto" not in str(e.value)
    assert TOKEN_T not in str(e.value)
    assert not any(r.url.host == "app.solides.com" for r in apis.requisicoes)  # nada além do 401: não insiste


def test_token_do_tangerino_vazio_cancela(apis, monkeypatch):
    monkeypatch.setattr(_config.settings, "TANGERINO_TOKEN", "")
    with pytest.raises(ColaboradoresIndisponivel):
        ler(apis)
    assert apis.requisicoes == []


def test_erro_de_rede_esgota_tentativas_sem_vazar_token(apis):
    def cai(req: httpx.Request) -> httpx.Response:
        raise httpx.ConnectError(f"falhou {req.url} {req.headers['Authorization']}")

    with pytest.raises(ColaboradoresIndisponivel) as e:
        api.ler_todos(transport=httpx.MockTransport(cai), hoje=HOJE)
    assert TOKEN_T not in str(e.value)


def test_429_e_5xx_tentam_de_novo(apis, monkeypatch):
    esperas: list[float] = []
    monkeypatch.setattr(api.time, "sleep", esperas.append)
    apis.ativos = [pagina([func(1, "Ana", CPF_A)])]
    apis.respostas_employee = [
        httpx.Response(429),
        httpx.Response(503),
        httpx.Response(200, json=apis.ativos[0]),
    ]

    resultado = ler(apis)

    assert [c.nome for c in resultado] == ["Ana"]
    chamadas_ativos = [r for r in apis.chamadas("/employee/find-all") if "showFired" not in r.url.params]
    assert len(chamadas_ativos) == 3
    assert esperas == [1, 2]


def test_tres_falhas_seguidas_cancelam(apis):
    apis.respostas_employee = [httpx.Response(500), httpx.Response(502), httpx.Response(503)]
    with pytest.raises(ColaboradoresIndisponivel):
        ler(apis)
    assert len([r for r in apis.chamadas("/employee/find-all") if "showFired" not in r.url.params]) == 3


def test_cpf_repetido_ativo_vence(apis):
    apis.ativos = [pagina([func(1, "Ana ativa", CPF_A, admissao=date(2024, 3, 1))])]
    apis.demitidos = [pagina([func(9, "Ana antiga", CPF_A, admissao=date(2025, 6, 1), demissao=date(2025, 12, 1))])]

    resultado = ler(apis)

    assert len(resultado) == 1
    assert resultado[0].situacao == "ativo"
    assert resultado[0].nome == "Ana ativa"


def test_cpf_repetido_dois_demitidos_vale_admissao_mais_recente(apis):
    apis.demitidos = [
        pagina(
            [
                func(8, "Velho", CPF_A, admissao=date(2020, 1, 1), demissao=date(2021, 1, 1)),
                func(9, "Recente", CPF_A, admissao=date(2023, 1, 1), demissao=date(2024, 1, 1)),
                func(7, "Meio", CPF_A, admissao=date(2022, 1, 1), demissao=date(2022, 12, 1)),
            ]
        )
    ]

    resultado = ler(apis)

    assert len(resultado) == 1
    assert resultado[0].nome == "Recente"
    assert resultado[0].demissao == date(2024, 1, 1)
    assert resultado[0].situacao == "desligado"


def test_demitido_sem_data_na_lista_de_demitidos_fica_desligado(apis):
    apis.demitidos = [pagina([func(1, "Ana", CPF_A, demissao=None)])]

    (ana,) = ler(apis)

    assert ana.situacao == "desligado"
    assert ana.demissao is None


def test_sem_data_na_lista_de_ativos_continua_ativo(apis):
    apis.ativos = [pagina([func(1, "Ana", CPF_A, demissao=None)])]
    assert ler(apis)[0].situacao == "ativo"


def test_ativo_vence_demitido_sem_data_do_mesmo_cpf(apis):
    apis.ativos = [pagina([func(1, "Ana ativa", CPF_A, admissao=date(2024, 3, 1))])]
    apis.demitidos = [pagina([func(9, "Ana antiga", CPF_A, admissao=date(2025, 6, 1), demissao=None)])]

    (ana,) = ler(apis)

    assert (ana.nome, ana.situacao) == ("Ana ativa", "ativo")


def test_mesma_admissao_vale_o_maior_id_em_qualquer_ordem(apis):
    registros = [
        func(5, "Id menor", CPF_A, admissao=date(2022, 1, 1), demissao=date(2023, 1, 1)),
        func(12, "Id maior", CPF_A, admissao=date(2022, 1, 1), demissao=date(2023, 6, 1)),
    ]
    for ordem in (registros, list(reversed(registros))):
        apis.demitidos = [pagina(ordem)]
        (escolhido,) = ler(apis)
        assert escolhido.nome == "Id maior"
        assert escolhido.demissao == date(2023, 6, 1)


def test_demissao_futura_continua_ativo(apis):
    apis.ativos = [pagina([func(1, "Ana", CPF_A, demissao=date(2026, 12, 22))])]
    resultado = ler(apis)
    assert resultado[0].situacao == "ativo"


def test_demissao_hoje_desliga(apis):
    apis.demitidos = [pagina([func(1, "Ana", CPF_A, demissao=HOJE)])]
    resultado = ler(apis)
    assert resultado[0].situacao == "desligado"
    assert resultado[0].demissao == HOJE


def test_data_em_ms_vira_dia_de_brasilia(apis):
    # 22h de Brasília de 20/12 já é 21/12 em UTC: vale o dia de Brasília.
    tarde = int(datetime(2026, 12, 20, 22, 30, tzinfo=FUSO_BRASILIA).timestamp() * 1000)
    registro = func(1, "Ana", CPF_A)
    registro["resignationDate"] = tarde
    apis.demitidos = [pagina([registro])]
    assert ler(apis)[0].demissao == date(2026, 12, 20)


def test_admissao_vai_junto(apis):
    apis.ativos = [pagina([func(1, "Ana", CPF_A, admissao=date(2020, 3, 2))])]
    assert ler(apis)[0].admissao == date(2020, 3, 2)


def test_cargo_filial_e_setor_por_id_e_cpf(apis):
    apis.ativos = [
        pagina(
            [
                func(1, "Ana", CPF_A, cargo_id=1, filial_id=10, email="ana@revalle.com.br"),
                func(2, "Bia", CPF_B, cargo_id=2, filial_id=11),
                func(3, "Caio", CPF_C, cargo_id=99, filial_id=99),
            ]
        )
    ]
    apis.solides = [
        {"id": 1, "name": "Ana", "idNumber": CPF_A, "department": {"id": 5, "name": "[JUAZEIRO] - Entrega"}},
        {"id": 2, "name": "Bia", "idNumber": f"{CPF_B[:3]}.{CPF_B[3:6]}.{CPF_B[6:9]}-{CPF_B[9:]}",
         "department": {"id": 6, "name": "[BONFIM] -  Jovem   Aprendiz"}},
    ]

    ana, bia, caio = (por_cpf(ler(apis))[c] for c in (CPF_A, CPF_B, CPF_C))

    assert (ana.cargo, ana.unidade, ana.setor) == ("Analista de TI", "Revalle Juazeiro", "Entrega")
    assert ana.email == "ana@revalle.com.br"
    assert (bia.cargo, bia.unidade, bia.setor) == ("Motorista", "Revalle Bonfim", "Jovem Aprendiz")
    assert (caio.cargo, caio.unidade, caio.setor) == (None, None, None)
    assert all(c.telefone is None for c in (ana, bia, caio))
    solides = [r for r in apis.requisicoes if r.url.host == "app.solides.com"]
    assert solides[0].headers["Authorization"] == f"Token token={TOKEN_S}"


def test_nome_da_filial_cai_para_razao_social(apis):
    apis.filiais = {"content": [{"id": 10, "socialReason": "Revalle Distribuidora LTDA"}]}
    apis.ativos = [pagina([func(1, "Ana", CPF_A, filial_id=10)])]
    assert ler(apis)[0].unidade == "Revalle Distribuidora LTDA"


def test_solides_fora_mantem_sincronizacao_sem_setor(apis):
    apis.ativos = [pagina([func(1, "Ana", CPF_A)])]
    apis.solides = 500

    resultado = ler(apis)

    assert [c.nome for c in resultado] == ["Ana"]
    assert resultado[0].setor is None


def test_solides_sem_o_cpf_deixa_setor_vazio(apis):
    apis.ativos = [pagina([func(1, "Ana", CPF_A)])]
    apis.solides = [{"id": 1, "idNumber": CPF_B, "department": {"id": 5, "name": "[JUAZEIRO] - Entrega"}}]
    assert ler(apis)[0].setor is None


def test_solides_sem_token_nao_chama_a_solides(apis, monkeypatch):
    monkeypatch.setattr(_config.settings, "SOLIDES_TOKEN", "")
    apis.ativos = [pagina([func(1, "Ana", CPF_A)])]
    resultado = ler(apis)
    assert resultado[0].setor is None
    assert not any(r.url.host == "app.solides.com" for r in apis.requisicoes)


def test_gestor_e_matricula_ficam_vazios(apis):
    apis.ativos = [pagina([{**func(1, "Ana", CPF_A), "lastManager": {"id": 77}, "registration": "123"}])]

    resultado = ler(apis)

    assert resultado[0].gestor_nome is None
    assert resultado[0].matricula is None
    assert not any("manager" in r.url.path for r in apis.requisicoes)


def test_cpf_invalido_ou_ausente_fica_de_fora(apis):
    apis.ativos = [
        pagina(
            [
                func(1, "Valida", CPF_A),
                func(2, "Sem cpf", None),
                func(3, "Cpf vazio", ""),
                func(4, "Todos iguais", "11111111111"),
                func(5, "Digito errado", CPF_B[:-1] + str((int(CPF_B[-1]) + 1) % 10)),
                func(6, "Longo", "123456789012345"),
                func(7, "Mascarada", f"{CPF_C[:3]}.{CPF_C[3:6]}.{CPF_C[6:9]}-{CPF_C[9:]}"),
            ]
        )
    ]
    resultado = ler(apis)
    assert {c.nome for c in resultado} == {"Valida", "Mascarada"}
    assert por_cpf(resultado)[CPF_C].cpf == CPF_C


def test_nome_vazio_fica_de_fora(apis):
    apis.ativos = [pagina([func(1, "  ", CPF_A), func(2, "Bia", CPF_B)])]
    assert [c.nome for c in ler(apis)] == ["Bia"]


def test_falha_nos_cargos_ou_filiais_cancela(apis):
    apis.cargos = {"erro": "sem content"}
    with pytest.raises(ColaboradoresIndisponivel):
        ler(apis)


def test_usa_base_configurada(apis, monkeypatch):
    monkeypatch.setattr(_config.settings, "TANGERINO_EMPLOYER_BASE", "https://tangerino.exemplo.test/")
    seen: list[str] = []

    def roteia(req: httpx.Request) -> httpx.Response:
        seen.append(str(req.url))
        return httpx.Response(200, json=pagina([]) if "find-all" in req.url.path else [])

    api.ler_todos(transport=httpx.MockTransport(roteia), hoje=HOJE)
    assert seen and all(u.startswith(("https://tangerino.exemplo.test/", "https://app.solides.com/pt-BR/api/v1/")) for u in seen)


def test_buscar_por_cpf_usa_cache_de_15_min(apis, monkeypatch):
    apis.ativos = [pagina([func(1, "Ana", CPF_A)])]
    transporte = httpx.MockTransport(apis)
    original = httpx.Client
    monkeypatch.setattr(api.httpx, "Client", lambda **kw: original(**{**kw, "transport": transporte}))
    relogio = [1000.0]
    monkeypatch.setattr(api.time, "monotonic", lambda: relogio[0])

    achado = api.buscar_por_cpf(f"{CPF_A[:3]}.{CPF_A[3:6]}.{CPF_A[6:9]}-{CPF_A[9:]}")
    assert achado is not None and achado.nome == "Ana"
    chamadas_1 = len(apis.requisicoes)
    assert api.buscar_por_cpf(CPF_A) is not None
    assert api.buscar_por_cpf(CPF_B) is None
    assert len(apis.requisicoes) == chamadas_1  # tudo do cache

    relogio[0] += 15 * 60 + 1
    assert api.buscar_por_cpf(CPF_A) is not None
    assert len(apis.requisicoes) > chamadas_1  # cache vencido: leu de novo


def test_buscar_por_cpf_invalido_devolve_none_sem_chamar_api(apis):
    assert api.buscar_por_cpf("abc") is None
    assert apis.requisicoes == []
