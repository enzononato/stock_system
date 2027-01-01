"""
Fonte de colaboradores pelas APIs do Tangerino (cadastro) e da Sólides (setor).

Devolve o mesmo `list[ColaboradorRH]` que a fonte Postgres (`colaboradores_source`):

- Tangerino (`Authorization: <token>`, sem "Bearer"): `/employee/find-all` sem parâmetro devolve
  só os ATIVOS e com `showFired=1` só os DEMITIDOS, então as duas listas são juntadas. Paginação
  base 1 (`page=1&size=1000`) e conferência contra `totalElements`: lista incompleta é erro, e
  um erro cancela tudo (quem chama não grava nada e ninguém é desligado por engano).
  Cargos vêm de `/job-role/find-all` e filiais de `/companies`.
- Sólides (`Authorization: Token token=<token>`): `GET /colaboradores` dá o departamento
  `"[CIDADE] - Setor"` de cada CPF. É opcional: se falhar, o setor fica `None` e o resto segue.
- O gestor NÃO vem da API (o Tangerino só devolve o último gestor cadastrado, que nem sempre é o
  atual) e o id do Tangerino não é matrícula; ambos ficam `None`. Não há campo de telefone.
- Quem aparece como ativo e demitido ao mesmo tempo (readmissão, troca de empresa) fica ATIVO.
  Entre registros do mesmo CPF e mesma situação vale a admissão mais recente e, no empate, o
  maior id do Tangerino (a escolha não muda de uma execução para outra).
- Registro da lista de demitidos sem `resignationDate` fica DESLIGADO com `demissao=None`
  (não cria CPF novo nem abre evento de desligamento, mas também não vira ativo).

O token nunca vai para log nem para mensagem de erro. As configurações são lidas a cada chamada.
"""
import logging
import re
import threading
import time
from datetime import date, datetime
from typing import Any

import httpx

from app.core import config as _config
from app.core.tempo import FUSO_BRASILIA
from app.services.colaboradores_source import (
    ColaboradoresIndisponivel,
    ColaboradorRH,
    _so_digitos,
    cpf_valido,
)

logger = logging.getLogger(__name__)

TIMEOUT = httpx.Timeout(30.0)
TENTATIVAS = 3
CACHE_SEGUNDOS = 15 * 60
TAMANHO_PAGINA = 1000
MAX_PAGINAS = 200  # trava de segurança contra `totalPages` absurdo

MSG_TANGERINO = "Base de colaboradores (Tangerino) indisponível no momento."

_cache: tuple[float, list[ColaboradorRH]] | None = None
# Uma leitura completa do Tangerino por vez (o token é dividido com o Painel DP): requisições
# simultâneas com o cache vencido fazem UMA leitura, e a sincronização espera a vez.
_cache_lock = threading.Lock()


class _Falha(Exception):
    """Falha ao falar com uma das APIs (sem dados sensíveis na mensagem)."""


def limpar_cache() -> None:
    global _cache
    _cache = None


# ────────────────────────────────────────────────────────────────────────────
# HTTP
# ────────────────────────────────────────────────────────────────────────────

def _get(
    http: httpx.Client, nome_api: str, url: str, caminho: str, headers: dict[str, str], params: dict[str, str] | None = None
) -> Any:
    """GET com até 3 tentativas (rede, 5xx, 429; espera 1 s e 2 s). Devolve o JSON ou levanta `_Falha`."""
    for tentativa in range(1, TENTATIVAS + 1):
        motivo: str
        try:
            resp = http.get(url, params=params, headers=headers)
        except httpx.HTTPError as e:
            # Só o tipo: o texto do erro pode conter a URL e os cabeçalhos.
            motivo = type(e).__name__
        else:
            if resp.status_code < 400:
                try:
                    return resp.json()
                except ValueError:
                    raise _Falha(f"{nome_api}: resposta inválida em {caminho}.") from None
            motivo = f"HTTP {resp.status_code}"
            if resp.status_code != 429 and resp.status_code < 500:
                logger.warning("%s respondeu %s em %s.", nome_api, resp.status_code, caminho)
                raise _Falha(f"{nome_api}: {motivo} em {caminho}.")
        logger.warning("%s: %s em %s (tentativa %d/%d).", nome_api, motivo, caminho, tentativa, TENTATIVAS)
        if tentativa < TENTATIVAS:
            time.sleep(tentativa)  # 1 s, 2 s
    raise _Falha(f"{nome_api}: sem resposta em {caminho} após {TENTATIVAS} tentativas.")


def _todas_as_paginas(http: httpx.Client, url: str, caminho: str, headers: dict[str, str], extra: dict[str, str]) -> list[dict]:
    """Todas as páginas (base 1) de um endpoint paginado do Tangerino. Tudo ou nada: página faltando é erro."""

    def pedir(numero: int) -> dict:
        dados = _get(http, "Tangerino", url, caminho, headers, {**extra, "size": str(TAMANHO_PAGINA), "page": str(numero)})
        if not isinstance(dados, dict) or not isinstance(dados.get("content"), list):
            raise _Falha(f"Tangerino: página {numero} sem 'content' em {caminho}.")
        return dados

    primeira = pedir(1)
    itens = list(primeira["content"])
    total_paginas = primeira.get("totalPages")
    total_paginas = total_paginas if isinstance(total_paginas, int) and total_paginas >= 1 else 1
    if total_paginas > MAX_PAGINAS:
        raise _Falha(f"Tangerino: páginas demais em {caminho}.")
    for numero in range(2, total_paginas + 1):
        itens.extend(pedir(numero)["content"])
    total = primeira.get("totalElements")
    if isinstance(total, int) and len(itens) != total:
        raise _Falha(f"Tangerino: {len(itens)} de {total} registros em {caminho}.")
    return [i for i in itens if isinstance(i, dict)]


# ────────────────────────────────────────────────────────────────────────────
# Normalização
# ────────────────────────────────────────────────────────────────────────────

def _texto(valor: object) -> str | None:
    if not isinstance(valor, str):
        return None
    return valor.strip() or None


def _cpf_normalizado(valor: object) -> str | None:
    """CPF só com dígitos e 11 posições, ou None se vazio/inválido."""
    digitos = _so_digitos(valor)
    if not digitos or len(digitos) > 11:
        return None
    digitos = digitos.zfill(11)
    return digitos if cpf_valido(digitos) else None


def _dia(ms: object) -> date | None:
    """Milissegundos desde 1970 -> dia em Brasília."""
    if isinstance(ms, bool) or not isinstance(ms, (int, float)):
        return None
    try:
        return datetime.fromtimestamp(ms / 1000, tz=FUSO_BRASILIA).date()
    except (OverflowError, OSError, ValueError):
        return None


def _setor(departamento: object) -> str | None:
    """`"[JUAZEIRO] - Entrega"` -> `"Entrega"` (espaços duplicados colapsados)."""
    if not isinstance(departamento, str):
        return None
    m = re.match(r"^\[([^\]]+)\]\s*-?\s*(.*)$", departamento)
    texto = m.group(2) if m else departamento
    return re.sub(r"\s+", " ", texto).strip() or None


def _nome_filial(c: dict) -> str:
    return _texto(c.get("fantasyName")) or _texto(c.get("descriptionName")) or _texto(c.get("socialReason")) or f"Filial {c.get('id')}"


# ────────────────────────────────────────────────────────────────────────────
# Leitura
# ────────────────────────────────────────────────────────────────────────────

def _setores_da_solides(http: httpx.Client, base: str, token: str) -> dict[str, str]:
    """CPF -> setor. Qualquer falha devolve vazio (a sincronização segue sem setor)."""
    if not token:
        return {}
    try:
        dados = _get(http, "Sólides", f"{base}/colaboradores", "/colaboradores", {"Authorization": f"Token token={token}"})
    except _Falha as e:
        logger.warning("Setores da Sólides indisponíveis; seguindo sem setor (%s).", e)
        return {}
    if not isinstance(dados, list):
        logger.warning("Setores da Sólides em formato inesperado; seguindo sem setor.")
        return {}
    setores: dict[str, str] = {}
    for item in dados:
        if not isinstance(item, dict):
            continue
        cpf = _cpf_normalizado(item.get("idNumber"))
        departamento = item.get("department")
        setor = _setor(departamento.get("name")) if isinstance(departamento, dict) else None
        if cpf and setor:
            setores[cpf] = setor
    return setores


_Candidato = tuple[ColaboradorRH, date | None, int]  # (registro, admissão, id do Tangerino)


def _escolher(atual: _Candidato | None, novo: _Candidato) -> _Candidato:
    """Entre dois registros do mesmo CPF: ativo vence; no empate, admissão mais recente; e,
    com a mesma admissão, o maior id do Tangerino (a escolha fica estável entre execuções)."""
    if atual is None:
        return novo

    def chave(par: _Candidato):
        return (par[0].situacao == "ativo", par[1] or date.min, par[2])

    return novo if chave(novo) > chave(atual) else atual


def _id_tangerino(valor: object) -> int:
    """Id numérico do Tangerino para o desempate (-1 se ausente ou não numérico)."""
    if isinstance(valor, bool):
        return -1
    if isinstance(valor, int):
        return valor
    if isinstance(valor, str) and valor.strip().isdigit():
        return int(valor.strip())
    return -1


def ler_todos(*, transport: httpx.BaseTransport | None = None, hoje: date | None = None) -> list[ColaboradorRH]:
    """Todos os colaboradores (ativos e demitidos) do Tangerino, com setor da Sólides.

    Levanta `ColaboradoresIndisponivel` se o Tangerino falhar (token ausente/recusado, rede, página
    faltando): nada de resultado parcial.
    """
    cfg = _config.settings
    token = (cfg.TANGERINO_TOKEN or "").strip()
    if not token:
        raise ColaboradoresIndisponivel(MSG_TANGERINO)
    hoje = hoje or datetime.now(FUSO_BRASILIA).date()
    base = (cfg.TANGERINO_EMPLOYER_BASE or "").rstrip("/")
    cabecalho = {"Authorization": token, "Accept": "application/json"}

    with httpx.Client(transport=transport, timeout=TIMEOUT) as http:
        try:
            filiais = _get(http, "Tangerino", f"{base}/companies", "/companies", cabecalho)
            if isinstance(filiais, dict):
                filiais = filiais.get("content")
            if not isinstance(filiais, list):
                raise _Falha("Tangerino: resposta de /companies sem lista.")
            cargos = _todas_as_paginas(http, f"{base}/job-role/find-all", "/job-role/find-all", cabecalho, {})
            ativos = _todas_as_paginas(http, f"{base}/employee/find-all", "/employee/find-all", cabecalho, {})
            demitidos = _todas_as_paginas(
                http, f"{base}/employee/find-all", "/employee/find-all", cabecalho, {"showFired": "1"}
            )
        except _Falha as e:
            logger.error("Falha ao ler colaboradores do Tangerino: %s", e)
            raise ColaboradoresIndisponivel(MSG_TANGERINO) from None
        setores = _setores_da_solides(http, (cfg.SOLIDES_BASE or "").rstrip("/"), (cfg.SOLIDES_TOKEN or "").strip())

    nome_filial = {c.get("id"): _nome_filial(c) for c in filiais if isinstance(c, dict)}
    nome_cargo = {c.get("id"): _texto(c.get("description")) for c in cargos}

    escolhidos: dict[str, _Candidato] = {}
    ignorados = 0
    for da_lista_de_demitidos, bruto in [*((False, b) for b in ativos), *((True, b) for b in demitidos)]:
        cpf = _cpf_normalizado(bruto.get("cpf"))
        nome = _texto(bruto.get("name"))
        if cpf is None or nome is None:
            ignorados += 1
            continue
        demissao = _dia(bruto.get("resignationDate"))
        if demissao is not None:
            situacao = "desligado" if demissao <= hoje else "ativo"
        else:
            # Veio de `showFired=1` sem data: é demitido mesmo assim (nunca "ativo" para sempre).
            situacao = "desligado" if da_lista_de_demitidos else "ativo"
        cargo = bruto.get("jobRoleDTO")
        filial = bruto.get("company")
        admissao = _dia(bruto.get("admissionDate"))
        colaborador = ColaboradorRH(
            cpf=cpf,
            nome=nome,
            cargo=nome_cargo.get(cargo.get("id")) if isinstance(cargo, dict) else None,
            setor=setores.get(cpf),
            unidade=nome_filial.get(filial.get("id")) if isinstance(filial, dict) else None,
            matricula=None,
            email=_texto(bruto.get("email")),
            telefone=None,
            situacao=situacao,
            gestor_nome=None,
            demissao=demissao,
            admissao=admissao,
        )
        escolhidos[cpf] = _escolher(
            escolhidos.get(cpf), (colaborador, admissao, _id_tangerino(bruto.get("id")))
        )
    if ignorados:
        # Só a contagem, nunca dados pessoais.
        logger.info("Tangerino: %d registro(s) ignorado(s) por CPF inválido/ausente ou nome vazio.", ignorados)
    return [par[0] for par in escolhidos.values()]


def ler_todos_e_guardar() -> list[ColaboradorRH]:
    """`ler_todos` com a trava do cache, guardando o resultado no cache da consulta por CPF
    (usada pela sincronização: não corre junto com uma recarga do cache)."""
    global _cache
    with _cache_lock:
        lidos = ler_todos()
        _cache = (time.monotonic(), lidos)
        return lidos


def buscar_por_cpf(cpf: str) -> ColaboradorRH | None:
    """Um colaborador pelo CPF (com ou sem máscara), usando `ler_todos` com cache de 15 min."""
    global _cache
    digitos = _cpf_normalizado(cpf)
    cache = _cache
    if cache is None or time.monotonic() - cache[0] > CACHE_SEGUNDOS:
        if not (_config.settings.TANGERINO_TOKEN or "").strip():
            raise ColaboradoresIndisponivel(MSG_TANGERINO)
        if digitos is None:
            return None  # CPF inválido não existe na base: não gasta uma leitura completa
        with _cache_lock:
            cache = _cache  # outra requisição pode ter recarregado enquanto esta esperava
            if cache is None or time.monotonic() - cache[0] > CACHE_SEGUNDOS:
                cache = (time.monotonic(), ler_todos())
                _cache = cache
    if digitos is None:
        return None
    return next((c for c in cache[1] if c.cpf == digitos), None)
