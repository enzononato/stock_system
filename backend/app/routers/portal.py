"""Portal do colaborador (`/ajuda`): abrir e acompanhar os próprios chamados, sem conta no sistema.

Rotas públicas, desligadas por padrão (`CHAMADOS_PORTAL_ENABLED`). A pessoa prova quem é com um
código enviado ao e-mail da ficha e recebe um cookie que só vale aqui.
"""
from typing import Optional

from fastapi import APIRouter, BackgroundTasks, Cookie, Depends, HTTPException, Request, Response
from fastapi.routing import APIRoute

from app.core import config
from app.db.chamado_db import ChamadoDBManager
from app.dependencies import get_acesso_db, get_client_ip, limiter
from app.schemas.portal import (
    ChamadoPortal, ChamadoPortalResumo, Entrada, NovoChamadoPortal, PedidoCodigo, PessoaPortal, RespostaPortal,
)
from app.services import portal
from app.services.audit import AuditContext

COOKIE = "portal_chamados"
CAMINHO = "/api/portal"
MAX_CORPO_BYTES = 64 * 1024
MAX_ABERTOS = 10
MSG_CODIGO_ENVIADO = "Se este e-mail estiver na sua ficha, o código chega em instantes. Não chegou? Fale com a TI."
MSG_CODIGO_INVALIDO = "Código inválido ou vencido. Confira ou peça outro."
MSG_ENTRE = "Entre de novo para continuar."
MSG_NAO_ENCONTRADO = "Chamado não encontrado."


class RotaPublica(APIRoute):
    """Recusa o corpo grande antes de ler."""

    def get_route_handler(self):
        original = super().get_route_handler()

        async def conferir(request: Request) -> Response:
            tamanho = request.headers.get("content-length", "0")
            if "transfer-encoding" in request.headers or not tamanho.isdigit() or int(tamanho) > MAX_CORPO_BYTES:
                raise HTTPException(413, "O texto enviado é grande demais.")
            return await original(request)

        return conferir


def portal_ligado() -> None:
    if not config.settings.CHAMADOS_PORTAL_ENABLED:
        raise HTTPException(404, "O atendimento por aqui ainda não está ligado. Fale com a TI.")


router = APIRouter(prefix=CAMINHO, tags=["portal"], route_class=RotaPublica, dependencies=[Depends(portal_ligado)])


def _limite() -> str:
    return config.settings.PORTAL_RATE_LIMIT


def pessoa_atual(portal_chamados: Optional[str] = Cookie(None)) -> dict:
    pessoa = portal.pessoa_do_passe(portal_chamados) if portal_chamados else None
    if pessoa is None:
        raise HTTPException(401, MSG_ENTRE)
    return pessoa


def contexto(request: Request, pessoa: dict = Depends(pessoa_atual)) -> AuditContext:
    return AuditContext(usuario_id=None, username=pessoa["nome"][:100], papel="Colaborador", ip=get_client_ip(request))


def _ficha(pessoa: dict) -> dict:
    equipamentos = [
        {"id": e["id"], "descricao": " ".join(filter(None, (e["tipo"], e["brand"], e["model"])))}
        for e in get_acesso_db().equipamentos_com_colaborador(pessoa["id"])
    ]
    return {**pessoa, "equipamentos": equipamentos}


def _obter(pessoa: dict, chamado_id: int) -> dict:
    """Só o que a própria pessoa abriu aqui: o que a TI registrou por ela tem anotação interna."""
    chamado = ChamadoDBManager().obter(chamado_id)
    if chamado is None or chamado["origem"] != "portal" or chamado["colaborador_id"] != pessoa["id"]:
        raise HTTPException(404, MSG_NAO_ENCONTRADO)
    return chamado


def _para_a_pessoa(chamado: dict) -> dict:
    """Da nota interna só aparece a mudança de situação."""
    passos = [
        {**a, "texto": None if a["interno"] else a["texto"], "meu": a["pelo_colaborador"]} for a in chamado["andamentos"]
    ]
    return {**chamado, "passos": [p for p in passos if p["texto"] or p["para_status"]]}


@router.post("/codigo", status_code=202)
@limiter.limit(_limite)
def pedir_codigo(request: Request, body: PedidoCodigo, tarefas: BackgroundTasks):
    tarefas.add_task(portal.enviar_codigo, body.email)
    return {"detail": MSG_CODIGO_ENVIADO}


@router.post("/entrar", response_model=PessoaPortal)
@limiter.limit(_limite)
def entrar(request: Request, response: Response, body: Entrada):
    pessoa = portal.entrar(body.email, body.codigo)
    if pessoa is None:
        raise HTTPException(400, MSG_CODIGO_INVALIDO)
    # Sem prazo no cookie: fechar o navegador encerra, o que importa no computador dividido.
    response.set_cookie(
        COOKIE, portal.passe(pessoa), path=CAMINHO, httponly=True, samesite="strict",
        secure=config.settings.cookie_secure_effective,
    )
    return _ficha(pessoa)


@router.post("/sair", status_code=204)
def sair(response: Response) -> None:
    response.delete_cookie(COOKIE, path=CAMINHO)


@router.get("/eu", response_model=PessoaPortal)
def quem_sou(pessoa: dict = Depends(pessoa_atual)):
    return _ficha(pessoa)


@router.get("/chamados", response_model=list[ChamadoPortalResumo])
def meus_chamados(pessoa: dict = Depends(pessoa_atual)):
    return ChamadoDBManager().listar(situacao="todos", colaborador_id=pessoa["id"], origem="portal", limit=50)[0]


@router.get("/chamados/{chamado_id}", response_model=ChamadoPortal)
def ver_chamado(chamado_id: int, pessoa: dict = Depends(pessoa_atual)):
    return _para_a_pessoa(_obter(pessoa, chamado_id))


@router.post("/chamados", response_model=ChamadoPortal, status_code=201)
@limiter.limit(_limite)
def abrir_chamado(
    request: Request,
    body: NovoChamadoPortal,
    tarefas: BackgroundTasks,
    pessoa: dict = Depends(pessoa_atual),
    ctx: AuditContext = Depends(contexto),
):
    db = ChamadoDBManager()
    if body.item_id is not None and body.item_id not in {e["id"] for e in _ficha(pessoa)["equipamentos"]}:
        raise HTTPException(422, "Escolha um equipamento que esteja com você.")
    if db.listar(situacao="abertos", colaborador_id=pessoa["id"], origem="portal", limit=1)[1] >= MAX_ABERTOS:
        raise HTTPException(409, f"Você já tem {MAX_ABERTOS} chamados em aberto. Responda em um deles.")
    dados = body.model_dump(exclude={"parado"})
    chamado_id = db.criar(ctx, {
        **dados, "prioridade": "alta" if body.parado else "normal", "colaborador_id": pessoa["id"], "origem": "portal",
    })
    tarefas.add_task(portal.avisar_ti, chamado_id, body.descricao or body.titulo, novo=True)
    return _para_a_pessoa(_obter(pessoa, chamado_id))


@router.post("/chamados/{chamado_id}/respostas", response_model=ChamadoPortal)
@limiter.limit(_limite)
def responder(
    request: Request,
    chamado_id: int,
    body: RespostaPortal,
    tarefas: BackgroundTasks,
    pessoa: dict = Depends(pessoa_atual),
    ctx: AuditContext = Depends(contexto),
):
    try:
        portal.responder(ctx, _obter(pessoa, chamado_id), body.texto, body.reabrir)
    except portal.ChamadoEncerrado:
        raise HTTPException(409, "Este chamado já foi encerrado. Se precisar, abra outro.")
    tarefas.add_task(portal.avisar_ti, chamado_id, body.texto, novo=False)
    return _para_a_pessoa(_obter(pessoa, chamado_id))
