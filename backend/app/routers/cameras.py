"""Câmeras da empresa ao vivo (Gestor e Técnico).

- GET  /api/cameras        lista das câmeras publicada pela ponte (go2rtc no computador do CPD)
- POST /api/cameras/passe  passe de 60 s para abrir o vídeo
- WS   /api/cameras/ws     vídeo de uma câmera: repassa o WebSocket do go2rtc ao navegador

O navegador nunca fala com o go2rtc nem conhece a senha da ponte: o backend
repassa as mensagens nos dois sentidos, sem olhar o conteúdo.
"""
import asyncio
import logging

from fastapi import APIRouter, Depends, HTTPException, WebSocket, status
from fastapi.concurrency import run_in_threadpool
from fastapi.security import HTTPAuthorizationCredentials
from starlette.websockets import WebSocketDisconnect, WebSocketState
from websockets.asyncio.client import connect
from websockets.exceptions import WebSocketException

from app.core.security import PASSE_CAMERAS_SEGUNDOS, create_passe_cameras, decode_token
from app.dependencies import CurrentUser, bearer_scheme, gestor_or_tecnico
from app.services import cameras
from app.services.sessao import validar_sessao_ativa

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/api/cameras", tags=["Câmeras"])

PAPEIS_COM_ACESSO = ("Gestor", "Técnico")
MSG_NAO_CONFIGURADA = "As câmeras ainda não foram configuradas neste servidor."
MSG_INDISPONIVEL = (
    "Não foi possível falar com o computador das câmeras. "
    "Confira se ele está ligado e conectado e tente de novo."
)

# Códigos de fechamento do WebSocket (faixa 4000–4999 é livre para a aplicação).
FECHA_PASSE_INVALIDO = 4401
FECHA_CAMERA_INVALIDA = 4400
FECHA_PONTE_INDISPONIVEL = 4503


@router.get("")
def listar_cameras(_: CurrentUser = Depends(gestor_or_tecnico)):
    try:
        return {"cameras": cameras.listar_cameras()}
    except cameras.PonteNaoConfigurada:
        raise HTTPException(status.HTTP_503_SERVICE_UNAVAILABLE, MSG_NAO_CONFIGURADA)
    except cameras.PonteIndisponivel:
        logger.warning("Ponte das câmeras não respondeu à lista")
        raise HTTPException(status.HTTP_503_SERVICE_UNAVAILABLE, MSG_INDISPONIVEL)


@router.post("/passe")
def criar_passe(
    _: CurrentUser = Depends(gestor_or_tecnico),
    credenciais: HTTPAuthorizationCredentials = Depends(bearer_scheme),
):
    # O access token já foi validado por gestor_or_tecnico; o passe herda os mesmos
    # dados de sessão (inclusive `sv`), para encerrar a sessão também derrubar o passe.
    dados = decode_token(credenciais.credentials, expected_type="access")
    claims = {k: dados[k] for k in ("sub", "username", "role", "sv") if k in dados}
    return {"passe": create_passe_cameras(claims), "validade_segundos": PASSE_CAMERAS_SEGUNDOS}


async def _passe_valido(passe: str) -> bool:
    if not passe:
        return False
    try:
        dados = decode_token(passe, expected_type="passe_cameras")
        if dados.get("role") not in PAPEIS_COM_ACESSO:
            return False
        await run_in_threadpool(validar_sessao_ativa, dados)
        return True
    except HTTPException:
        return False


async def _fechar(websocket: WebSocket, codigo: int) -> None:
    if (
        websocket.application_state == WebSocketState.CONNECTED
        and websocket.client_state == WebSocketState.CONNECTED
    ):
        try:
            await websocket.close(code=codigo)
        except (RuntimeError, OSError):
            pass  # o navegador saiu no mesmo instante


@router.websocket("/ws")
async def video(websocket: WebSocket, src: str = "", passe: str = ""):
    # Aceita antes de recusar: assim o navegador recebe o código e sabe o motivo.
    await websocket.accept()
    if not await _passe_valido(passe):
        await _fechar(websocket, FECHA_PASSE_INVALIDO)
        return
    if not cameras.ID_VIDEO.match(src):
        await _fechar(websocket, FECHA_CAMERA_INVALIDA)
        return
    if not cameras.configurada():
        await _fechar(websocket, FECHA_PONTE_INDISPONIVEL)
        return

    try:
        async with connect(
            cameras.url_video(src),
            additional_headers={"Authorization": cameras.cabecalho_autorizacao()},
            open_timeout=cameras.TIMEOUT_SEGUNDOS,
            max_size=None,
        ) as remoto:
            await _repassar(websocket, remoto)
    except (OSError, asyncio.TimeoutError, WebSocketException):
        logger.warning("Ponte das câmeras não abriu o vídeo de %s", src)
        await _fechar(websocket, FECHA_PONTE_INDISPONIVEL)
        return
    await _fechar(websocket, 1000)


async def _repassar(websocket: WebSocket, remoto) -> None:
    async def do_navegador():
        while True:
            msg = await websocket.receive()
            if msg["type"] == "websocket.disconnect":
                return
            if msg.get("text") is not None:
                await remoto.send(msg["text"])
            elif msg.get("bytes") is not None:
                await remoto.send(msg["bytes"])

    async def da_ponte():
        async for msg in remoto:
            if isinstance(msg, bytes):
                await websocket.send_bytes(msg)
            else:
                await websocket.send_text(msg)

    tarefas = [asyncio.create_task(do_navegador()), asyncio.create_task(da_ponte())]
    try:
        concluidas, pendentes = await asyncio.wait(tarefas, return_when=asyncio.FIRST_COMPLETED)
        for tarefa in pendentes:
            tarefa.cancel()
        for tarefa in concluidas:
            erro = tarefa.exception()
            # Quedas de qualquer um dos lados encerram o repasse normalmente; só um
            # erro de programação sobe.
            if erro and not isinstance(erro, (WebSocketDisconnect, WebSocketException, OSError, RuntimeError)):
                raise erro
    finally:
        for tarefa in tarefas:
            tarefa.cancel()
