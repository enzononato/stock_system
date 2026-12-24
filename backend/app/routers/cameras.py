"""Câmeras da empresa ao vivo (Gestor, Técnico e Agente de portaria).

O Agente de portaria vê só as câmeras das cidades que o Gestor liberou para ele
e recebe o vídeo sem áudio.

- GET  /api/cameras        lista das câmeras publicada pela ponte (go2rtc no computador do CPD)
- POST /api/cameras/passe  passe de 60 s para abrir o vídeo
- WS   /api/cameras/ws     vídeo de uma câmera: repassa o WebSocket do go2rtc ao navegador
- PUT  /api/cameras/nomes/{id}  troca o nome de uma câmera (Gestor e Técnico)
- /api/cameras/telas       telas salvas da própria pessoa (GET, POST, PUT /{id}, DELETE /{id})

O navegador nunca fala com o go2rtc nem conhece a senha da ponte: o backend
repassa as mensagens nos dois sentidos, sem olhar o conteúdo.
"""
import asyncio
import logging

from fastapi import APIRouter, Depends, HTTPException, Path, WebSocket, status
from fastapi.concurrency import run_in_threadpool
from fastapi.security import HTTPAuthorizationCredentials
from starlette.websockets import WebSocketDisconnect, WebSocketState
from websockets.asyncio.client import connect
from websockets.exceptions import WebSocketException

from app.core.security import PASSE_CAMERAS_SEGUNDOS, create_passe_cameras, decode_token
from app.db.camera_nome_db import CameraNomeDBManager
from app.db.camera_tela_db import CameraTelaDBManager, NomeRepetido
from app.db.user_manager_db import UserDBManager
from app.dependencies import (
    PAPEL_PORTARIA,
    CurrentUser,
    bearer_scheme,
    get_audit_context,
    gestor_or_tecnico,
    usuario_qualquer_papel,
)
from app.schemas.cameras import NomeCamera, NomeCameraResponse, TelaCameras, TelaCamerasResponse
from app.services import audit
from app.services.audit import AuditContext
from app.services import cameras
from app.services.sessao import validar_sessao_ativa

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/api/cameras", tags=["Câmeras"])

PAPEIS_COM_ACESSO = ("Gestor", "Técnico", PAPEL_PORTARIA)
MSG_NAO_CONFIGURADA = "As câmeras ainda não foram configuradas neste servidor."
MSG_INDISPONIVEL = (
    "Não foi possível falar com o computador das câmeras. "
    "Confira se ele está ligado e conectado e tente de novo."
)

# Códigos de fechamento do WebSocket (faixa 4000–4999 é livre para a aplicação).
FECHA_PASSE_INVALIDO = 4401
FECHA_CAMERA_INVALIDA = 4400
FECHA_PONTE_INDISPONIVEL = 4503
FECHA_CAMERA_NAO_LIBERADA = 4403

LIMITE_TELAS = 50
MSG_NOME_REPETIDO = "Você já tem uma tela com esse nome."
MSG_TELA_NAO_ENCONTRADA = "Tela não encontrada."


def pode_ver_cameras(user: CurrentUser = Depends(usuario_qualquer_papel)) -> CurrentUser:
    if user.role not in PAPEIS_COM_ACESSO:
        raise HTTPException(status.HTTP_403_FORBIDDEN, "Acesso restrito a quem vê as câmeras.")
    return user


def grupos_liberados(usuario_id: int, role: str) -> set[str] | None:
    """None = vê todas as câmeras; para o Agente de portaria, as cidades liberadas."""
    if role != PAPEL_PORTARIA:
        return None
    return set(UserDBManager().grupos_cameras(usuario_id))


@router.get("")
def listar_cameras(usuario: CurrentUser = Depends(pode_ver_cameras)):
    try:
        lista = cameras.listar_cameras()
        lista = cameras.filtrar_por_grupos(lista, grupos_liberados(usuario.id, usuario.role))
        return {"cameras": cameras.aplicar_nomes(lista, CameraNomeDBManager().todos())}
    except cameras.PonteNaoConfigurada:
        raise HTTPException(status.HTTP_503_SERVICE_UNAVAILABLE, MSG_NAO_CONFIGURADA)
    except cameras.PonteIndisponivel:
        logger.warning("Ponte das câmeras não respondeu à lista")
        raise HTTPException(status.HTTP_503_SERVICE_UNAVAILABLE, MSG_INDISPONIVEL)


@router.post("/passe")
def criar_passe(
    _: CurrentUser = Depends(pode_ver_cameras),
    credenciais: HTTPAuthorizationCredentials = Depends(bearer_scheme),
):
    # O access token já foi validado por pode_ver_cameras; o passe herda os mesmos
    # dados de sessão (inclusive `sv`), para encerrar a sessão também derrubar o passe.
    dados = decode_token(credenciais.credentials, expected_type="access")
    claims = {k: dados[k] for k in ("sub", "username", "role", "sv") if k in dados}
    return {"passe": create_passe_cameras(claims), "validade_segundos": PASSE_CAMERAS_SEGUNDOS}


@router.put("/nomes/{camera_id}", response_model=NomeCameraResponse)
def renomear_camera(
    body: NomeCamera,
    camera_id: str = Path(pattern=cameras.ID_CAMERA.pattern),
    _: CurrentUser = Depends(gestor_or_tecnico),
    ctx: AuditContext = Depends(get_audit_context),
):
    CameraNomeDBManager().definir(ctx, camera_id, body.nome)
    return {"id": camera_id, "nome": body.nome}


def get_camera_tela_db() -> CameraTelaDBManager:
    return CameraTelaDBManager()


@router.get("/telas")
def listar_telas(
    usuario: CurrentUser = Depends(pode_ver_cameras),
    db: CameraTelaDBManager = Depends(get_camera_tela_db),
):
    return {"telas": [TelaCamerasResponse(**t) for t in db.listar(usuario.id)]}


@router.post("/telas", status_code=status.HTTP_201_CREATED, response_model=TelaCamerasResponse)
def criar_tela(
    body: TelaCameras,
    usuario: CurrentUser = Depends(pode_ver_cameras),
    db: CameraTelaDBManager = Depends(get_camera_tela_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    if db.contar(usuario.id) >= LIMITE_TELAS:
        raise HTTPException(status.HTTP_400_BAD_REQUEST, f"Limite de {LIMITE_TELAS} telas salvas por pessoa.")
    try:
        tela = db.criar(usuario.id, body.nome, body.divisao, body.cameras)
    except NomeRepetido:
        raise HTTPException(status.HTTP_409_CONFLICT, MSG_NOME_REPETIDO)
    audit.record(ctx, "camera_tela", tela["id"], "criar", depois=body.model_dump())
    return tela


@router.put("/telas/{tela_id}", response_model=TelaCamerasResponse)
def atualizar_tela(
    tela_id: int,
    body: TelaCameras,
    usuario: CurrentUser = Depends(pode_ver_cameras),
    db: CameraTelaDBManager = Depends(get_camera_tela_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    antes = db.obter(usuario.id, tela_id)
    if antes is None:
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_TELA_NAO_ENCONTRADA)
    try:
        tela = db.atualizar(usuario.id, tela_id, body.nome, body.divisao, body.cameras)
    except NomeRepetido:
        raise HTTPException(status.HTTP_409_CONFLICT, MSG_NOME_REPETIDO)
    audit.record(
        ctx, "camera_tela", tela_id, "editar",
        antes={k: antes[k] for k in ("nome", "divisao", "cameras")}, depois=body.model_dump(),
    )
    return tela


@router.delete("/telas/{tela_id}", status_code=status.HTTP_204_NO_CONTENT)
def apagar_tela(
    tela_id: int,
    usuario: CurrentUser = Depends(pode_ver_cameras),
    db: CameraTelaDBManager = Depends(get_camera_tela_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    antes = db.obter(usuario.id, tela_id)
    if antes is None or not db.apagar(usuario.id, tela_id):
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_TELA_NAO_ENCONTRADA)
    audit.record(ctx, "camera_tela", tela_id, "apagar", antes={k: antes[k] for k in ("nome", "divisao", "cameras")})


async def _dados_do_passe(passe: str) -> dict | None:
    """Dados do passe válido (sessão ainda ativa), ou None."""
    if not passe:
        return None
    try:
        dados = decode_token(passe, expected_type="passe_cameras")
        if dados.get("role") not in PAPEIS_COM_ACESSO:
            return None
        await run_in_threadpool(validar_sessao_ativa, dados)
        return dados
    except HTTPException:
        return None


def _camera_liberada(src: str, grupos: set[str]) -> bool:
    """A câmera (sem o `_hd`) está na lista da ponte e numa cidade liberada."""
    base = cameras.id_base(src)
    return any(c["id"] == base and c["grupo"] in grupos for c in cameras.listar_cameras_cache())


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
    dados = await _dados_do_passe(passe)
    if dados is None:
        await _fechar(websocket, FECHA_PASSE_INVALIDO)
        return
    if not cameras.ID_VIDEO.match(src):
        await _fechar(websocket, FECHA_CAMERA_INVALIDA)
        return
    if not cameras.configurada():
        await _fechar(websocket, FECHA_PONTE_INDISPONIVEL)
        return
    porteiro = dados.get("role") == PAPEL_PORTARIA
    if porteiro:
        try:
            grupos = await run_in_threadpool(grupos_liberados, int(dados["sub"]), PAPEL_PORTARIA)
            liberada = await run_in_threadpool(_camera_liberada, src, grupos or set())
        except (cameras.PonteNaoConfigurada, cameras.PonteIndisponivel):
            await _fechar(websocket, FECHA_PONTE_INDISPONIVEL)
            return
        if not liberada:
            await _fechar(websocket, FECHA_CAMERA_NAO_LIBERADA)
            return

    try:
        async with connect(
            cameras.url_video(src),
            additional_headers={"Authorization": cameras.cabecalho_autorizacao()},
            open_timeout=cameras.TIMEOUT_SEGUNDOS,
            max_size=None,
        ) as remoto:
            await _repassar(websocket, remoto, sem_audio=porteiro)
    except (OSError, asyncio.TimeoutError, WebSocketException):
        logger.warning("Ponte das câmeras não abriu o vídeo de %s", src)
        await _fechar(websocket, FECHA_PONTE_INDISPONIVEL)
        return
    await _fechar(websocket, 1000)


async def _repassar(websocket: WebSocket, remoto, *, sem_audio: bool = False) -> None:
    async def do_navegador():
        while True:
            msg = await websocket.receive()
            if msg["type"] == "websocket.disconnect":
                return
            if sem_audio:
                # Sem áudio: só o pedido `mse` refeito passa; binário e o resto são descartados.
                pedido = cameras.pedido_sem_audio(msg["text"]) if msg.get("text") is not None else None
                if pedido is not None:
                    await remoto.send(pedido)
            elif msg.get("text") is not None:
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
