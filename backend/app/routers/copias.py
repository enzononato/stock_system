"""Cópia de segurança (só Gestor).

- GET  /api/copias               situação e as últimas 30
- POST /api/copias               faz uma agora, em segundo plano
- POST /api/copias/{id}/baixar   baixa o .zip; pede a senha de novo, porque leva todos os dados
"""
from pathlib import Path

from fastapi import APIRouter, BackgroundTasks, Depends, HTTPException, Request
from fastapi.responses import FileResponse

from app.core import config
from app.core.security import verify_password
from app.db.copia_db import CopiaDBManager
from app.db.user_manager_db import UserDBManager
from app.dependencies import CurrentUser, get_audit_context, gestor_only, limiter
from app.schemas.copias import BaixarCopia, Copia, Copias
from app.services import audit, copia_seguranca
from app.services.audit import AuditContext

router = APIRouter(prefix="/api/copias", tags=["Cópia de segurança"])


def _para_tela(linha: dict) -> dict:
    return {**linha, "disponivel": bool(linha["arquivo"])}


@router.get("", response_model=Copias)
def listar_copias(_: CurrentUser = Depends(gestor_only)):
    CopiaDBManager().encerrar_interrompidas()
    return {
        "horario": config.settings.COPIA_HORA,
        "manter": max(1, config.settings.COPIA_MANTER),
        "lugar_externo": copia_seguranca.tem_lugar_externo(),
        "problema": copia_seguranca.problema(),
        "copias": [_para_tela(c) for c in CopiaDBManager().listar()],
    }


@router.post("", response_model=Copia, status_code=202)
def fazer_copia(
    tarefas: BackgroundTasks,
    usuario: CurrentUser = Depends(gestor_only),
    ctx: AuditContext = Depends(get_audit_context),
):
    try:
        copia_id = copia_seguranca.iniciar(usuario.username)
    except copia_seguranca.CopiaFalhou as erro:
        raise HTTPException(409, str(erro))
    audit.record(ctx, "copia_seguranca", copia_id, "criar")
    tarefas.add_task(copia_seguranca.executar_em_segundo_plano, copia_id)
    return _para_tela(CopiaDBManager().obter(copia_id))


@router.post("/{copia_id}/baixar", response_class=FileResponse)
@limiter.limit(config.settings.LOGIN_RATE_LIMIT)
def baixar_copia(
    request: Request,
    copia_id: int,
    body: BaixarCopia,
    usuario: CurrentUser = Depends(gestor_only),
    ctx: AuditContext = Depends(get_audit_context),
):
    conta = UserDBManager().get_user_by_username(usuario.username)
    if not conta or not verify_password(body.senha, conta["password"]):
        raise HTTPException(403, "Senha incorreta.")
    copia = CopiaDBManager().obter(copia_id)
    caminho = Path(copia_seguranca.pasta(), copia["arquivo"]) if copia and copia["arquivo"] else None
    if caminho is None or not caminho.is_file():
        raise HTTPException(404, "O arquivo desta cópia não está mais no servidor.")
    audit.record(ctx, "copia_seguranca", copia_id, "baixar", depois={"arquivo": caminho.name})
    return FileResponse(caminho, media_type="application/zip", filename=caminho.name)
