"""Chamados da TI (Gestor e Técnico).

- GET  /api/chamados            lista com filtros; sem `situacao`, só os abertos
- GET  /api/chamados/resumo     números dos últimos 30 dias
- GET e PUT /api/chamados/prazos   prazo por prioridade e expediente; só o Gestor altera
- POST /api/chamados, GET e PUT /api/chamados/{id}
- POST /api/chamados/{id}/andamentos   comentário, mudança de situação ou assumir
"""
from typing import Literal, Optional

from fastapi import APIRouter, BackgroundTasks, Depends, HTTPException, Query

from app.core import config
from app.db.chamado_db import ChamadoDBManager, VinculoInvalido
from app.dependencies import CurrentUser, get_audit_context, gestor_only, gestor_or_tecnico
from app.schemas.chamados import (
    AndamentoCreate, Categoria, Chamado, ChamadoCreate, ChamadoResumo, ChamadoUpdate, PrazosChamados,
    ResumoChamados,
)
from app.schemas.common import Paginated
from app.services import portal
from app.services.audit import AuditContext

router = APIRouter(prefix="/api/chamados", tags=["chamados"], dependencies=[Depends(gestor_or_tecnico)])

MSG_NAO_ENCONTRADO = "Chamado não encontrado."


def get_chamado_db() -> ChamadoDBManager:
    return ChamadoDBManager()


def _obter(db: ChamadoDBManager, chamado_id: int) -> dict:
    chamado = db.obter(chamado_id)
    if chamado is None:
        raise HTTPException(404, MSG_NAO_ENCONTRADO)
    return chamado


@router.get("", response_model=Paginated[ChamadoResumo])
def listar_chamados(
    situacao: Literal["abertos", "atrasados", "encerrados", "todos"] = "abertos",
    meus: bool = False,
    categoria: Optional[Categoria] = None,
    colaborador_id: Optional[int] = None,
    item_id: Optional[int] = None,
    busca: Optional[str] = Query(None, max_length=100),
    limit: int = Query(25, ge=1, le=200),
    offset: int = Query(0, ge=0),
    user: CurrentUser = Depends(gestor_or_tecnico),
    db: ChamadoDBManager = Depends(get_chamado_db),
):
    itens, total = db.listar(
        situacao=situacao, responsavel=user.username if meus else None, categoria=categoria,
        colaborador_id=colaborador_id, item_id=item_id, busca=busca, limit=limit, offset=offset,
    )
    return {"items": itens, "total": total}


@router.get("/resumo", response_model=ResumoChamados)
def resumo_dos_chamados(db: ChamadoDBManager = Depends(get_chamado_db)):
    return {**db.resumo(), "portal_ligado": config.settings.CHAMADOS_PORTAL_ENABLED}


@router.get("/prazos", response_model=PrazosChamados)
def ler_prazos(db: ChamadoDBManager = Depends(get_chamado_db)):
    return db.prazos()


@router.put("/prazos", response_model=PrazosChamados, dependencies=[Depends(gestor_only)])
def mudar_prazos(
    body: PrazosChamados,
    db: ChamadoDBManager = Depends(get_chamado_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    return db.salvar_prazos(ctx, body.model_dump())


@router.get("/{chamado_id}", response_model=Chamado)
def obter_chamado(chamado_id: int, db: ChamadoDBManager = Depends(get_chamado_db)):
    return _obter(db, chamado_id)


@router.post("", response_model=Chamado, status_code=201)
def abrir_chamado(
    body: ChamadoCreate,
    db: ChamadoDBManager = Depends(get_chamado_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    try:
        return _obter(db, db.criar(ctx, body.model_dump()))
    except VinculoInvalido as e:
        raise HTTPException(422, str(e))


@router.put("/{chamado_id}", response_model=Chamado)
def editar_chamado(
    chamado_id: int,
    body: ChamadoUpdate,
    db: ChamadoDBManager = Depends(get_chamado_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    dados = body.model_dump(exclude_unset=True)
    if not dados:
        raise HTTPException(400, "Nenhum campo para atualizar.")
    try:
        achou = db.atualizar(ctx, chamado_id, dados)
    except VinculoInvalido as e:
        raise HTTPException(422, str(e))
    if not achou:
        raise HTTPException(404, MSG_NAO_ENCONTRADO)
    return _obter(db, chamado_id)


@router.post("/{chamado_id}/andamentos", response_model=Chamado)
def registrar_andamento(
    chamado_id: int,
    body: AndamentoCreate,
    tarefas: BackgroundTasks,
    db: ChamadoDBManager = Depends(get_chamado_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    if not db.andar(ctx, chamado_id, **body.model_dump()):
        raise HTTPException(404, MSG_NAO_ENCONTRADO)
    chamado = _obter(db, chamado_id)
    if body.texto and not body.interno and chamado["origem"] == "portal" and config.settings.CHAMADOS_PORTAL_ENABLED:
        tarefas.add_task(portal.avisar_pessoa, chamado, body.texto)
    return chamado
