"""Sites acompanhados: no ar, instáveis ou fora.

- GET    /api/sites       situação e últimas 24 horas (Gestor e Técnico)
- POST   /api/sites, PUT /api/sites/{id}  cadastro (Gestor e Técnico)
- DELETE /api/sites/{id}  remove com o histórico (Gestor)
"""
from fastapi import APIRouter, Depends, HTTPException, status

from app.db.site_db import SiteDBManager, SiteRepetido
from app.dependencies import CurrentUser, get_audit_context, gestor_only, gestor_or_tecnico
from app.schemas.sites import Site, SiteDados
from app.services import sites
from app.services.audit import AuditContext

router = APIRouter(prefix="/api/sites", tags=["Sites"])

MSG_REPETIDO = "Já existe um site com esse nome."
MSG_NAO_ENCONTRADO = "Site não encontrado."


def get_site_db() -> SiteDBManager:
    return SiteDBManager()


@router.get("", response_model=list[Site])
def listar_sites(_: CurrentUser = Depends(gestor_or_tecnico), db: SiteDBManager = Depends(get_site_db)):
    return sites.resumo(db)


@router.post("", status_code=status.HTTP_201_CREATED)
def criar_site(
    body: SiteDados,
    _: CurrentUser = Depends(gestor_or_tecnico),
    db: SiteDBManager = Depends(get_site_db),
    ctx: AuditContext = Depends(get_audit_context),
) -> dict:
    try:
        return {"id": db.criar(ctx, body.model_dump())}
    except SiteRepetido:
        raise HTTPException(status.HTTP_409_CONFLICT, MSG_REPETIDO)


@router.put("/{site_id}", status_code=status.HTTP_204_NO_CONTENT)
def atualizar_site(
    site_id: int,
    body: SiteDados,
    _: CurrentUser = Depends(gestor_or_tecnico),
    db: SiteDBManager = Depends(get_site_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    try:
        achou = db.atualizar(ctx, site_id, body.model_dump())
    except SiteRepetido:
        raise HTTPException(status.HTTP_409_CONFLICT, MSG_REPETIDO)
    if not achou:
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_NAO_ENCONTRADO)


@router.delete("/{site_id}", status_code=status.HTTP_204_NO_CONTENT)
def apagar_site(
    site_id: int,
    _: CurrentUser = Depends(gestor_only),
    db: SiteDBManager = Depends(get_site_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    if not db.apagar(ctx, site_id):
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_NAO_ENCONTRADO)
