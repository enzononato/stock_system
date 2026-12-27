"""Alertas do monitoramento e os limites que os geram (Gestor e Técnico; só o Gestor altera).

- GET  /api/alertas                 o que está acontecendo agora
- GET  /api/alertas/historico       o que já se resolveu
- GET  /api/alertas/limites, POST, PUT e DELETE /api/alertas/limites/{id}
- GET  e PUT /api/alertas/destinatarios, POST /api/alertas/destinatarios/teste   e-mails avisados

Quem confere os limites é o job `avaliar_alertas` (`services/alertas.py`).
"""
from fastapi import APIRouter, Depends, HTTPException, Query, Request, status

from app.db.alerta_db import AlertaDBManager, LimiteRepetido
from app.dependencies import CurrentUser, get_audit_context, gestor_only, gestor_or_tecnico, limiter
from app.schemas.alertas import Alerta, AlertasAbertos, Destinatarios, Limite, LimiteResponse
from app.schemas.common import Paginated
from app.services import alertas
from app.services.audit import AuditContext
from app.services.mail import MailError

router = APIRouter(prefix="/api/alertas", tags=["Alertas"], dependencies=[Depends(gestor_or_tecnico)])

MSG_NAO_ENCONTRADO = "Limite não encontrado."


def get_alerta_db() -> AlertaDBManager:
    return AlertaDBManager()


def _repetido(limite: Limite) -> HTTPException:
    para = limite.alvo_nome or "todos"
    return HTTPException(
        status.HTTP_409_CONFLICT, f"Já existe um limite de {alertas.NOMES[limite.medida]} para {para}."
    )


def _com_texto(lista: list[dict]) -> list[dict]:
    return [{**alerta, "texto": alertas.descrever(alerta)} for alerta in lista]


@router.get("", response_model=AlertasAbertos)
def listar_ativos(db: AlertaDBManager = Depends(get_alerta_db)):
    return {"alertas": _com_texto(db.ativos()), "conferido_em": db.conferido_em()}


@router.get("/historico", response_model=Paginated[Alerta])
def listar_historico(
    limit: int = Query(25, ge=1, le=200),
    offset: int = Query(0, ge=0),
    db: AlertaDBManager = Depends(get_alerta_db),
):
    itens, total = db.historico(limit, offset)
    return {"items": _com_texto(itens), "total": total}


@router.get("/limites", response_model=list[LimiteResponse])
def listar_limites(db: AlertaDBManager = Depends(get_alerta_db)):
    return db.limites()


@router.post("/limites", response_model=LimiteResponse, status_code=status.HTTP_201_CREATED)
def criar_limite(
    body: Limite,
    _: CurrentUser = Depends(gestor_only),
    db: AlertaDBManager = Depends(get_alerta_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    try:
        return db.criar_limite(ctx, body.model_dump())
    except LimiteRepetido:
        raise _repetido(body)


@router.put("/limites/{limite_id}", response_model=LimiteResponse)
def atualizar_limite(
    limite_id: int,
    body: Limite,
    _: CurrentUser = Depends(gestor_only),
    db: AlertaDBManager = Depends(get_alerta_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    try:
        limite = db.atualizar_limite(ctx, limite_id, body.model_dump())
    except LimiteRepetido:
        raise _repetido(body)
    if limite is None:
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_NAO_ENCONTRADO)
    return limite


@router.delete("/limites/{limite_id}", status_code=status.HTTP_204_NO_CONTENT)
def apagar_limite(
    limite_id: int,
    _: CurrentUser = Depends(gestor_only),
    db: AlertaDBManager = Depends(get_alerta_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    if not db.apagar_limite(ctx, limite_id):
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_NAO_ENCONTRADO)


@router.get("/destinatarios", response_model=Destinatarios)
def listar_destinatarios(db: AlertaDBManager = Depends(get_alerta_db)):
    return {"emails": db.emails()}


@router.put("/destinatarios", response_model=Destinatarios)
def trocar_destinatarios(
    body: Destinatarios,
    _: CurrentUser = Depends(gestor_only),
    db: AlertaDBManager = Depends(get_alerta_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    db.trocar_emails(ctx, body.emails)
    return body


@router.post("/destinatarios/teste", status_code=status.HTTP_204_NO_CONTENT)
@limiter.limit("5/minute")
def testar_destinatarios(
    request: Request,
    _: CurrentUser = Depends(gestor_only),
    db: AlertaDBManager = Depends(get_alerta_db),
):
    emails = db.emails()
    if not emails:
        raise HTTPException(status.HTTP_409_CONFLICT, "Cadastre ao menos um e-mail antes de testar.")
    try:
        alertas.enviar_teste(emails)
    except MailError as erro:
        raise HTTPException(status.HTTP_502_BAD_GATEWAY, str(erro))
