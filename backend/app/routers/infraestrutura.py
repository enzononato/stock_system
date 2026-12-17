"""Cadastro de CFTV e catracas; verificações humanas não equivalem a monitoramento."""
from typing import Literal
from ipaddress import ip_address
from fastapi import APIRouter, Depends, HTTPException, Query
from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator
from app.db.database_mysql import get_cursor
from app.dependencies import CurrentUser, get_current_user, gestor_or_tecnico, unidade_visivel, get_audit_context
from app.services.audit import AuditContext, record

router = APIRouter(prefix="/api/infraestrutura", tags=["infraestrutura"])
Tipo = Literal["camera", "gravador", "catraca"]

class Dispositivo(BaseModel):
    model_config = ConfigDict(extra="forbid", str_strip_whitespace=True)
    tipo: Tipo
    nome: str = Field(min_length=1, max_length=150)
    unidade_id: int = Field(gt=0)
    patrimonio: str | None = Field(default=None, max_length=60)
    ip: str | None = Field(default=None, max_length=45)
    local_instalacao: str | None = Field(default=None, max_length=150)
    gravador_id: int | None = Field(default=None, gt=0)
    ativo: bool = True

    @field_validator("ip")
    @classmethod
    def validar_ip(cls, value):
        if not value:
            return None
        try:
            return str(ip_address(value))
        except ValueError:
            raise ValueError("Informe um endereço IP válido.")

    @model_validator(mode="after")
    def validar_gravador(self):
        if self.gravador_id and self.tipo != "camera":
            raise ValueError("Somente câmeras podem ser vinculadas a um gravador.")
        return self

class Verificacao(BaseModel):
    model_config = ConfigDict(extra="forbid", str_strip_whitespace=True)
    status: Literal["operacional", "indisponivel"]
    observacao: str = Field(min_length=1, max_length=500)

def obter(cur, dispositivo_id, user, bloquear=False):
    cur.execute("SELECT * FROM infra_dispositivos WHERE id=%s" + (" FOR UPDATE" if bloquear else ""), (dispositivo_id,))
    item = cur.fetchone()
    if item is None:
        raise HTTPException(404, "Dispositivo não encontrado.")
    unidade_visivel(user, item["unidade_id"])
    return item

def validar_vinculos(cur, body, dispositivo_id=None):
    cur.execute("SELECT id FROM unidades WHERE id=%s AND is_active=1", (body.unidade_id,))
    if cur.fetchone() is None:
        raise HTTPException(422, "Selecione uma unidade ativa.")
    if body.gravador_id:
        if body.gravador_id == dispositivo_id:
            raise HTTPException(422, "O dispositivo não pode ser seu próprio gravador.")
        cur.execute("SELECT id FROM infra_dispositivos WHERE id=%s AND tipo='gravador' AND unidade_id=%s AND ativo=1", (body.gravador_id, body.unidade_id))
        if cur.fetchone() is None:
            raise HTTPException(422, "Selecione um gravador ativo da mesma unidade.")
    if dispositivo_id:
        cur.execute("SELECT id FROM infra_dispositivos WHERE gravador_id=%s AND (unidade_id<>%s OR %s<>'gravador' OR %s=0) LIMIT 1", (dispositivo_id, body.unidade_id, body.tipo, body.ativo))
        if cur.fetchone():
            raise HTTPException(409, "Realoque as câmeras vinculadas antes de alterar o gravador.")

@router.get("")
def listar(tipo: Tipo | None = None, unidade_id: int | None = Query(None, gt=0), limit: int = Query(50, ge=1, le=100), offset: int = Query(0, ge=0), user: CurrentUser = Depends(get_current_user)):
    unidade_id = unidade_visivel(user, unidade_id)
    condicoes, params = [], []
    if tipo:
        condicoes.append("d.tipo=%s")
        params.append(tipo)
    if unidade_id:
        condicoes.append("d.unidade_id=%s")
        params.append(unidade_id)
    where = " WHERE " + " AND ".join(condicoes) if condicoes else ""
    with get_cursor(commit=False) as cur:
        cur.execute("SELECT COUNT(*) AS total FROM infra_dispositivos d" + where, params)
        total = cur.fetchone()["total"]
        cur.execute("SELECT d.*, u.nome AS unidade_nome FROM infra_dispositivos d JOIN unidades u ON u.id=d.unidade_id" + where + " ORDER BY d.nome,d.id LIMIT %s OFFSET %s", [*params, limit, offset])
        return {"items": cur.fetchall(), "total": total}

@router.post("", status_code=201)
def criar(body: Dispositivo, user: CurrentUser = Depends(gestor_or_tecnico), ctx: AuditContext = Depends(get_audit_context)):
    with get_cursor() as cur:
        validar_vinculos(cur, body)
        cur.execute("INSERT INTO infra_dispositivos (tipo,nome,unidade_id,patrimonio,ip,local_instalacao,gravador_id,ativo) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)", (body.tipo,body.nome,body.unidade_id,body.patrimonio,body.ip,body.local_instalacao,body.gravador_id,body.ativo))
        novo_id=cur.lastrowid
        record(ctx,"infra_dispositivo",novo_id,"criar",depois=body.model_dump(),cur=cur)
        return {"id":novo_id}

@router.put("/{dispositivo_id}")
def atualizar(dispositivo_id: int, body: Dispositivo, user: CurrentUser = Depends(gestor_or_tecnico), ctx: AuditContext = Depends(get_audit_context)):
    with get_cursor() as cur:
        antes=obter(cur,dispositivo_id,user,True)
        validar_vinculos(cur,body,dispositivo_id)
        cur.execute("UPDATE infra_dispositivos SET tipo=%s,nome=%s,unidade_id=%s,patrimonio=%s,ip=%s,local_instalacao=%s,gravador_id=%s,ativo=%s,status='nao_verificado',verificado_em=NULL WHERE id=%s", (body.tipo,body.nome,body.unidade_id,body.patrimonio,body.ip,body.local_instalacao,body.gravador_id,body.ativo,dispositivo_id))
        record(ctx,"infra_dispositivo",dispositivo_id,"alterar",antes=antes,depois=body.model_dump(),cur=cur)
        return {"id":dispositivo_id}

@router.get("/{dispositivo_id}/verificacoes")
def historico(dispositivo_id: int, user: CurrentUser = Depends(get_current_user)):
    with get_cursor(commit=False) as cur:
        obter(cur,dispositivo_id,user)
        cur.execute("SELECT * FROM infra_verificacoes WHERE dispositivo_id=%s ORDER BY id DESC LIMIT 100",(dispositivo_id,))
        return cur.fetchall()

@router.post("/{dispositivo_id}/verificacoes", status_code=201)
def verificar(dispositivo_id: int, body: Verificacao, user: CurrentUser = Depends(gestor_or_tecnico), ctx: AuditContext = Depends(get_audit_context)):
    with get_cursor() as cur:
        item=obter(cur,dispositivo_id,user,True)
        if not item["ativo"]:
            raise HTTPException(409,"Ative o cadastro antes de registrar a verificação.")
        cur.execute("INSERT INTO infra_verificacoes (dispositivo_id,status,observacao,verificado_por,verificado_em) VALUES (%s,%s,%s,%s,UTC_TIMESTAMP())", (dispositivo_id,body.status,body.observacao,user.username))
        cur.execute("UPDATE infra_dispositivos SET status=%s,verificado_em=UTC_TIMESTAMP() WHERE id=%s", (body.status,dispositivo_id))
        record(ctx,"infra_dispositivo",dispositivo_id,"verificar",depois=body.model_dump(),cur=cur)
        return {"id":dispositivo_id,"status":body.status}
