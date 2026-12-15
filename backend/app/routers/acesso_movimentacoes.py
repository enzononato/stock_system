"""Tarefas que o TI executa e confirma nos sistemas de origem."""
from datetime import date
from typing import Literal

from fastapi import APIRouter, Depends, HTTPException, Query
from pydantic import Field, model_validator

from app.db.database_mysql import get_cursor
from app.dependencies import CurrentUser, get_audit_context, gestor_or_tecnico
from app.schemas.acessos import EntradaSemSenha
from app.services.audit import AuditContext, record

router = APIRouter(prefix="/api/acessos/movimentacoes", tags=["acessos"])


class Movimentacao(EntradaSemSenha):
    colaborador_id: int = Field(gt=0)
    sistema_id: int = Field(gt=0)
    tipo: Literal["ferias", "afastamento", "bloqueio_temporario", "rotina_promax"]
    inicio: date
    retorno: date | None = None
    rotina: str | None = Field(default=None, min_length=1, max_length=150)
    acao: Literal["bloquear", "liberar"] = "bloquear"

    @model_validator(mode="after")
    def validar(self):
        if self.tipo == "rotina_promax":
            if not self.rotina or not self.rotina.strip() or self.retorno:
                raise ValueError("Informe a rotina do Promax e a data da ação.")
        elif self.rotina is not None or self.acao != "bloquear":
            raise ValueError("A movimentação deve começar com o bloqueio do sistema.")
        if self.tipo in ("ferias", "bloqueio_temporario") and not self.retorno:
            raise ValueError("Informe a data de retorno.")
        if self.retorno and self.retorno <= self.inicio:
            raise ValueError("O retorno deve ocorrer depois do início.")
        return self


@router.post("", status_code=201)
def criar_movimentacao(
    body: Movimentacao,
    user: CurrentUser = Depends(gestor_or_tecnico),
    ctx: AuditContext = Depends(get_audit_context),
):
    tarefas = [(body.acao, body.inicio)]
    if body.retorno:
        tarefas.append(("liberar", body.retorno))
    with get_cursor() as cur:
        cur.execute("SELECT id FROM colaboradores WHERE id = %s", (body.colaborador_id,))
        if cur.fetchone() is None:
            raise HTTPException(404, "Colaborador não encontrado.")
        cur.execute("SELECT nome FROM sistemas WHERE id = %s AND ativo = 1", (body.sistema_id,))
        sistema = cur.fetchone()
        if sistema is None:
            raise HTTPException(404, "Sistema ativo não encontrado.")
        if body.tipo == "rotina_promax" and sistema["nome"].strip().casefold() != "promax":
            raise HTTPException(422, "Selecione o sistema Promax para uma movimentação de rotina.")
        resultado = []
        for acao, prazo in tarefas:
            cur.execute(
                "INSERT INTO acesso_movimentacao_tarefas "
                "(colaborador_id, sistema_id, tipo, acao, rotina, prazo, responsavel_id) "
                "VALUES (%s, %s, %s, %s, %s, %s, %s)",
                (body.colaborador_id, body.sistema_id, body.tipo, acao, body.rotina, prazo, user.id),
            )
            tarefa = {"id": cur.lastrowid, "acao": acao, "prazo": prazo}
            record(ctx, "acesso_movimentacao", tarefa["id"], "criar", depois={
                "colaborador_id": body.colaborador_id, "sistema_id": body.sistema_id,
                "tipo": body.tipo, "acao": acao, "prazo": prazo.isoformat(),
            }, cur=cur)
            resultado.append(tarefa)
        return resultado


@router.get("")
def listar_pendencias(
    ate: date,
    limit: int = Query(50, ge=1, le=100),
    offset: int = Query(0, ge=0),
    _: CurrentUser = Depends(gestor_or_tecnico),
):
    with get_cursor(commit=False) as cur:
        cur.execute(
            "SELECT t.*, c.nome AS colaborador_nome, s.nome AS sistema_nome "
            "FROM acesso_movimentacao_tarefas t JOIN colaboradores c ON c.id = t.colaborador_id "
            "JOIN sistemas s ON s.id = t.sistema_id "
            "WHERE t.concluida_em IS NULL AND t.prazo <= %s "
            "ORDER BY t.prazo, t.id LIMIT %s OFFSET %s", (ate, limit, offset),
        )
        return cur.fetchall()


@router.patch("/{tarefa_id}/concluir")
def concluir_tarefa(
    tarefa_id: int,
    user: CurrentUser = Depends(gestor_or_tecnico),
    ctx: AuditContext = Depends(get_audit_context),
):
    with get_cursor() as cur:
        cur.execute(
            "SELECT concluida_em FROM acesso_movimentacao_tarefas WHERE id = %s FOR UPDATE",
            (tarefa_id,),
        )
        tarefa = cur.fetchone()
        if tarefa is None:
            raise HTTPException(404, "Tarefa não encontrada.")
        if tarefa["concluida_em"] is None:
            cur.execute(
                "UPDATE acesso_movimentacao_tarefas SET concluida_em = UTC_TIMESTAMP(), "
                "concluida_por = %s WHERE id = %s", (user.username, tarefa_id),
            )
            record(ctx, "acesso_movimentacao", tarefa_id, "concluir", cur=cur)
    return {"concluida": True}
