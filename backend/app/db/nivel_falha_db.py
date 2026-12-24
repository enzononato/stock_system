"""Níveis de falha cadastrados pelo Gestor (tabela `niveis_falha`, migração 1200)."""
from typing import Optional

import pymysql

from app.db.database_mysql import get_cursor
from app.services import audit
from app.services.audit import AuditContext

_CAMPOS = "id, nome, descricao, tom, severidade_min"


class NivelRepetido(Exception):
    """Já existe nível com o mesmo nome ou a mesma gravidade."""


def _obter(cur, nivel_id: int) -> Optional[dict]:
    cur.execute(f"SELECT {_CAMPOS} FROM niveis_falha WHERE id = %s FOR UPDATE", (nivel_id,))
    return cur.fetchone()


class NivelFalhaDBManager:
    def listar(self) -> list[dict]:
        """Do mais grave ao mais leve."""
        with get_cursor(commit=False) as cur:
            cur.execute(f"SELECT {_CAMPOS} FROM niveis_falha ORDER BY severidade_min DESC")
            return list(cur.fetchall())

    def criar(self, ctx: AuditContext, dados: dict) -> dict:
        try:
            with get_cursor() as cur:
                cur.execute(
                    "INSERT INTO niveis_falha (nome, descricao, tom, severidade_min) "
                    "VALUES (%(nome)s, %(descricao)s, %(tom)s, %(severidade_min)s)",
                    dados,
                )
                nivel = {"id": cur.lastrowid, **dados}
                audit.record(ctx, "nivel_falha", nivel["id"], "criar", depois=dados, cur=cur)
                return nivel
        except pymysql.err.IntegrityError as erro:
            raise NivelRepetido() from erro

    def atualizar(self, ctx: AuditContext, nivel_id: int, dados: dict) -> Optional[dict]:
        try:
            with get_cursor() as cur:
                antes = _obter(cur, nivel_id)
                if antes is None:
                    return None
                cur.execute(
                    "UPDATE niveis_falha SET nome = %(nome)s, descricao = %(descricao)s, tom = %(tom)s, "
                    "severidade_min = %(severidade_min)s WHERE id = %(id)s",
                    {**dados, "id": nivel_id},
                )
                audit.record(ctx, "nivel_falha", nivel_id, "editar", antes=antes, depois=dados, cur=cur)
                return {"id": nivel_id, **dados}
        except pymysql.err.IntegrityError as erro:
            raise NivelRepetido() from erro

    def apagar(self, ctx: AuditContext, nivel_id: int) -> bool:
        with get_cursor() as cur:
            antes = _obter(cur, nivel_id)
            if antes is None:
                return False
            cur.execute("DELETE FROM niveis_falha WHERE id = %s", (nivel_id,))
            audit.record(ctx, "nivel_falha", nivel_id, "apagar", antes=antes, cur=cur)
            return True
