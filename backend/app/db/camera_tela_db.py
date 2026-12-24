"""Telas de câmeras salvas por pessoa (tabela `camera_telas`, migração 1101).

Cada pessoa só enxerga e mexe nas próprias telas: toda consulta filtra por `usuario_id`.
O nome é único por pessoa, sem diferenciar maiúsculas (collation do banco).
"""
import json
from typing import Optional

import pymysql

from app.db.database_mysql import get_cursor

_SELECT = "SELECT id, nome, divisao, cameras, atualizado_em FROM camera_telas"


class NomeRepetido(Exception):
    """A pessoa já tem uma tela com esse nome."""


def _linha(linha: Optional[dict]) -> Optional[dict]:
    if linha is None:
        return None
    cameras = linha["cameras"]
    linha["cameras"] = json.loads(cameras) if isinstance(cameras, (str, bytes)) else cameras
    return linha


def _duplicado(erro: pymysql.MySQLError) -> bool:
    return bool(erro.args) and erro.args[0] == 1062


class CameraTelaDBManager:
    def listar(self, usuario_id: int) -> list[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute(f"{_SELECT} WHERE usuario_id = %s ORDER BY nome, id", (usuario_id,))
            return [_linha(linha) for linha in cur.fetchall()]

    def obter(self, usuario_id: int, tela_id: int) -> Optional[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute(f"{_SELECT} WHERE usuario_id = %s AND id = %s", (usuario_id, tela_id))
            return _linha(cur.fetchone())

    def contar(self, usuario_id: int) -> int:
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT COUNT(*) AS total FROM camera_telas WHERE usuario_id = %s", (usuario_id,))
            return int(cur.fetchone()["total"])

    def criar(self, usuario_id: int, nome: str, divisao: int, cameras: list[str]) -> dict:
        try:
            with get_cursor() as cur:
                cur.execute(
                    "INSERT INTO camera_telas (usuario_id, nome, divisao, cameras) VALUES (%s, %s, %s, %s)",
                    (usuario_id, nome, divisao, json.dumps(cameras)),
                )
                novo_id = cur.lastrowid
        except pymysql.MySQLError as erro:
            if _duplicado(erro):
                raise NomeRepetido() from erro
            raise
        return self.obter(usuario_id, novo_id)

    def atualizar(self, usuario_id: int, tela_id: int, nome: str, divisao: int, cameras: list[str]) -> Optional[dict]:
        try:
            with get_cursor() as cur:
                cur.execute(
                    "UPDATE camera_telas SET nome = %s, divisao = %s, cameras = %s WHERE usuario_id = %s AND id = %s",
                    (nome, divisao, json.dumps(cameras), usuario_id, tela_id),
                )
        except pymysql.MySQLError as erro:
            if _duplicado(erro):
                raise NomeRepetido() from erro
            raise
        return self.obter(usuario_id, tela_id)

    def apagar(self, usuario_id: int, tela_id: int) -> bool:
        with get_cursor() as cur:
            cur.execute("DELETE FROM camera_telas WHERE usuario_id = %s AND id = %s", (usuario_id, tela_id))
            return cur.rowcount > 0
