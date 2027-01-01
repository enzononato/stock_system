"""Quem entra no portal do colaborador e os códigos de entrada. Datas em UTC."""
import hmac
from datetime import datetime, timedelta, timezone
from typing import Optional

from app.db.database_mysql import get_cursor

_PESSOA = (
    "SELECT c.id, c.nome, c.email, u.nome AS unidade_nome FROM colaboradores c "
    "LEFT JOIN unidades u ON u.id = c.unidade_id WHERE c.situacao <> 'desligado' AND "
)


def agora_utc() -> datetime:
    return datetime.now(timezone.utc).replace(tzinfo=None)


class PortalDBManager:
    def pessoa(self, colaborador_id: int) -> Optional[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute(f"{_PESSOA} c.id = %s", (colaborador_id,))
            return cur.fetchone()

    def pessoa_por_email(self, email: str) -> Optional[dict]:
        """E-mail dividido por mais de uma pessoa não diz quem é: ninguém entra por ele."""
        with get_cursor(commit=False) as cur:
            cur.execute(f"{_PESSOA} c.email = %s LIMIT 2", (email,))
            achadas = cur.fetchall()
        return achadas[0] if len(achadas) == 1 else None

    def criar_codigo(
        self, colaborador_id: int, codigo_hash: str, *, validade: timedelta, intervalo: timedelta, por_dia: int
    ) -> Optional[int]:
        """Troca o código anterior pelo novo. `None` = pediu cedo demais ou já pediu muitos hoje."""
        agora = agora_utc()
        with get_cursor() as cur:
            # A linha da pessoa travada impede dois pedidos juntos de passarem pelo limite.
            cur.execute("SELECT id FROM colaboradores WHERE id = %s FOR UPDATE", (colaborador_id,))
            cur.execute(
                "SELECT COUNT(*) AS total, MAX(criado_em) AS ultimo FROM portal_codigos "
                "WHERE colaborador_id = %s AND criado_em > %s",
                (colaborador_id, agora - timedelta(days=1)),
            )
            hoje = cur.fetchone()
            if hoje["total"] >= por_dia or (hoje["ultimo"] and agora - hoje["ultimo"] < intervalo):
                return None
            cur.execute("DELETE FROM portal_codigos WHERE criado_em < %s", (agora - timedelta(days=2),))
            cur.execute("UPDATE portal_codigos SET usado = 1 WHERE colaborador_id = %s", (colaborador_id,))
            cur.execute(
                "INSERT INTO portal_codigos (colaborador_id, codigo_hash, expira_em, criado_em) VALUES (%s, %s, %s, %s)",
                (colaborador_id, codigo_hash, agora + validade, agora),
            )
            return cur.lastrowid

    def apagar_codigo(self, codigo_id: int) -> None:
        with get_cursor() as cur:
            cur.execute("DELETE FROM portal_codigos WHERE id = %s", (codigo_id,))

    def gastar_codigo(self, colaborador_id: int, codigo_hash: str, *, tentativas: int) -> bool:
        """Confere e conta a tentativa com a linha travada: palpites ao mesmo tempo não furam o limite."""
        with get_cursor() as cur:
            cur.execute(
                "SELECT id, codigo_hash FROM portal_codigos WHERE colaborador_id = %s AND usado = 0 "
                "AND expira_em > %s AND tentativas < %s ORDER BY id DESC LIMIT 1 FOR UPDATE",
                (colaborador_id, agora_utc(), tentativas),
            )
            pendente = cur.fetchone()
            if pendente is None:
                return False
            certo = hmac.compare_digest(pendente["codigo_hash"], codigo_hash)
            cur.execute(
                "UPDATE portal_codigos SET tentativas = tentativas + 1, usado = %s WHERE id = %s",
                (certo, pendente["id"]),
            )
            return certo
