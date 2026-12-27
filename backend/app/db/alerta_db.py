"""Limites, alertas e destinatários dos avisos (migração 1700). Datas em horário de Brasília.

Só o cadastro (limites e e-mails) vai para a auditoria: a própria tabela `alertas` já é o
histórico do que o sistema abriu e encerrou sozinho.
"""
from datetime import datetime, timezone
from typing import Optional

import pymysql

from app.db.database_mysql import get_cursor
from app.schemas.chamados import STATUS_ABERTOS
from app.services import audit
from app.services.audit import AuditContext

JOB = "avaliar_alertas"
_CAMPOS = ("medida", "alvo_id", "alvo_nome", "valor", "duracao_min", "gravidade", "ativo", "avisar_email", "abrir_chamado")


class LimiteRepetido(Exception):
    """Já existe limite da mesma medida para o mesmo alvo."""


def _para_o_banco(dados: dict) -> dict:
    return {**dados, "alvo_id": dados["alvo_id"] or ""}


def _do_banco(linha: dict) -> dict:
    return {
        **linha, "alvo_id": linha["alvo_id"] or None,
        **{c: bool(linha[c]) for c in ("ativo", "avisar_email", "abrir_chamado")},
    }


class AlertaDBManager:
    # ---------- limites ----------

    def limites(self) -> list[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute(f"SELECT id, {', '.join(_CAMPOS)} FROM limites_alerta ORDER BY medida, alvo_nome")
            return [_do_banco(linha) for linha in cur.fetchall()]

    def criar_limite(self, ctx: AuditContext, dados: dict) -> dict:
        try:
            with get_cursor() as cur:
                cur.execute(
                    f"INSERT INTO limites_alerta ({', '.join(_CAMPOS)}) "
                    f"VALUES ({', '.join(f'%({c})s' for c in _CAMPOS)})",
                    _para_o_banco(dados),
                )
                limite_id = cur.lastrowid
                audit.record(ctx, "limite_alerta", limite_id, "criar", depois=dados, cur=cur)
                return {"id": limite_id, **dados}
        except pymysql.err.IntegrityError as erro:
            raise LimiteRepetido() from erro

    def _travar_limite(self, cur, limite_id: int) -> Optional[dict]:
        cur.execute(f"SELECT {', '.join(_CAMPOS)} FROM limites_alerta WHERE id = %s FOR UPDATE", (limite_id,))
        linha = cur.fetchone()
        return linha and _do_banco(linha)

    def atualizar_limite(self, ctx: AuditContext, limite_id: int, dados: dict) -> Optional[dict]:
        try:
            with get_cursor() as cur:
                antes = self._travar_limite(cur, limite_id)
                if antes is None:
                    return None
                cur.execute(
                    f"UPDATE limites_alerta SET {', '.join(f'{c} = %({c})s' for c in _CAMPOS)} WHERE id = %(id)s",
                    {**_para_o_banco(dados), "id": limite_id},
                )
                audit.record(ctx, "limite_alerta", limite_id, "editar", antes=antes, depois=dados, cur=cur)
                return {"id": limite_id, **dados}
        except pymysql.err.IntegrityError as erro:
            raise LimiteRepetido() from erro

    def apagar_limite(self, ctx: AuditContext, limite_id: int) -> bool:
        with get_cursor() as cur:
            antes = self._travar_limite(cur, limite_id)
            if antes is None:
                return False
            cur.execute("DELETE FROM limites_alerta WHERE id = %s", (limite_id,))
            audit.record(ctx, "limite_alerta", limite_id, "apagar", antes=antes, cur=cur)
            return True

    # ---------- destinatários ----------

    def emails(self) -> list[str]:
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT email FROM alerta_destinatarios ORDER BY email")
            return [linha["email"] for linha in cur.fetchall()]

    def trocar_emails(self, ctx: AuditContext, emails: list[str]) -> None:
        antes = self.emails()
        with get_cursor() as cur:
            cur.execute("DELETE FROM alerta_destinatarios")
            if emails:
                cur.executemany("INSERT INTO alerta_destinatarios (email) VALUES (%s)", [(e,) for e in emails])
            audit.record(
                ctx, "destinatarios_alerta", None, "editar", antes={"emails": antes}, depois={"emails": emails}, cur=cur
            )

    # ---------- alertas ----------

    def em_aberto(self) -> list[dict]:
        """Tudo que passou do limite agora, inclusive o que ainda não completou o tempo pedido."""
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT * FROM alertas WHERE aberto = 1")
            return list(cur.fetchall())

    def ativos(self) -> list[dict]:
        """Do mais grave ao mais leve; na mesma gravidade, o mais recente primeiro."""
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT * FROM alertas WHERE aberto = 1 AND ativo_em IS NOT NULL "
                "ORDER BY gravidade = 'critico' DESC, desde DESC, id DESC"
            )
            return list(cur.fetchall())

    def historico(self, limit: int, offset: int) -> tuple[list[dict], int]:
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT COUNT(*) AS total FROM alertas WHERE aberto IS NULL")
            total = cur.fetchone()["total"]
            cur.execute(
                "SELECT * FROM alertas WHERE aberto IS NULL ORDER BY encerrado_em DESC, id DESC LIMIT %s OFFSET %s",
                (limit, offset),
            )
            return list(cur.fetchall()), total

    def abrir(self, dados: dict) -> int:
        with get_cursor() as cur:
            cur.execute(
                f"INSERT INTO alertas ({', '.join(dados)}) VALUES ({', '.join(['%s'] * len(dados))})",
                list(dados.values()),
            )
            return cur.lastrowid

    def atualizar(self, alerta_id: int, dados: dict) -> None:
        with get_cursor() as cur:
            cur.execute(
                f"UPDATE alertas SET {', '.join(f'{c} = %s' for c in dados)} WHERE id = %s",
                [*dados.values(), alerta_id],
            )

    def descartar(self, alerta_id: int) -> None:
        """Pico que acabou antes do tempo pedido: não chegou a ser alerta."""
        with get_cursor() as cur:
            cur.execute("DELETE FROM alertas WHERE id = %s", (alerta_id,))

    def encerrados_sem_aviso(self, desde: datetime) -> list[dict]:
        """Encerrados de quem recebeu o e-mail do começo e ainda não o do fim."""
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT * FROM alertas WHERE aberto IS NULL AND email_em IS NOT NULL AND email_fim_em IS NULL "
                "AND encerrado_em >= %s ORDER BY id",
                (desde,),
            )
            return list(cur.fetchall())

    def marcar_avisados(self, ids: list[int], coluna: str, agora: datetime) -> None:
        if coluna not in ("email_em", "email_fim_em"):
            raise ValueError(coluna)
        with get_cursor() as cur:
            cur.execute(
                f"UPDATE alertas SET {coluna} = %s WHERE id IN ({', '.join(['%s'] * len(ids))})", [agora, *ids]
            )

    def chamado_em_andamento(self, medida: str, alvo_id: str) -> Optional[int]:
        """Chamado que este mesmo alerta abriu antes e que a TI ainda não encerrou."""
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT a.chamado_id FROM alertas a JOIN chamados c ON c.id = a.chamado_id "
                f"WHERE a.medida = %s AND a.alvo_id = %s AND c.status IN ({', '.join(['%s'] * len(STATUS_ABERTOS))}) "
                "ORDER BY a.id DESC LIMIT 1",
                (medida, alvo_id, *STATUS_ABERTOS),
            )
            linha = cur.fetchone()
            return linha and linha["chamado_id"]

    def conferido_em(self) -> Optional[datetime]:
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT ultima_execucao FROM scheduler_execucoes WHERE nome = %s AND ultimo_status = 'ok'", (JOB,)
            )
            linha = cur.fetchone()
        momento = linha and linha["ultima_execucao"]
        return momento.replace(tzinfo=timezone.utc) if momento else None
