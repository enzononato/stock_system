"""Sites acompanhados e as visitas feitas a eles. Datas em UTC, passadas pelo Python."""
from datetime import datetime
from typing import Optional

import pymysql

from app.db.database_mysql import get_cursor
from app.services import audit
from app.services.audit import AuditContext

_CAMPOS = "id, nome, url, ativo"


class SiteRepetido(Exception):
    """Já existe site com o mesmo nome."""


def _obter(cur, site_id: int) -> Optional[dict]:
    cur.execute(f"SELECT {_CAMPOS} FROM sites WHERE id = %s FOR UPDATE", (site_id,))
    return cur.fetchone()


class SiteDBManager:
    def listar(self, so_ativos: bool = False) -> list[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute(f"SELECT {_CAMPOS} FROM sites {'WHERE ativo = 1 ' if so_ativos else ''}ORDER BY nome")
            return list(cur.fetchall())

    def criar(self, ctx: AuditContext, dados: dict) -> int:
        try:
            with get_cursor() as cur:
                cur.execute("INSERT INTO sites (nome, url, ativo) VALUES (%(nome)s, %(url)s, %(ativo)s)", dados)
                site_id = cur.lastrowid
                audit.record(ctx, "site", site_id, "criar", depois=dados, cur=cur)
                return site_id
        except pymysql.err.IntegrityError as erro:
            raise SiteRepetido() from erro

    def atualizar(self, ctx: AuditContext, site_id: int, dados: dict) -> bool:
        try:
            with get_cursor() as cur:
                antes = _obter(cur, site_id)
                if antes is None:
                    return False
                cur.execute(
                    "UPDATE sites SET nome = %(nome)s, url = %(url)s, ativo = %(ativo)s WHERE id = %(id)s",
                    {**dados, "id": site_id},
                )
                # Outro endereço é outro site: as visitas antigas não falam dele.
                if antes["url"] != dados["url"]:
                    cur.execute("DELETE FROM site_verificacoes WHERE site_id = %s", (site_id,))
                audit.record(ctx, "site", site_id, "editar", antes=antes, depois=dados, cur=cur)
                return True
        except pymysql.err.IntegrityError as erro:
            raise SiteRepetido() from erro

    def apagar(self, ctx: AuditContext, site_id: int) -> bool:
        with get_cursor() as cur:
            antes = _obter(cur, site_id)
            if antes is None:
                return False
            cur.execute("DELETE FROM sites WHERE id = %s", (site_id,))
            audit.record(ctx, "site", site_id, "apagar", antes=antes, cur=cur)
            return True

    def gravar_visitas(self, visitas: list[dict]) -> None:
        """Ignora a visita de site apagado enquanto ela acontecia."""
        with get_cursor() as cur:
            for v in visitas:
                cur.execute(
                    "INSERT INTO site_verificacoes (site_id, verificado_em, ok, http_status, tempo_ms, erro) "
                    "SELECT id, %(verificado_em)s, %(ok)s, %(http_status)s, %(tempo_ms)s, %(erro)s "
                    "FROM sites WHERE id = %(site_id)s AND url = %(url)s",
                    v,
                )

    def apagar_visitas_antes_de(self, limite: datetime) -> int:
        with get_cursor() as cur:
            return cur.execute("DELETE FROM site_verificacoes WHERE verificado_em < %s", (limite,))

    def visitas_desde(self, inicio: datetime) -> list[dict]:
        """Da mais antiga à mais nova."""
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT site_id, verificado_em, ok, http_status, tempo_ms, erro "
                "FROM site_verificacoes WHERE verificado_em >= %s ORDER BY verificado_em, id",
                (inicio,),
            )
            return list(cur.fetchall())
