"""Sites acompanhados e as visitas feitas a eles. Datas em UTC, passadas pelo Python."""
from datetime import date, datetime
from typing import Optional

import pymysql

from app.db.database_mysql import get_cursor
from app.services import audit
from app.services.audit import AuditContext

_CAMPOS = "id, nome, url, ativo, aviso, certificado_ate, dominio_ate"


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
                    cur.execute(
                        "UPDATE sites SET aviso = NULL, certificado_ate = NULL, dominio_ate = NULL, "
                        "dominio_verificado_em = NULL WHERE id = %s",
                        (site_id,),
                    )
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
        """Ignora a visita de site apagado enquanto ela acontecia. A que a rede barrou só deixa o aviso."""
        with get_cursor() as cur:
            for v in visitas:
                cur.execute(
                    "UPDATE sites SET aviso = %(aviso)s WHERE id = %(site_id)s AND url = %(url)s "
                    "AND NOT aviso <=> %(aviso)s",
                    v,
                )
                if v["aviso"]:
                    continue
                if v["certificado_ate"]:
                    cur.execute(
                        "UPDATE sites SET certificado_ate = %(certificado_ate)s WHERE id = %(site_id)s AND url = %(url)s",
                        v,
                    )
                cur.execute(
                    "INSERT INTO site_verificacoes (site_id, verificado_em, ok, http_status, tempo_ms, erro) "
                    "SELECT id, %(verificado_em)s, %(ok)s, %(http_status)s, %(tempo_ms)s, %(erro)s "
                    "FROM sites WHERE id = %(site_id)s AND url = %(url)s",
                    v,
                )

    def sem_dominio_conferido(self, desde: datetime) -> list[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT id, url FROM sites WHERE ativo = 1 "
                "AND (dominio_verificado_em IS NULL OR dominio_verificado_em < %s) ORDER BY id",
                (desde,),
            )
            return list(cur.fetchall())

    def gravar_dominio(self, ids: list[int], validade: Optional[date], momento: datetime) -> None:
        with get_cursor() as cur:
            cur.execute(
                "UPDATE sites SET dominio_ate = %s, dominio_verificado_em = %s "
                f"WHERE id IN ({', '.join(['%s'] * len(ids))})",
                (validade, momento, *ids),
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

    def falhas_desde(self, inicio: datetime, site_id: Optional[int] = None) -> list[dict]:
        """As falhas e a primeira visita depois de cada sequência delas: o que basta para achar as quedas."""
        so_dele = "AND site_id = %(site_id)s" if site_id else ""
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT site_id, verificado_em, ok, erro FROM ("
                "SELECT id, site_id, verificado_em, ok, erro, "
                "LAG(ok) OVER (PARTITION BY site_id ORDER BY verificado_em, id) AS anterior "
                f"FROM site_verificacoes WHERE verificado_em >= %(inicio)s {so_dele}"
                ") v WHERE ok = 0 OR anterior = 0 ORDER BY verificado_em, id",
                {"inicio": inicio, "site_id": site_id},
            )
            return list(cur.fetchall())

    def pontos(self, site_id: int, inicio: datetime, passo: int) -> list[dict]:
        """Visitas somadas a cada `passo` segundos; só os trechos com visita."""
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT TIMESTAMPDIFF(SECOND, %(inicio)s, verificado_em) DIV %(passo)s AS ponto, "
                "COUNT(*) AS visitas, CAST(SUM(ok = 0) AS SIGNED) AS falhas, "
                "COUNT(IF(ok, tempo_ms, NULL)) AS respostas, CAST(SUM(IF(ok, tempo_ms, NULL)) AS SIGNED) AS soma, "
                "CAST(AVG(IF(ok, tempo_ms, NULL)) AS DOUBLE) AS media, MIN(IF(ok, tempo_ms, NULL)) AS menor, "
                "MAX(IF(ok, tempo_ms, NULL)) AS maior, MIN(verificado_em) AS primeira "
                "FROM site_verificacoes WHERE site_id = %(site_id)s AND verificado_em >= %(inicio)s GROUP BY ponto",
                {"site_id": site_id, "inicio": inicio, "passo": passo},
            )
            return list(cur.fetchall())
