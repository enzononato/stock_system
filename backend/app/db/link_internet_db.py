"""Operadora, contato e endereço dos links de internet (tabela `links_internet`, migração 1800)."""
from app.db.database_mysql import get_cursor
from app.services import audit
from app.services.audit import AuditContext

CAMPOS = ("operadora", "contato", "endereco")


class LinkInternetDBManager:
    def todos(self) -> dict[str, dict]:
        """`{id do link no Zabbix: dados}`."""
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT link_id, operadora, contato, endereco FROM links_internet")
            return {linha["link_id"]: {c: linha[c] for c in CAMPOS} for linha in cur.fetchall()}

    def definir(self, ctx: AuditContext, link_id: str, dados: dict) -> None:
        """Grava os dados do link; tudo em branco apaga."""
        with get_cursor() as cur:
            cur.execute("SELECT operadora, contato, endereco FROM links_internet WHERE link_id = %s FOR UPDATE", (link_id,))
            antes = cur.fetchone() or dict.fromkeys(CAMPOS)
            if all(antes[c] == dados[c] for c in CAMPOS):
                return
            if any(dados[c] for c in CAMPOS):
                cur.execute(
                    "INSERT INTO links_internet (link_id, operadora, contato, endereco, atualizado_por) "
                    "VALUES (%s, %s, %s, %s, %s) "
                    "ON DUPLICATE KEY UPDATE operadora = VALUES(operadora), contato = VALUES(contato), "
                    "endereco = VALUES(endereco), atualizado_por = VALUES(atualizado_por)",
                    (link_id, *(dados[c] for c in CAMPOS), ctx.username or "sistema"),
                )
            else:
                cur.execute("DELETE FROM links_internet WHERE link_id = %s", (link_id,))
            audit.record(ctx, "link_internet", link_id, "editar", antes=dict(antes), depois=dados, cur=cur)
