"""O que o Zabbix não sabe dos links: operadora, contato e endereço (migração 1800) e quais a TI tirou da lista (1801)."""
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

    def fora_da_lista(self) -> list[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT link_id AS id, nome FROM links_fora_da_lista ORDER BY nome")
            return list(cur.fetchall())

    def tirar_da_lista(self, ctx: AuditContext, link_id: str, nome: str) -> None:
        with get_cursor() as cur:
            if cur.execute(
                "INSERT IGNORE INTO links_fora_da_lista (link_id, nome, tirado_por) VALUES (%s, %s, %s)",
                (link_id, nome[:150], ctx.username or "sistema"),
            ):
                audit.record(ctx, "link_internet", link_id, "tirar_da_lista", depois={"nome": nome}, cur=cur)

    def devolver_a_lista(self, ctx: AuditContext, link_id: str) -> bool:
        with get_cursor() as cur:
            if not cur.execute("DELETE FROM links_fora_da_lista WHERE link_id = %s", (link_id,)):
                return False
            audit.record(ctx, "link_internet", link_id, "devolver_a_lista", cur=cur)
            return True
