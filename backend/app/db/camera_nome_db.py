"""Nomes das câmeras trocados pela equipe (tabela `camera_nomes`, migração 1102)."""
from typing import Optional

from app.db.database_mysql import get_cursor
from app.services import audit
from app.services.audit import AuditContext


class CameraNomeDBManager:
    def todos(self) -> dict[str, str]:
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT camera_id, nome FROM camera_nomes")
            return {linha["camera_id"]: linha["nome"] for linha in cur.fetchall()}

    def definir(self, ctx: AuditContext, camera_id: str, nome: Optional[str]) -> None:
        """Grava o nome; `None` apaga e a câmera volta ao nome que vem da ponte."""
        with get_cursor() as cur:
            cur.execute("SELECT nome FROM camera_nomes WHERE camera_id = %s FOR UPDATE", (camera_id,))
            linha = cur.fetchone()
            antes = linha["nome"] if linha else None
            if antes == nome:
                return
            if nome is None:
                cur.execute("DELETE FROM camera_nomes WHERE camera_id = %s", (camera_id,))
            else:
                cur.execute(
                    "INSERT INTO camera_nomes (camera_id, nome, atualizado_por) VALUES (%s, %s, %s) "
                    "ON DUPLICATE KEY UPDATE nome = VALUES(nome), atualizado_por = VALUES(atualizado_por)",
                    (camera_id, nome, ctx.username or "sistema"),
                )
            audit.record(ctx, "camera", camera_id, "renomear", antes={"nome": antes}, depois={"nome": nome}, cur=cur)
