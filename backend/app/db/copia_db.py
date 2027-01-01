"""Registro das cópias de segurança. Datas em horário de Brasília."""
from datetime import timedelta
from typing import Optional

from app.core.tempo import agora_local
from app.db.database_mysql import get_cursor

# Cópia que não terminou neste tempo morreu no meio (o servidor reiniciou, por exemplo).
ABANDONADA = timedelta(hours=3)
MSG_INTERROMPIDA = "A cópia foi interrompida antes de terminar."


class CopiaDBManager:
    def iniciar(self, pedida_por: Optional[str]) -> Optional[int]:
        """Abre o registro da cópia. None = já há uma em andamento."""
        agora = agora_local()
        with get_cursor() as cur:
            # A trava vale para os dois processos da API e para o botão da tela.
            cur.execute("SELECT GET_LOCK(CONCAT('copia_iniciar:', DATABASE()), 10) AS ok")
            try:
                cur.execute(
                    "UPDATE copias_seguranca SET status = 'erro', erro = %s, terminada_em = %s "
                    "WHERE status = 'em_andamento' AND iniciada_em < %s",
                    (MSG_INTERROMPIDA, agora, agora - ABANDONADA),
                )
                cur.execute("SELECT 1 FROM copias_seguranca WHERE status = 'em_andamento' LIMIT 1")
                if cur.fetchone():
                    return None
                cur.execute(
                    "INSERT INTO copias_seguranca (iniciada_em, pedida_por) VALUES (%s, %s)", (agora, pedida_por)
                )
                novo = cur.lastrowid
                cur.connection.commit()
                return novo
            finally:
                cur.execute("SELECT RELEASE_LOCK(CONCAT('copia_iniciar:', DATABASE()))")

    def terminar(self, copia_id: int, **dados) -> None:
        dados["terminada_em"] = agora_local()
        sets = ", ".join(f"{campo} = %s" for campo in dados)
        with get_cursor() as cur:
            cur.execute(f"UPDATE copias_seguranca SET {sets} WHERE id = %s", [*dados.values(), copia_id])

    def listar(self, limite: int = 30) -> list[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT * FROM copias_seguranca ORDER BY id DESC LIMIT %s", (limite,))
            return list(cur.fetchall())

    def obter(self, copia_id: int) -> Optional[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT * FROM copias_seguranca WHERE id = %s", (copia_id,))
            return cur.fetchone()

    def ultima_boa(self) -> Optional[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT * FROM copias_seguranca WHERE status = 'ok' ORDER BY id DESC LIMIT 1")
            return cur.fetchone()

    def guardadas(self) -> list[dict]:
        """As cópias que ainda têm arquivo no servidor, da mais nova para a mais antiga."""
        with get_cursor(commit=False) as cur:
            cur.execute("SELECT id, arquivo FROM copias_seguranca WHERE arquivo IS NOT NULL ORDER BY id DESC")
            return list(cur.fetchall())

    def esquecer_arquivo(self, copia_id: int) -> None:
        with get_cursor() as cur:
            cur.execute("UPDATE copias_seguranca SET arquivo = NULL WHERE id = %s", (copia_id,))
