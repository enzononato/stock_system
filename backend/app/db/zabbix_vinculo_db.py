"""Liga os nomes de máquina do Zabbix aos equipamentos cadastrados (campo Host)."""
from typing import Optional

from app.db.database_mysql import get_cursor


def nome_curto(host: Optional[str]) -> str:
    """`jz-1500.revalle.local ` → `JZ-1500`."""
    return (host or "").strip().split(".")[0].upper()


def itens_por_host() -> dict[str, dict]:
    """`{HOST: {id, colaborador, revenda}}` dos equipamentos ativos. Host repetido fica de fora:
    não dá para saber qual dos cadastros é a máquina."""
    with get_cursor(commit=False) as cur:
        cur.execute(
            "SELECT i.id, i.host, i.revenda, COALESCE(c.nome, i.assigned_to) AS colaborador "
            "FROM items i LEFT JOIN colaboradores c ON c.id = i.colaborador_id "
            "WHERE i.is_active = 1 AND i.host IS NOT NULL AND i.host <> ''"
        )
        linhas = cur.fetchall()
    achados: dict[str, list[dict]] = {}
    for linha in linhas:
        achados.setdefault(nome_curto(linha["host"]), []).append(
            {"id": linha["id"], "colaborador": linha["colaborador"] or None, "revenda": linha["revenda"]}
        )
    return {host: itens[0] for host, itens in achados.items() if host and len(itens) == 1}


def itens_para_conferir(tipos: list[str]) -> list[dict]:
    """Equipamentos ativos desses tipos, com o que a conferência compara e mostra."""
    marcas = ", ".join(["%s"] * len(tipos))
    with get_cursor(commit=False) as cur:
        cur.execute(
            "SELECT i.id, i.tipo, i.brand, i.model, i.host, i.ip, i.revenda, i.status, "
            "COALESCE(c.nome, i.assigned_to) AS colaborador "
            "FROM items i LEFT JOIN colaboradores c ON c.id = i.colaborador_id "
            f"WHERE i.is_active = 1 AND i.tipo IN ({marcas}) ORDER BY i.id",
            tuple(tipos),
        )
        return list(cur.fetchall())
