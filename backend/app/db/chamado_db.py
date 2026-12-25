"""Chamados da TI. Datas em horário de Brasília, como nos termos e acessos."""
import re
from datetime import timedelta
from typing import Optional

from app.core.tempo import agora_local
from app.db.database_mysql import get_cursor
from app.schemas.chamados import STATUS_ABERTOS, STATUS_ENCERRADOS
from app.services import audit
from app.services.audit import AuditContext

_SELECT = (
    "SELECT ch.*, c.nome AS colaborador_nome, u.nome AS unidade_nome, "
    "NULLIF(TRIM(CONCAT_WS(' ', i.tipo, i.brand, i.model)), '') AS item_descricao "
    "FROM chamados ch "
    "LEFT JOIN colaboradores c ON c.id = ch.colaborador_id "
    "LEFT JOIN items i ON i.id = ch.item_id "
    "LEFT JOIN unidades u ON u.id = ch.unidade_id"
)
_VINCULOS = {
    "colaborador_id": ("colaboradores", "Colaborador não encontrado."),
    "item_id": ("items", "Equipamento não encontrado."),
    "unidade_id": ("unidades", "Unidade não encontrada."),
}
_JANELA_RESUMO = timedelta(days=30)


class VinculoInvalido(ValueError):
    """Pessoa, equipamento ou unidade que não existe."""


def _escapar_like(texto: str) -> str:
    return texto.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")


def _exigir_vinculos(cur, dados: dict) -> None:
    for campo, (tabela, mensagem) in _VINCULOS.items():
        if dados.get(campo) is not None:
            cur.execute(f"SELECT 1 AS ok FROM {tabela} WHERE id = %s", (dados[campo],))
            if cur.fetchone() is None:
                raise VinculoInvalido(mensagem)


def _travar(cur, chamado_id: int) -> Optional[dict]:
    cur.execute("SELECT * FROM chamados WHERE id = %s FOR UPDATE", (chamado_id,))
    return cur.fetchone()


class ChamadoDBManager:
    def obter(self, chamado_id: int) -> Optional[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute(f"{_SELECT} WHERE ch.id = %s", (chamado_id,))
            chamado = cur.fetchone()
            if chamado is None:
                return None
            cur.execute(
                "SELECT id, texto, para_status, por_usuario, ocorrido_em FROM chamado_andamentos "
                "WHERE chamado_id = %s ORDER BY id",
                (chamado_id,),
            )
            return {**chamado, "andamentos": list(cur.fetchall())}

    def listar(
        self,
        *,
        situacao: str = "abertos",
        responsavel: Optional[str] = None,
        categoria: Optional[str] = None,
        colaborador_id: Optional[int] = None,
        item_id: Optional[int] = None,
        busca: Optional[str] = None,
        limit: int = 25,
        offset: int = 0,
    ) -> tuple[list[dict], int]:
        """Abertos: do mais urgente ao mais antigo. Encerrados e todos: do mais recente ao mais antigo."""
        condicoes: list[str] = []
        params: list = []
        grupo = {"abertos": STATUS_ABERTOS, "encerrados": STATUS_ENCERRADOS}.get(situacao)
        if grupo:
            condicoes.append(f"ch.status IN ({', '.join(['%s'] * len(grupo))})")
            params += grupo
        for coluna, valor in (
            ("responsavel", responsavel), ("categoria", categoria),
            ("colaborador_id", colaborador_id), ("item_id", item_id),
        ):
            if valor is not None:
                condicoes.append(f"ch.{coluna} = %s")
                params.append(valor)
        termo = (busca or "").strip()
        if termo:
            padrao = f"%{_escapar_like(termo)}%"
            alternativas = ["ch.titulo LIKE %s", "c.nome LIKE %s"]
            params += [padrao, padrao]
            numero = re.fullmatch(r"#?(\d{1,9})", termo)
            if numero:
                alternativas.append("ch.id = %s")
                params.append(int(numero.group(1)))
            condicoes.append(f"({' OR '.join(alternativas)})")
        where = f" WHERE {' AND '.join(condicoes)}" if condicoes else ""
        ordem = (
            "FIELD(ch.prioridade, 'urgente', 'alta', 'normal', 'baixa'), ch.aberto_em, ch.id"
            if situacao == "abertos"
            else "COALESCE(ch.encerrado_em, ch.aberto_em) DESC, ch.id DESC"
        )
        with get_cursor(commit=False) as cur:
            cur.execute(
                f"SELECT COUNT(*) AS total FROM chamados ch LEFT JOIN colaboradores c ON c.id = ch.colaborador_id{where}",
                params,
            )
            total = cur.fetchone()["total"]
            cur.execute(f"{_SELECT}{where} ORDER BY {ordem} LIMIT %s OFFSET %s", [*params, limit, offset])
            return list(cur.fetchall()), total

    def resumo(self) -> dict:
        desde = agora_local() - _JANELA_RESUMO
        abertos = ", ".join(["%s"] * len(STATUS_ABERTOS))
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT COUNT(*) AS abertos, COALESCE(SUM(prioridade = 'urgente'), 0) AS urgentes, "
                "COALESCE(SUM(responsavel IS NULL), 0) AS sem_responsavel "
                f"FROM chamados WHERE status IN ({abertos})",
                STATUS_ABERTOS,
            )
            resumo = dict(cur.fetchone())
            cur.execute(
                "SELECT COUNT(*) AS total, AVG(TIMESTAMPDIFF(MINUTE, aberto_em, encerrado_em)) AS minutos "
                "FROM chamados WHERE status = 'resolvido' AND encerrado_em >= %s",
                (desde,),
            )
            resolvidos = cur.fetchone()
            cur.execute(
                "SELECT categoria, COUNT(*) AS total FROM chamados WHERE aberto_em >= %s "
                "GROUP BY categoria ORDER BY total DESC, CAST(categoria AS CHAR)",
                (desde,),
            )
            por_categoria = list(cur.fetchall())
        minutos = resolvidos["minutos"]
        return {
            **resumo,
            "resolvidos_30d": resolvidos["total"],
            "tempo_medio_horas": None if minutos is None else round(float(minutos) / 60, 1),
            "por_categoria": por_categoria,
        }

    def criar(self, ctx: AuditContext, dados: dict) -> int:
        agora = agora_local()
        with get_cursor() as cur:
            _exigir_vinculos(cur, dados)
            if dados.get("unidade_id") is None and dados.get("colaborador_id") is not None:
                cur.execute("SELECT unidade_id FROM colaboradores WHERE id = %s", (dados["colaborador_id"],))
                dados = {**dados, "unidade_id": cur.fetchone()["unidade_id"]}
            linha = {**dados, "aberto_por": ctx.username, "aberto_em": agora, "atualizado_em": agora}
            cur.execute(
                f"INSERT INTO chamados ({', '.join(linha)}) VALUES ({', '.join(['%s'] * len(linha))})",
                list(linha.values()),
            )
            chamado_id = cur.lastrowid
            audit.record(ctx, "chamado", chamado_id, "criar", depois=dados, cur=cur)
            return chamado_id

    def atualizar(self, ctx: AuditContext, chamado_id: int, dados: dict) -> bool:
        with get_cursor() as cur:
            antes = _travar(cur, chamado_id)
            if antes is None:
                return False
            _exigir_vinculos(cur, dados)
            sets = ", ".join(f"{campo} = %s" for campo in dados)
            cur.execute(
                f"UPDATE chamados SET {sets}, atualizado_em = %s WHERE id = %s",
                [*dados.values(), agora_local(), chamado_id],
            )
            audit.record(
                ctx, "chamado", chamado_id, "editar", antes={k: antes[k] for k in dados}, depois=dados, cur=cur
            )
            return True

    def andar(
        self, ctx: AuditContext, chamado_id: int, *, texto: Optional[str], para_status: Optional[str], assumir: bool
    ) -> bool:
        """Comentário e, se pedido, mudança de situação e de responsável, tudo junto."""
        agora = agora_local()
        with get_cursor() as cur:
            antes = _travar(cur, chamado_id)
            if antes is None:
                return False
            mudancas: dict = {}
            if assumir:
                mudancas["responsavel"] = ctx.username
                # Quem assume começou a atender.
                if para_status is None and antes["status"] == "aberto":
                    para_status = "em_atendimento"
            if para_status is not None and para_status != antes["status"]:
                encerra = para_status in STATUS_ENCERRADOS
                mudancas.update(
                    status=para_status,
                    encerrado_por=ctx.username if encerra else None,
                    encerrado_em=agora if encerra else None,
                    solucao=texto if para_status == "resolvido" else None,
                )
                if para_status == "resolvido" and antes["responsavel"] is None:
                    mudancas["responsavel"] = ctx.username
            else:
                para_status = None
            mudancas = {k: v for k, v in mudancas.items() if antes[k] != v}
            sets = "".join(f"{campo} = %s, " for campo in mudancas)
            cur.execute(
                f"UPDATE chamados SET {sets}atualizado_em = %s WHERE id = %s",
                [*mudancas.values(), agora, chamado_id],
            )
            if texto or para_status:
                cur.execute(
                    "INSERT INTO chamado_andamentos (chamado_id, texto, para_status, por_usuario, ocorrido_em) "
                    "VALUES (%s, %s, %s, %s, %s)",
                    (chamado_id, texto, para_status, ctx.username, agora),
                )
            audit.record(
                ctx, "chamado", chamado_id, "andamento",
                antes={k: antes[k] for k in mudancas}, depois={**mudancas, "comentario": bool(texto)}, cur=cur,
            )
            return True
