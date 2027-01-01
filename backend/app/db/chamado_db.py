"""Chamados da TI. Datas em horário de Brasília, como nos termos e acessos."""
import re
from datetime import datetime, time, timedelta
from typing import Optional

from app.core.expediente import Expediente, prazo
from app.core.tempo import agora_local
from app.db.database_mysql import get_cursor
from app.schemas.chamados import STATUS_ABERTOS, STATUS_ATIVOS, STATUS_ENCERRADOS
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
# Prioridade → horas e se conta também à noite e no fim de semana
_PRAZOS_PADRAO = {"urgente": (4, True), "alta": (8, False), "normal": (24, False), "baixa": (40, False)}
_EXPEDIENTE_PADRAO = {"inicio": "08:00", "fim": "18:00", "dias": "12345", "avisar_antes_min": 60}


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


def _ler_prazos(cur) -> dict:
    """O que o Gestor cadastrou; no que ele nunca mexeu, vale o padrão."""
    cur.execute("SELECT prioridade, horas, corrido FROM chamado_prazos")
    trocados = {linha["prioridade"]: (linha["horas"], bool(linha["corrido"])) for linha in cur.fetchall()}
    prazos = [
        {"prioridade": prioridade, "horas": horas, "corrido": corrido}
        for prioridade, (horas, corrido) in {**_PRAZOS_PADRAO, **trocados}.items()
    ]
    cur.execute("SELECT inicio, fim, dias, avisar_antes_min FROM chamado_expediente WHERE id = 1")
    linha = cur.fetchone() or _EXPEDIENTE_PADRAO
    return {
        "prazos": prazos,
        "expediente": {"inicio": linha["inicio"], "fim": linha["fim"], "dias": [int(d) for d in linha["dias"]]},
        "avisar_antes_min": linha["avisar_antes_min"],
    }


def _paradas(cur, chamado_id: int, agora: datetime) -> list[tuple[datetime, datetime]]:
    """Quando o chamado ficou aguardando ou encerrado: nesse tempo o relógio não anda."""
    cur.execute(
        "SELECT para_status, ocorrido_em FROM chamado_andamentos "
        "WHERE chamado_id = %s AND para_status IS NOT NULL ORDER BY id",
        (chamado_id,),
    )
    paradas, parou_em = [], None
    for passo in cur.fetchall():
        if passo["para_status"] not in STATUS_ATIVOS:
            parou_em = parou_em or passo["ocorrido_em"]
        elif parou_em:
            paradas.append((parou_em, passo["ocorrido_em"]))
            parou_em = None
    return [*paradas, (parou_em, agora)] if parou_em else paradas


def _calcular_prazo(regras: dict, prioridade: str, aberto_em: datetime, paradas=()) -> datetime:
    regra = next(p for p in regras["prazos"] if p["prioridade"] == prioridade)
    quando = regras["expediente"]
    expediente = None if regra["corrido"] else Expediente(
        time.fromisoformat(quando["inicio"]), time.fromisoformat(quando["fim"]), frozenset(quando["dias"])
    )
    return prazo(aberto_em, regra["horas"], expediente, paradas)


def _mudar_prazo(cur, regras: dict, chamado: dict, prioridade: str, agora: datetime) -> None:
    """Refaz a conta desde a abertura. Prazo novo volta a avisar antes de vencer."""
    novo = _calcular_prazo(regras, prioridade, chamado["aberto_em"], _paradas(cur, chamado["id"], agora))
    if novo != chamado["prazo_em"]:
        cur.execute("UPDATE chamados SET prazo_em = %s, prazo_avisado_em = NULL WHERE id = %s", (novo, chamado["id"]))


def _com_atraso(chamado: dict, agora: datetime) -> dict:
    fim = chamado["encerrado_em"] or agora
    atrasado = chamado["status"] != "aguardando" and chamado["prazo_em"] is not None and chamado["prazo_em"] < fim
    return {**chamado, "atrasado": atrasado}


class ChamadoDBManager:
    def obter(self, chamado_id: int) -> Optional[dict]:
        with get_cursor(commit=False) as cur:
            cur.execute(f"{_SELECT} WHERE ch.id = %s", (chamado_id,))
            chamado = cur.fetchone()
            if chamado is None:
                return None
            cur.execute(
                "SELECT id, texto, para_status, por_usuario, ocorrido_em, interno, pelo_colaborador FROM chamado_andamentos "
                "WHERE chamado_id = %s ORDER BY id",
                (chamado_id,),
            )
            return {**_com_atraso(chamado, agora_local()), "andamentos": list(cur.fetchall())}

    def listar(
        self,
        *,
        situacao: str = "abertos",
        responsavel: Optional[str] = None,
        categoria: Optional[str] = None,
        colaborador_id: Optional[int] = None,
        item_id: Optional[int] = None,
        origem: Optional[str] = None,
        busca: Optional[str] = None,
        limit: int = 25,
        offset: int = 0,
    ) -> tuple[list[dict], int]:
        """Abertos: do mais urgente ao mais antigo. Encerrados e todos: do mais recente ao mais antigo."""
        condicoes: list[str] = []
        params: list = []
        agora = agora_local()
        grupo = {"abertos": STATUS_ABERTOS, "encerrados": STATUS_ENCERRADOS, "atrasados": STATUS_ATIVOS}.get(situacao)
        if situacao == "atrasados":
            condicoes.append("ch.prazo_em < %s")
            params.append(agora)
        if grupo:
            condicoes.append(f"ch.status IN ({', '.join(['%s'] * len(grupo))})")
            params += grupo
        for coluna, valor in (
            ("responsavel", responsavel), ("categoria", categoria),
            ("colaborador_id", colaborador_id), ("item_id", item_id), ("origem", origem),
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
            if situacao in ("abertos", "atrasados")
            else "COALESCE(ch.encerrado_em, ch.aberto_em) DESC, ch.id DESC"
        )
        with get_cursor(commit=False) as cur:
            cur.execute(
                f"SELECT COUNT(*) AS total FROM chamados ch LEFT JOIN colaboradores c ON c.id = ch.colaborador_id{where}",
                params,
            )
            total = cur.fetchone()["total"]
            cur.execute(f"{_SELECT}{where} ORDER BY {ordem} LIMIT %s OFFSET %s", [*params, limit, offset])
            return [_com_atraso(linha, agora) for linha in cur.fetchall()], total

    def resumo(self) -> dict:
        agora = agora_local()
        desde = agora - _JANELA_RESUMO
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
                f"SELECT COUNT(*) AS atrasados FROM chamados WHERE prazo_em < %s AND status IN ({', '.join(['%s'] * len(STATUS_ATIVOS))})",
                (agora, *STATUS_ATIVOS),
            )
            resumo.update(cur.fetchone())
            cur.execute(
                "SELECT COUNT(*) AS total, AVG(TIMESTAMPDIFF(MINUTE, aberto_em, encerrado_em)) AS minutos, "
                "100 * AVG(encerrado_em <= prazo_em) AS no_prazo "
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
            "no_prazo_pct": None if resolvidos["no_prazo"] is None else round(float(resolvidos["no_prazo"])),
            "por_categoria": por_categoria,
        }

    # ---------- prazos ----------

    def prazos(self) -> dict:
        with get_cursor(commit=False) as cur:
            return _ler_prazos(cur)

    def salvar_prazos(self, ctx: AuditContext, novos: dict) -> dict:
        """Vale para os próximos e para os que estão em aberto."""
        agora, quando = agora_local(), novos["expediente"]
        with get_cursor() as cur:
            antes = _ler_prazos(cur)
            for p in novos["prazos"]:
                cur.execute(
                    "REPLACE INTO chamado_prazos (prioridade, horas, corrido) VALUES (%s, %s, %s)",
                    (p["prioridade"], p["horas"], p["corrido"]),
                )
            cur.execute(
                "REPLACE INTO chamado_expediente (id, inicio, fim, dias, avisar_antes_min) VALUES (1, %s, %s, %s, %s)",
                (quando["inicio"], quando["fim"], "".join(map(str, quando["dias"])), novos["avisar_antes_min"]),
            )
            regras = _ler_prazos(cur)
            self._refazer(cur, regras, agora)
            audit.record(ctx, "chamado_prazos", 1, "editar", antes=antes, depois=regras, cur=cur)
            return regras

    def preencher_prazos(self) -> None:
        """Chamado aberto antes de existir prazo ganha o dele."""
        with get_cursor() as cur:
            self._refazer(cur, _ler_prazos(cur), agora_local(), so_sem_prazo=True)

    @staticmethod
    def _refazer(cur, regras: dict, agora: datetime, *, so_sem_prazo: bool = False) -> None:
        cur.execute(
            "SELECT id, prioridade, aberto_em, prazo_em FROM chamados "
            f"WHERE status IN ({', '.join(['%s'] * len(STATUS_ABERTOS))}){' AND prazo_em IS NULL' if so_sem_prazo else ''} FOR UPDATE",
            STATUS_ABERTOS,
        )
        for chamado in cur.fetchall():
            _mudar_prazo(cur, regras, chamado, chamado["prioridade"], agora)

    def vencendo(self, ate: datetime) -> list[dict]:
        """Em atendimento, com prazo até `ate` e sem aviso ainda, com o e-mail de quem cuida."""
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT ch.id, ch.titulo, ch.prazo_em, us.email FROM chamados ch "
                "LEFT JOIN usuarios us ON us.username = ch.responsavel "
                f"WHERE ch.status IN ({', '.join(['%s'] * len(STATUS_ATIVOS))}) "
                "AND ch.prazo_em <= %s AND ch.prazo_avisado_em IS NULL ORDER BY ch.prazo_em, ch.id",
                (*STATUS_ATIVOS, ate),
            )
            return list(cur.fetchall())

    def marcar_avisados(self, ids: list[int], agora: datetime) -> None:
        with get_cursor() as cur:
            cur.execute(
                f"UPDATE chamados SET prazo_avisado_em = %s WHERE id IN ({', '.join(['%s'] * len(ids))})", (agora, *ids)
            )

    def emails_da_ti(self, chamado_id: int) -> list[str]:
        """Quem cuida do chamado; sem responsável (ou sem e-mail na conta), os e-mails dos alertas."""
        with get_cursor(commit=False) as cur:
            cur.execute(
                "SELECT us.email FROM chamados ch JOIN usuarios us ON us.username = ch.responsavel "
                "WHERE ch.id = %s AND us.email IS NOT NULL",
                (chamado_id,),
            )
            responsavel = cur.fetchone()
            if responsavel:
                return [responsavel["email"]]
            cur.execute("SELECT email FROM alerta_destinatarios ORDER BY email")
            return [linha["email"] for linha in cur.fetchall()]

    def criar(self, ctx: AuditContext, dados: dict) -> int:
        agora = agora_local()
        with get_cursor() as cur:
            _exigir_vinculos(cur, dados)
            if dados.get("unidade_id") is None and dados.get("colaborador_id") is not None:
                cur.execute("SELECT unidade_id FROM colaboradores WHERE id = %s", (dados["colaborador_id"],))
                dados = {**dados, "unidade_id": cur.fetchone()["unidade_id"]}
            linha = {
                **dados, "aberto_por": ctx.username, "aberto_em": agora, "atualizado_em": agora,
                "prazo_em": _calcular_prazo(_ler_prazos(cur), dados.get("prioridade", "normal"), agora),
            }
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
            agora = agora_local()
            sets = ", ".join(f"{campo} = %s" for campo in dados)
            cur.execute(
                f"UPDATE chamados SET {sets}, atualizado_em = %s WHERE id = %s",
                [*dados.values(), agora, chamado_id],
            )
            if antes["status"] in STATUS_ABERTOS and dados.get("prioridade", antes["prioridade"]) != antes["prioridade"]:
                _mudar_prazo(cur, _ler_prazos(cur), antes, dados["prioridade"], agora)
            audit.record(
                ctx, "chamado", chamado_id, "editar", antes={k: antes[k] for k in dados}, depois=dados, cur=cur
            )
            return True

    def andar(
        self,
        ctx: AuditContext,
        chamado_id: int,
        *,
        texto: Optional[str],
        para_status: Optional[str],
        assumir: bool,
        interno: bool = False,
        pelo_colaborador: bool = False,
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
            if para_status:
                # Antes de gravar o passo: a parada que termina agora ainda está aberta no histórico.
                _mudar_prazo(cur, _ler_prazos(cur), antes, antes["prioridade"], agora)
            if texto or para_status:
                cur.execute(
                    "INSERT INTO chamado_andamentos "
                    "(chamado_id, texto, para_status, por_usuario, ocorrido_em, interno, pelo_colaborador) "
                    "VALUES (%s, %s, %s, %s, %s, %s, %s)",
                    (chamado_id, texto, para_status, ctx.username, agora, interno, pelo_colaborador),
                )
            audit.record(
                ctx, "chamado", chamado_id, "andamento",
                antes={k: antes[k] for k in mudancas}, depois={**mudancas, "comentario": bool(texto)}, cur=cur,
            )
            return True
