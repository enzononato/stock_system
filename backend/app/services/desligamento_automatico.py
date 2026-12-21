"""Abre sozinho o evento de desligamento de quem saiu há pouco e ainda está com equipamento
ou acesso ativo, para o painel cobrar a devolução e a desativação dos acessos.

Roda depois de cada sincronização de colaboradores no modo `api`. Os candidatos são:

- quem passou a desligado nesta execução (`desligados`, vindo de `ResumoSync.desligados_agora`);
- e, a cada execução (passe de recuperação), todo colaborador `origem='rh'` já `desligado` no
  cadastro cuja demissão na fonte (`demissoes_por_cpf`, da mesma leitura) está na janela. Assim
  quem não teve o evento aberto antes (falha, deadlock, outro evento aberto na hora) recebe o
  evento na execução seguinte.

Para os dois grupos valem as mesmas regras: demissão entre hoje e `COLABORADORES_DESLIGAMENTO_DIAS`
dias atrás, equipamento ou acesso ativo, e nenhum evento `desligamento` (qualquer status) aberto
no dia da demissão ou depois. Evento cancelado ou concluído por um técnico conta: não reabre.

`acesso_eventos.aberto_em` é gravado com o relógio do servidor (`datetime.now()`, sem fuso), que
em produção está em Brasília (`TZ=America/Sao_Paulo`). A comparação é por DIA:
`aberto_em.date() >= demissao`. Se o servidor estivesse em UTC o dia gravado só poderia ser igual
ou posterior ao de Brasília, o que, no máximo, considera "já aberto" um evento aberto na véspera
da demissão depois das 21h (nunca abre um evento a mais).
"""
import logging
from datetime import date, datetime

from app.core import config as _config
from app.core.tempo import FUSO_BRASILIA
from app.db.acesso_db import MSG_DEADLOCK, AcessoDBManager, Conflito
from app.db.acesso_evento_db import AcessoEventoDBManager
from app.db.database_mysql import get_cursor
from app.services.audit import AuditContext

logger = logging.getLogger(__name__)

_LOTE = 500


def _hoje_em_brasilia() -> date:
    return datetime.now(FUSO_BRASILIA).date()


def _lotes(itens: list) -> list[list]:
    return [itens[i : i + _LOTE] for i in range(0, len(itens), _LOTE)]


def _desligados_rh_por_cpf(cpfs: list[str]) -> dict[str, int]:
    """CPF -> id dos colaboradores `origem='rh'` já `desligado` no cadastro."""
    achados: dict[str, int] = {}
    with get_cursor(commit=False) as cur:
        for lote in _lotes(cpfs):
            cur.execute(
                "SELECT id, cpf FROM colaboradores WHERE situacao = 'desligado' AND origem = 'rh' "
                f"AND cpf IN ({', '.join(['%s'] * len(lote))})",
                lote,
            )
            for linha in cur.fetchall():
                achados[linha["cpf"]] = linha["id"]
    return achados


def _ultimo_desligamento(ids: list[int]) -> dict[int, date]:
    """Id do colaborador -> dia do evento `desligamento` (qualquer status) mais recente."""
    ultimos: dict[int, date] = {}
    with get_cursor(commit=False) as cur:
        for lote in _lotes(ids):
            cur.execute(
                "SELECT colaborador_id, MAX(aberto_em) AS ultimo FROM acesso_eventos "
                f"WHERE tipo = 'desligamento' AND colaborador_id IN ({', '.join(['%s'] * len(lote))}) "
                "GROUP BY colaborador_id",
                lote,
            )
            for linha in cur.fetchall():
                if linha["ultimo"] is not None:
                    ultimos[linha["colaborador_id"]] = linha["ultimo"].date()
    return ultimos


def _evento_aberto(colaborador_id: int) -> dict | None:
    with get_cursor(commit=False) as cur:
        cur.execute(
            "SELECT id, tipo FROM acesso_eventos WHERE colaborador_id = %s AND status = 'aberto' "
            "ORDER BY id LIMIT 1",
            (colaborador_id,),
        )
        return cur.fetchone()


def _avisar_conflito(colaborador_id: int, erro: Conflito) -> None:
    """Loga por que o evento não abriu (sem CPF). A próxima execução tenta de novo."""
    if str(erro) == MSG_DEADLOCK:
        logger.warning(
            "Deadlock ao abrir o evento de desligamento do colaborador %s; "
            "a próxima sincronização tenta de novo.",
            colaborador_id,
        )
        return
    aberto = _evento_aberto(colaborador_id)
    if aberto is not None and aberto["tipo"] != "desligamento":
        logger.warning(
            "Colaborador %s desligado, mas com o evento %s (%s) aberto: o evento de desligamento "
            "será aberto numa próxima sincronização, depois que esse for concluído ou cancelado.",
            colaborador_id,
            aberto["id"],
            aberto["tipo"],
        )


def abrir_eventos_de_desligamento(
    desligados: list[dict],
    *,
    demissoes_por_cpf: dict[str, date] | None = None,
    hoje: date | None = None,
) -> int:
    """Abre o evento `desligamento` de cada candidato (ver o docstring do módulo) e devolve
    quantos abriu.

    `desligados`: `[{"id", "demissao"}]` de quem passou a desligado nesta execução.
    `demissoes_por_cpf`: CPF -> data de demissão dos registros desligados da fonte nesta
    execução (passe de recuperação). Erro num colaborador não impede os outros."""
    hoje = hoje or _hoje_em_brasilia()
    limite = _config.settings.COLABORADORES_DESLIGAMENTO_DIAS

    def na_janela(demissao: date | None) -> bool:
        return demissao is not None and 0 <= (hoje - demissao).days <= limite

    candidatos: dict[int, date] = {}
    for desligado in desligados:
        if na_janela(desligado.get("demissao")):
            candidatos.setdefault(desligado["id"], desligado["demissao"])
    recentes = {cpf: d for cpf, d in (demissoes_por_cpf or {}).items() if na_janela(d)}
    if recentes:
        for cpf, colaborador_id in _desligados_rh_por_cpf(list(recentes)).items():
            candidatos.setdefault(colaborador_id, recentes[cpf])
    if not candidatos:
        return 0

    ultimos = _ultimo_desligamento(list(candidatos))
    acessos = AcessoDBManager()
    eventos = AcessoEventoDBManager(acessos)
    ctx = AuditContext.sistema()
    abertos = 0
    for colaborador_id, demissao in candidatos.items():
        ultimo = ultimos.get(colaborador_id)
        if ultimo is not None and ultimo >= demissao:
            continue  # já houve evento de desligamento depois desta demissão (mesmo cancelado)
        try:
            if not (
                acessos.equipamentos_com_colaborador(colaborador_id)
                or acessos.listar_acessos(colaborador_id=colaborador_id, status="ativo")
            ):
                continue
            eventos.abrir(
                ctx,
                colaborador_id=colaborador_id,
                tipo="desligamento",
                cargo_anterior=None,
                cargo_novo=None,
                observacao=(
                    "Aberto automaticamente: desligamento informado pelo Tangerino "
                    f"(demissão em {demissao:%d/%m/%Y})."
                ),
            )
            abertos += 1
        except Conflito as e:
            try:
                _avisar_conflito(colaborador_id, e)
            except Exception:
                logger.exception("Falha ao consultar o evento aberto do colaborador %s.", colaborador_id)
        except Exception:
            logger.exception(
                "Falha ao abrir o evento de desligamento do colaborador %s.", colaborador_id
            )
    return abertos
