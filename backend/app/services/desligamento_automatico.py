"""Abre sozinho o evento de desligamento de quem saiu há pouco e ainda está com equipamento
ou acesso ativo, para o painel cobrar a devolução e a desativação dos acessos.

Roda depois de cada sincronização de colaboradores no modo `api`. É seguro repetir: quem já
tem evento aberto é ignorado (`Conflito`) e quem saiu há mais de `COLABORADORES_DESLIGAMENTO_DIAS`
dias não entra.
"""
import logging
from datetime import date, datetime

from app.core import config as _config
from app.core.tempo import FUSO_BRASILIA
from app.db.acesso_db import AcessoDBManager, Conflito
from app.db.acesso_evento_db import AcessoEventoDBManager
from app.services.audit import AuditContext

logger = logging.getLogger(__name__)


def _hoje_em_brasilia() -> date:
    return datetime.now(FUSO_BRASILIA).date()


def abrir_eventos_de_desligamento(desligados: list[dict], *, hoje: date | None = None) -> int:
    """Abre o evento `desligamento` de cada item de `desligados` (`{"id", "demissao"}`) que
    saiu há no máximo `COLABORADORES_DESLIGAMENTO_DIAS` dias e tem equipamento ou acesso
    ativo. Devolve quantos eventos abriu."""
    if not desligados:
        return 0
    hoje = hoje or _hoje_em_brasilia()
    limite = _config.settings.COLABORADORES_DESLIGAMENTO_DIAS
    acessos = AcessoDBManager()
    eventos = AcessoEventoDBManager(acessos)
    ctx = AuditContext.sistema()
    abertos = 0
    for desligado in desligados:
        demissao = desligado.get("demissao")
        if demissao is None or not 0 <= (hoje - demissao).days <= limite:
            continue
        colaborador_id = desligado["id"]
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
        except Conflito:
            continue  # já existe evento aberto para esta pessoa
        except Exception:
            logger.exception(
                "Falha ao abrir o evento de desligamento do colaborador %s.", colaborador_id
            )
    return abertos
