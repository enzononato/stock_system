"""Tarefas agendadas da aplicação. As fases seguintes registram seus jobs em `registrar_jobs`."""
import logging

from app.core import config as _config
from app.db.alerta_db import JOB as JOB_ALERTAS
from app.db.coleta_db import ColetaDBManager
from app.db.colaborador_db import (
    ColaboradorDBManager,
    SincronizacaoEmAndamento,
    executar_sincronizacao,
)
from app.db.token_db import TokenDBManager
from app.services import alertas, copia_seguranca, dominios, prazos, scheduler, sites
from app.services.audit import AuditContext
from app.services.colaboradores_source import ColaboradoresSourceError, fonte_configurada

logger = logging.getLogger(__name__)

_minutos_fora_do_limite_avisados: set[int] = set()


def _minutos_da_sincronizacao() -> int:
    """`COLABORADORES_SYNC_MINUTOS` com mínimo de 1 (abaixo disso, ajusta e avisa uma vez)."""
    valor = int(_config.settings.COLABORADORES_SYNC_MINUTOS)
    if valor >= 1:
        return valor
    if valor not in _minutos_fora_do_limite_avisados:
        _minutos_fora_do_limite_avisados.add(valor)
        logger.warning("COLABORADORES_SYNC_MINUTOS=%s abaixo de 1; usando 1.", valor)
    return 1


def sincronizar_colaboradores() -> None:
    """Sincroniza o cadastro de colaboradores com a fonte configurada (API ou base de RH)."""
    try:
        resumo = executar_sincronizacao(ColaboradorDBManager(), AuditContext.sistema())
    except SincronizacaoEmAndamento:
        logger.info("Sincronização de colaboradores já em andamento; tarefa agendada ignorada.")
        return
    except ColaboradoresSourceError as e:
        # Base de RH indisponível ou mal configurada: já está no log de sincronização.
        raise scheduler.JobFalhou(str(e)) from None
    logger.info("Sincronização agendada de colaboradores concluída: %s", resumo)


def limpar_coletas() -> None:
    """Apaga as coletas de dados de máquina com mais de 7 dias."""
    apagadas = ColetaDBManager().apagar_antigas(7)
    logger.info("Limpeza de coletas de máquina: %s apagada(s).", apagadas)


def limpar_sessoes() -> None:
    """Esquece as sessões encerradas que já teriam vencido sozinhas: a lista é lida a cada pedido."""
    apagadas = TokenDBManager().purge_expired()
    logger.info("Limpeza de sessões vencidas: %s apagada(s).", apagadas)


def registrar_jobs() -> None:
    """Registra os jobs da aplicação, menos os de `SCHEDULER_JOBS_DESLIGADOS`. Chamada uma vez no startup."""
    cfg = _config.settings
    desligados = {nome.strip() for nome in cfg.SCHEDULER_JOBS_DESLIGADOS.split(",")}

    def registrar(nome, func, **quando) -> None:
        if nome not in desligados:
            scheduler.registrar_job(nome, func, **quando)

    registrar("limpar_coletas", limpar_coletas, diariamente_as="03:30")
    registrar("limpar_sessoes", limpar_sessoes, diariamente_as="03:40")
    registrar(copia_seguranca.JOB, copia_seguranca.tarefa_diaria, diariamente_as=cfg.COPIA_HORA)
    registrar("visitar_sites", sites.visitar_todos, a_cada_segundos=sites.INTERVALO_SEGUNDOS)
    registrar("conferir_dominios", dominios.conferir, a_cada_segundos=dominios.INTERVALO_SEGUNDOS)
    registrar(JOB_ALERTAS, alertas.avaliar, a_cada_segundos=alertas.INTERVALO_SEGUNDOS)
    registrar("prazos_chamados", prazos.conferir, a_cada_segundos=prazos.INTERVALO_SEGUNDOS)
    if fonte_configurada() == "api":
        # APIs do Tangerino/Sólides: a cada COLABORADORES_SYNC_MINUTOS (não depende da URL do Postgres).
        registrar(
            "sincronizar_colaboradores",
            sincronizar_colaboradores,
            a_cada_segundos=_minutos_da_sincronizacao() * 60,
        )
    elif cfg.COLABORADORES_DATABASE_URL:
        registrar(
            "sincronizar_colaboradores",
            sincronizar_colaboradores,
            diariamente_as=cfg.COLABORADORES_SYNC_HORA,
        )
    if cfg.REVSIGN_ENABLED:
        from app.services import termos_retorno

        registrar(
            "termos_envios_agendados", termos_retorno.enviar_agendados, a_cada_segundos=60
        )
        registrar(
            "termos_consulta_revsign", termos_retorno.consultar_enviados, a_cada_segundos=600
        )
