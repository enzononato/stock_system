"""Aviso de chamado perto de vencer: uma vez por prazo, para quem está cuidando dele.

Sem responsável (ou sem e-mail na conta), vai para os e-mails dos alertas.
"""
import html
import logging
from datetime import timedelta

from app.core.config import settings
from app.core.tempo import agora_local
from app.db.alerta_db import AlertaDBManager
from app.db.chamado_db import ChamadoDBManager
from app.services import mail

logger = logging.getLogger(__name__)

INTERVALO_SEGUNDOS = 300


def conferir() -> None:
    db, agora = ChamadoDBManager(), agora_local()
    db.preencher_prazos()
    vencendo = db.vencendo(agora + timedelta(minutes=db.prazos()["avisar_antes_min"]))
    if not vencendo:
        return
    da_equipe = AlertaDBManager().emails()
    por_destino: dict[tuple[str, ...], list[dict]] = {}
    for chamado in vencendo:
        destino = (chamado["email"],) if chamado["email"] else tuple(da_equipe)
        if destino:
            por_destino.setdefault(destino, []).append(chamado)
    for destino, chamados in por_destino.items():
        try:
            _enviar(list(destino), chamados, agora)
        except mail.MailError as erro:
            logger.warning("Prazos dos chamados: e-mail não enviado, nova tentativa em 5 minutos (%s)", erro)
            continue
        db.marcar_avisados([c["id"] for c in chamados], agora)


def _enviar(destino: list[str], chamados: list[dict], agora) -> None:
    endereco = f"{settings.APP_PUBLIC_URL.rstrip('/')}/chamados"
    linhas = [
        f"<li><strong>#{c['id']} {html.escape(c['titulo'])}</strong>: "
        f"{'venceu' if c['prazo_em'] < agora else 'vence'} em {c['prazo_em']:%d/%m às %H:%M}.</li>"
        for c in chamados
    ]
    um = len(chamados) == 1
    mail.send_mail(
        destino,
        f"Chamado #{chamados[0]['id']} perto do prazo" if um else f"{len(chamados)} chamados perto do prazo",
        mail.render_email(
            "Chamado perto do prazo" if um else "Chamados perto do prazo", f"<ul>{''.join(linhas)}</ul>",
            acao_url=f"{endereco}/{chamados[0]['id']}" if um else endereco, acao_rotulo="Abrir",
        ),
    )
