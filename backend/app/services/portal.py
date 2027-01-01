"""Portal do colaborador: entrada por código no e-mail da ficha, respostas e avisos dos chamados.

O código vale 15 minutos, aceita 5 tentativas e pode ser pedido de novo depois de 1 minuto,
até 10 vezes por dia. Nada aqui diz a quem está de fora se um e-mail existe: o envio roda
depois da resposta, e qualquer recusa tem a mesma mensagem.
"""
import hashlib
import hmac
import html
import logging
import secrets
from datetime import timedelta
from typing import Optional

from fastapi import HTTPException

from app.core import config
from app.core.security import create_passe_portal, decode_token
from app.db.chamado_db import ChamadoDBManager
from app.db.portal_db import PortalDBManager
from app.services import mail
from app.services.audit import AuditContext

logger = logging.getLogger(__name__)

VALIDADE = timedelta(minutes=15)
INTERVALO = timedelta(seconds=60)
POR_DIA = 10
TENTATIVAS = 5


class ChamadoEncerrado(Exception):
    """Chamado encerrado não recebe resposta."""


def _hash(colaborador_id: int, codigo: str) -> str:
    """HMAC do código, preso à pessoa."""
    chave = config.settings.JWT_SECRET.encode()
    return hmac.new(chave, f"portal:{colaborador_id}:{codigo}".encode(), hashlib.sha256).hexdigest()


def _url(caminho: str) -> str:
    return f"{config.settings.APP_PUBLIC_URL.rstrip('/')}{caminho}"


def enviar_codigo(email: str) -> None:
    """Roda em segundo plano, para a demora do e-mail não revelar que a pessoa existe."""
    db = PortalDBManager()
    pessoa = db.pessoa_por_email(email)
    if pessoa is None:
        return
    codigo = f"{secrets.randbelow(10**6):06d}"
    codigo_id = db.criar_codigo(
        pessoa["id"], _hash(pessoa["id"], codigo), validade=VALIDADE, intervalo=INTERVALO, por_dia=POR_DIA
    )
    if codigo_id is None:
        return
    corpo = (
        "<p>Use este código para entrar e falar com a TI:</p>"
        f'<p style="font-size:28px;font-weight:bold;letter-spacing:6px;margin:16px 0">{codigo}</p>'
        "<p>Vale por 15 minutos. Não passe o código para ninguém: a TI nunca pede por ele.</p>"
        "<p>Se não foi você que pediu, ignore este e-mail.</p>"
    )
    try:
        # Sempre o e-mail da ficha, nunca o digitado: o banco trata acentos como iguais.
        mail.send_mail(pessoa["email"], "Seu código para falar com a TI", mail.render_email("Seu código", corpo))
    except mail.MailError as erro:
        # Sem chegar, não pode travar o próximo pedido.
        db.apagar_codigo(codigo_id)
        logger.error("Portal: o código não foi enviado (%s)", erro)


def entrar(email: str, codigo: str) -> Optional[dict]:
    """A pessoa, se o código confere. `None` não diz o motivo de propósito."""
    db = PortalDBManager()
    pessoa = db.pessoa_por_email(email)
    if pessoa is None or not db.gastar_codigo(pessoa["id"], _hash(pessoa["id"], codigo), tentativas=TENTATIVAS):
        return None
    return pessoa


def passe(pessoa: dict) -> str:
    return create_passe_portal({"sub": str(pessoa["id"]), "email": pessoa["email"]})


def pessoa_do_passe(token: str) -> Optional[dict]:
    """Quem saiu da empresa, ou teve o e-mail da ficha trocado, perde a entrada na hora."""
    try:
        dados = decode_token(token, expected_type="portal_chamados")
    except HTTPException:
        return None
    pessoa = PortalDBManager().pessoa(int(dados["sub"]))
    return pessoa if pessoa and pessoa["email"] == dados["email"] else None


def responder(ctx: AuditContext, chamado: dict, texto: str, reabrir: bool) -> None:
    """Resposta da pessoa: tira o chamado da espera e, se não resolveu, abre de novo."""
    status, para = chamado["status"], None
    if status == "aguardando":
        para = "em_atendimento" if chamado["responsavel"] else "aberto"
    elif status == "resolvido" and reabrir:
        para = "aberto"
    elif status in ("resolvido", "cancelado"):
        raise ChamadoEncerrado
    ChamadoDBManager().andar(ctx, chamado["id"], texto=texto, para_status=para, assumir=False, pelo_colaborador=True)


# ---------- avisos por e-mail ----------

def _enviar(destino: list[str], assunto: str, titulo: str, texto: str, caminho: str) -> None:
    if not destino:
        return
    corpo = f'<p style="white-space:pre-line">{html.escape(texto)}</p>'
    try:
        mail.send_mail(destino, assunto, mail.render_email(titulo, corpo, acao_url=_url(caminho), acao_rotulo="Abrir o chamado"))
    except mail.MailError as erro:
        logger.warning("Portal: aviso do chamado não enviado (%s)", erro)


def avisar_ti(chamado_id: int, texto: str, *, novo: bool) -> None:
    """Chamado novo ou resposta da pessoa: vai para quem cuida ou, sem ninguém, para os e-mails dos alertas."""
    db = ChamadoDBManager()
    chamado = db.obter(chamado_id)
    _enviar(
        db.emails_da_ti(chamado_id), f"Chamado #{chamado_id}: {chamado['titulo']}",
        f"{chamado['colaborador_nome']} {'abriu um chamado' if novo else 'respondeu'}", texto, f"/chamados/{chamado_id}",
    )


def avisar_pessoa(chamado: dict, texto: str) -> None:
    """Resposta da TI para quem abriu pelo portal."""
    pessoa = PortalDBManager().pessoa(chamado["colaborador_id"]) if chamado["colaborador_id"] else None
    if pessoa and pessoa["email"]:
        _enviar(
            [pessoa["email"]], f"A TI respondeu: {chamado['titulo']}", f"Resposta do chamado #{chamado['id']}",
            texto, f"/ajuda/{chamado['id']}",
        )
