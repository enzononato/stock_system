"""Alertas: compara o que o Zabbix e as visitas aos sites dizem agora com os limites cadastrados pela TI.

A cada minuto (job `avaliar_alertas`):
- passou do limite: a contagem começa; completou o tempo pedido, vira alerta;
- voltou ao normal: o alerta encerra (e o pico curto é esquecido);
- sem leitura: tudo fica como está, porque não saber não é estar bem.

O nobreak só responde ao ping, então falta de energia é uma dedução: quando boa parte dos
equipamentos de uma unidade, que ficam sempre ligados, para de responder ao mesmo tempo.
"""
from __future__ import annotations

import html
import logging
import re
import unicodedata
from datetime import date, datetime, timedelta
from typing import NamedTuple, Optional

from app.core.config import settings
from app.core.tempo import agora_local
from app.db.alerta_db import AlertaDBManager
from app.db.chamado_db import ChamadoDBManager
from app.db.site_db import SiteDBManager
from app.schemas.alertas import SEM_VALOR, VENCIMENTOS
from app.schemas.chamados import STATUS_ABERTOS
from app.services import mail, sites, zabbix, zabbix_servidores
from app.services.audit import AuditContext

logger = logging.getLogger(__name__)

INTERVALO_SEGUNDOS = 60
# Sem conferir por mais que isto, a contagem de quem ainda não era alerta recomeça.
BURACO_MAXIMO = timedelta(minutes=5)
# Com menos equipamentos que isto, uma unidade fora do ar não prova falta de energia.
MINIMO_POR_UNIDADE = 3
# Computador é desligado por rotina; máquina virtual cai junto com o servidor dela.
FORA_DA_CONTA_DE_ENERGIA = ("PCs", "Links", "Maquinas virtuais", "Zabbix servers")
# Conferidas pelo próprio sistema: continuam valendo com o Zabbix fora do ar.
MEDIDAS_DE_SITE = ("site_fora", "site_lento", *VENCIMENTOS)
ASSINATURA = "Gestão de TI Revalle"

NOMES = {
    "processador": "Processador", "memoria": "Memória", "disco": "Disco", "servidor_fora": "Servidor fora do ar",
    "link_fora": "Internet fora do ar", "link_lento": "Internet lenta", "energia": "Falta de energia",
    "zabbix_fora": "Zabbix sem resposta", "site_fora": "Site fora do ar", "site_lento": "Site lento",
    "site_certificado": "Certificado de segurança perto de vencer", "site_dominio": "Domínio perto de vencer",
}
_TITULOS = {
    **NOMES, "processador": "Processador no limite", "memoria": "Memória no limite", "disco": "Disco quase cheio",
    "energia": "Possível falta de energia",
}
_CATEGORIAS = {"link_fora": "rede", "link_lento": "rede", "energia": "outro"}


class Leitura(NamedTuple):
    medida: str
    alvo_id: str
    alvo_nome: str
    local: Optional[str]
    # Nas medidas sem número, 1 = está acontecendo. `None` = sem leitura.
    valor: Optional[int]
    detalhe: Optional[str] = None


# ---------- o que está acontecendo ----------

def _palavras(texto: str) -> str:
    """`Internet - SENHOR-DO-BONFIM` → `internet senhor do bonfim`."""
    sem_acento = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode()
    return " ".join(re.findall(r"[a-z0-9]+", sem_acento.lower()))


def _fora(equipamento: dict) -> Optional[int]:
    return {"fora": 1, "sem_dados": None}.get(equipamento["situacao"], 0)


def _das_unidades(equipamentos: list[dict]) -> list[Leitura]:
    links = [e for e in equipamentos if e["tipo"] == "Links"]
    unidades: dict[str, list[dict]] = {}
    for e in equipamentos:
        if e["local"] and e["tipo"] not in FORA_DA_CONTA_DE_ENERGIA and e["situacao"] in ("no_ar", "fora"):
            unidades.setdefault(e["local"], []).append(e)
    leituras = []
    for local, daqui in unidades.items():
        if len(daqui) < MINIMO_POR_UNIDADE:
            continue
        fora = sum(e["situacao"] == "fora" for e in daqui)
        internet = [e for e in links if f" {_palavras(local)} " in f" {_palavras(e['nome'])} "]
        if not internet:
            causa = "Pode ser falta de energia ou de internet."
        elif any(e["situacao"] == "no_ar" for e in internet):
            causa = "A internet da unidade continua respondendo: parece falta de energia."
        else:
            causa = "A internet da unidade também caiu: pode ser energia ou o link."
        leituras.append(Leitura(
            "energia", local, local, local, round(100 * fora / len(daqui)),
            f"{fora} de {len(daqui)} equipamentos pararam de responder. {causa}",
        ))
    return leituras


def _dos_sites(hoje: date) -> list[Leitura]:
    """Site pausado fica de fora, e o alerta dele encerra."""
    leituras = []
    for s in sites.situacoes(SiteDBManager()):
        if s["situacao"] == "pausado":
            continue
        quem = (str(s["id"]), s["nome"], None)
        fora = {"fora": 1, "sem_dados": None}.get(s["situacao"], 0)
        leituras.append(Leitura("site_fora", *quem, fora, s["erro"] and f"{s['erro']}."))
        leituras.append(Leitura("site_lento", *quem, None if s["situacao"] == "sem_dados" else s["tempo_ms"]))
        for medida, ate in (("site_certificado", s["certificado_ate"]), ("site_dominio", s["dominio_ate"])):
            if ate:
                verbo = "Venceu" if ate < hoje else "Vence"
                leituras.append(Leitura(medida, *quem, max(0, (ate - hoje).days), f"{verbo} em {ate:%d/%m/%Y}."))
    return leituras


def _do_zabbix() -> tuple[list[Leitura], bool]:
    """As leituras de agora e se o Zabbix respondeu. Sem Zabbix configurado, não há o que conferir."""
    if not zabbix.configurado():
        return [], True
    monitoramento = Leitura("zabbix_fora", "", "Monitoramento (Zabbix)", None, 0)
    try:
        equipamentos = zabbix.resumo()["equipamentos"]
        servidores = zabbix_servidores.servidores()
    except (zabbix.ZabbixIndisponivel, zabbix.ZabbixRecusou):
        detalhe = "Pode ser falta de energia ou de internet onde ele fica. Enquanto isso, só os sites são conferidos."
        return [monitoramento._replace(valor=1, detalhe=detalhe)], False

    leituras = [monitoramento, *_das_unidades(equipamentos)]
    for e in equipamentos:
        quem = (e["id"], e["nome"], e["local"])
        if e["tipo"] == "Links":
            leituras.append(Leitura("link_fora", *quem, _fora(e)))
            tempo = e["latencia_ms"]
            leituras.append(Leitura("link_lento", *quem, None if tempo is None else round(tempo)))
    for s in servidores:
        e = s["equipamento"]
        quem = (e["id"], e["nome"], e["local"])
        leituras.append(Leitura("servidor_fora", *quem, _fora(e)))
        leituras.append(Leitura("processador", *quem, s["cpu_pct"]))
        leituras.append(Leitura("memoria", *quem, s["memoria_pct"]))
        # Os discos já vêm do mais cheio ao mais vazio.
        cheio = s["discos"][0] if s["discos"] else None
        leituras.append(Leitura(
            "disco", *quem, cheio and cheio["usado_pct"], cheio and f"Disco {cheio['nome']}"[:255],
        ))
    return leituras, True


# ---------- comparação com os limites ----------

def _limite_de(limites: dict[tuple[str, Optional[str]], dict], leitura: Leitura) -> Optional[dict]:
    """O limite do próprio alvo vale no lugar do geral, até para desligar o aviso só dele."""
    limite = limites.get((leitura.medida, leitura.alvo_id)) or limites.get((leitura.medida, None))
    return limite if limite and limite["ativo"] else None


def _passou(leitura: Leitura, limite: dict) -> bool:
    if leitura.medida in VENCIMENTOS:
        return leitura.valor <= limite["valor"]
    return leitura.valor >= (limite["valor"] or 1)


def _registrar(db: AlertaDBManager, leitura: Leitura, limite: dict, aberto: Optional[dict], agora: datetime) -> None:
    com_numero = leitura.medida not in SEM_VALOR
    valor = leitura.valor if com_numero else None
    dados = {
        "alvo_nome": leitura.alvo_nome[:150], "local": leitura.local, "gravidade": limite["gravidade"],
        "valor": valor, "limite": limite["valor"], "detalhe": leitura.detalhe, "visto_em": agora,
    }
    if aberto is None:
        completou = limite["duracao_min"] == 0
        db.abrir({
            "medida": leitura.medida, "alvo_id": leitura.alvo_id, **dados,
            "pior_valor": valor, "desde": agora, "ativo_em": agora if completou else None,
        })
        return
    if aberto["ativo_em"] is None:
        if agora - aberto["visto_em"] > BURACO_MAXIMO:
            dados.update(desde=agora, pior_valor=None)
            aberto = {**aberto, "desde": agora, "pior_valor": None}
        if agora - aberto["desde"] >= timedelta(minutes=limite["duracao_min"]):
            dados["ativo_em"] = agora
    if valor is not None:
        pior = min if leitura.medida in VENCIMENTOS else max
        dados["pior_valor"] = pior(valor, valor if aberto["pior_valor"] is None else aberto["pior_valor"])
    db.atualizar(aberto["id"], dados)


def _encerrar(db: AlertaDBManager, aberto: dict, agora: datetime, *, voltou: bool) -> None:
    """`voltou=False`: o limite foi desligado, ou o equipamento ou site saiu da conferência. Encerra sem aviso."""
    if aberto["ativo_em"] is None:
        db.descartar(aberto["id"])
        return
    db.atualizar(aberto["id"], {"aberto": None, "encerrado_em": agora, **({} if voltou else {"email_fim_em": agora})})
    if voltou and aberto["chamado_id"]:
        _comentar_no_chamado(aberto["chamado_id"], f"Voltou ao normal às {agora:%H:%M}.")


def avaliar() -> None:
    db, agora = AlertaDBManager(), agora_local()
    limites = {(limite["medida"], limite["alvo_id"]): limite for limite in db.limites()}
    leituras, zabbix_respondeu = _do_zabbix()
    leituras += _dos_sites(agora.date())
    abertos = {(a["medida"], a["alvo_id"]): a for a in db.em_aberto()}
    for leitura in leituras:
        limite = _limite_de(limites, leitura)
        aberto = abertos.pop((leitura.medida, leitura.alvo_id), None)
        if limite is None:
            if aberto:
                _encerrar(db, aberto, agora, voltou=False)
        elif leitura.valor is None:
            continue
        elif _passou(leitura, limite):
            _registrar(db, leitura, limite, aberto, agora)
        elif aberto:
            _encerrar(db, aberto, agora, voltou=True)
    for sobrou in abertos.values():
        if zabbix_respondeu or sobrou["medida"] in MEDIDAS_DE_SITE:
            _encerrar(db, sobrou, agora, voltou=False)
    _abrir_chamados(db, limites, agora)
    _avisar_por_email(db, limites, agora)


def _limite_do_alerta(limites: dict, alerta: dict) -> Optional[dict]:
    return _limite_de(limites, Leitura(alerta["medida"], alerta["alvo_id"], alerta["alvo_nome"], None, None))


# ---------- texto, chamado e e-mail ----------

def descrever(alerta: dict) -> str:
    medida, valor, limite = alerta["medida"], alerta["valor"], alerta["limite"]
    if medida in ("processador", "memoria", "disco"):
        nome = alerta["detalhe"] if medida == "disco" and alerta["detalhe"] else NOMES[medida]
        return f"{nome} em {valor}% (limite {limite}%)."
    if medida == "link_lento":
        return f"Internet lenta: {valor} ms para responder (limite {limite} ms)."
    if medida == "site_lento":
        return f"Site lento: {valor} ms para abrir (limite {limite} ms)."
    return " ".join(filter(None, [f"{_TITULOS[medida]}.", alerta["detalhe"]]))


def _comentar_no_chamado(chamado_id: int, texto: str) -> None:
    db = ChamadoDBManager()
    chamado = db.obter(chamado_id)
    if chamado and chamado["status"] in STATUS_ABERTOS:
        db.andar(AuditContext.sistema(), chamado_id, texto=texto, para_status=None, assumir=False)


def _abrir_chamados(db: AlertaDBManager, limites: dict, agora: datetime) -> None:
    """Um chamado por problema: se o anterior ainda está aberto, o novo alerta entra nele."""
    for alerta in db.ativos():
        limite = _limite_do_alerta(limites, alerta)
        if alerta["chamado_id"] or not limite or not limite["abrir_chamado"]:
            continue
        chamado_id = db.chamado_em_andamento(alerta["medida"], alerta["alvo_id"])
        if chamado_id:
            _comentar_no_chamado(chamado_id, f"Aconteceu de novo às {alerta['desde']:%H:%M}.")
        else:
            chamado_id = ChamadoDBManager().criar(AuditContext.sistema(), {
                "titulo": f"{_TITULOS[alerta['medida']]}: {alerta['alvo_nome']}"[:150],
                "descricao": f"{descrever(alerta)}\nAberto sozinho pelo monitoramento, desde {alerta['desde']:%d/%m às %H:%M}.",
                "categoria": _CATEGORIAS.get(alerta["medida"], "sistema"),
                "prioridade": "urgente" if alerta["gravidade"] == "critico" else "alta",
            })
        db.atualizar(alerta["id"], {"chamado_id": chamado_id})


def _enviar(destinatarios: list[str], alertas: list[dict], titulo: str, assunto: str, voltou: bool) -> None:
    linhas = []
    for a in alertas:
        onde = f" ({html.escape(a['local'].upper())})" if a["local"] and a["local"] != a["alvo_nome"] else ""
        quando = (
            f"Das {a['desde']:%d/%m %H:%M} às {a['encerrado_em']:%d/%m %H:%M}." if voltou
            else f"{html.escape(descrever(a))} Desde {a['desde']:%d/%m às %H:%M}."
        )
        linhas.append(f"<li><strong>{html.escape(a['alvo_nome'])}</strong>{onde}: {quando}</li>")
    mail.send_mail(destinatarios, f"{assunto} — {ASSINATURA}", mail.render_email(
        titulo, f"<ul>{''.join(linhas)}</ul>",
        acao_url=f"{settings.APP_PUBLIC_URL.rstrip('/')}/monitoramento?aba=alertas", acao_rotulo="Ver alertas",
    ))


def _avisar_por_email(db: AlertaDBManager, limites: dict, agora: datetime) -> None:
    """Uma mensagem para tudo que começou e outra para tudo que terminou. O que não saiu
    (servidor de e-mail fora) é tentado de novo na próxima conferência."""
    destinatarios = db.emails()
    if not destinatarios:
        return
    novos = [
        a for a in db.ativos()
        if a["email_em"] is None and (limite := _limite_do_alerta(limites, a)) and limite["avisar_email"]
    ]
    encerrados = db.encerrados_sem_aviso(agora - timedelta(hours=1))
    try:
        if novos:
            assunto = f"Alerta: {novos[0]['alvo_nome']}" if len(novos) == 1 else f"{len(novos)} alertas novos"
            _enviar(destinatarios, novos, "Alerta do monitoramento", assunto, voltou=False)
            db.marcar_avisados([a["id"] for a in novos], "email_em", agora)
        if encerrados:
            assunto = (
                f"Voltou ao normal: {encerrados[0]['alvo_nome']}" if len(encerrados) == 1
                else f"{len(encerrados)} alertas encerrados"
            )
            _enviar(destinatarios, encerrados, "Voltou ao normal", assunto, voltou=True)
            db.marcar_avisados([a["id"] for a in encerrados], "email_fim_em", agora)
    except mail.MailError as erro:
        logger.warning("Alertas: e-mail não enviado, nova tentativa no próximo minuto (%s)", erro)


def enviar_teste(destinatarios: list[str]) -> None:
    mail.send_mail(destinatarios, f"Teste dos alertas — {ASSINATURA}", mail.render_email(
        "Os alertas chegam neste e-mail",
        "<p>Este é só um teste. Quando um limite for ultrapassado, o aviso chega aqui.</p>",
    ))
