"""Histórico do colaborador: tudo o que o sistema sabe dele, do mais recente ao mais antigo.

Mesmo desenho da linha do tempo do equipamento: cada fonte lê uma parte do banco e devolve os
eventos; a que falhar entra em `fontes_com_erro` e as outras continuam. Cada `referencia_id` é o
id da tela que a origem abre (equipamento, evento de acesso ou chamado).
"""
import logging
from dataclasses import dataclass, field
from datetime import datetime, time

from app.db.acesso_db import AcessoDBManager
from app.db.database_mysql import get_cursor
from app.schemas.chamados import STATUS_ABERTOS
from app.schemas.linhas import formatar_numero_linha
from app.services.linha_do_tempo import Evento
from app.services.termos import ROTULO_TIPO

logger = logging.getLogger(__name__)

_OPERACOES = {
    "Empréstimo": ("emprestimo", "Recebeu {item}"),
    "Confirmação Empréstimo": ("emprestimo_confirmado", "Entrega confirmada: {item}"),
    "Devolução": ("devolucao", "Devolução iniciada: {item}"),
    "Confirmação Devolução": ("devolucao_confirmada", "Devolveu {item}"),
}
_EVENTOS = {"admissao": "Admissão", "desligamento": "Desligamento", "mudanca_funcao": "Mudança de função"}
_TERMO_FINAL = {"recusado": "recusado", "expirado": "expirado", "erro": "com falha na confirmação"}


def _consultar(sql: str, params: tuple) -> list[dict]:
    with get_cursor(commit=False) as cur:
        cur.execute(sql, params)
        return list(cur.fetchall())


def _digitos(cpf) -> str:
    return "".join(c for c in (cpf or "") if c.isdigit())


def _nome_item(linha: dict) -> str:
    nome = " ".join(p for p in (linha["tipo"], linha["brand"], linha["model"]) if p) or "equipamento"
    return f"{nome} ({linha['identificador']})" if linha["identificador"] else nome


def fonte_rh(pessoa: dict) -> list[Evento]:
    return [
        Evento(ocorrido_em=datetime.combine(dia, time.min), origem="rh", tipo=tipo, titulo=titulo)
        for dia, tipo, titulo in (
            (pessoa["admissao"], "admissao", "Admissão na empresa"),
            (pessoa["demissao"], "demissao", "Desligamento na empresa"),
        )
        if dia is not None
    ]


def fonte_equipamentos(pessoa: dict) -> list[Evento]:
    """A devolução não guarda CPF: ela é de quem fez o último empréstimo daquele equipamento."""
    cpf = _digitos(pessoa["cpf"])
    if len(cpf) != 11:
        return []
    com_pontos = f"{cpf[:3]}.{cpf[3:6]}.{cpf[6:9]}-{cpf[9:]}"
    linhas = _consultar(
        "SELECT h.item_id, h.operation, h.cpf, h.data_operacao, h.operador, h.details, "
        "i.tipo, i.brand, i.model, i.identificador FROM history h JOIN items i ON i.id = h.item_id "
        "WHERE h.is_reversed = 0 AND h.data_operacao IS NOT NULL AND h.operation IN %s "
        "AND h.item_id IN (SELECT x.item_id FROM history x WHERE x.cpf IN (%s, %s) AND x.item_id IS NOT NULL) "
        "ORDER BY h.item_id, h.id",
        (tuple(_OPERACOES), cpf, com_pontos),
    )
    eventos: list[Evento] = []
    com_quem: dict[int, bool] = {}
    for h in linhas:
        if h["operation"] == "Empréstimo":
            com_quem[h["item_id"]] = _digitos(h["cpf"]) == cpf
        if not com_quem.get(h["item_id"]):
            continue
        tipo, titulo = _OPERACOES[h["operation"]]
        eventos.append(
            Evento(
                ocorrido_em=h["data_operacao"], origem="equipamento", tipo=tipo,
                titulo=titulo.format(item=_nome_item(h)), descricao=h["details"], usuario=h["operador"],
                referencia_id=h["item_id"],
            )
        )
    return eventos


def fonte_termos(pessoa: dict) -> list[Evento]:
    eventos: list[Evento] = []
    for t in _consultar(
        "SELECT t.*, i.tipo AS item_tipo, i.brand, i.model, i.identificador FROM termo_solicitacoes t "
        "JOIN items i ON i.id = t.item_id WHERE t.colaborador_id = %s ORDER BY t.id",
        (pessoa["id"],),
    ):
        rotulo = f"Termo de {ROTULO_TIPO.get(t['tipo'], t['tipo'])}"
        item = _nome_item({**t, "tipo": t["item_tipo"]})
        etapas = [
            (t["solicitado_em"], "termo_solicitado", "solicitado", t["solicitado_por"]),
            (t["assinado_em"], "termo_assinado", "assinado", None),
            (t["cancelado_em"], "termo_cancelado", "cancelado", None),
        ]
        if t["status"] in _TERMO_FINAL:
            etapas.append((t["atualizado_em"], f"termo_{t['status']}", _TERMO_FINAL[t["status"]], None))
        eventos += [
            Evento(
                ocorrido_em=quando, origem="termo", tipo=tipo, titulo=f"{rotulo} {fim}",
                descricao=item, usuario=usuario, referencia_id=t["item_id"],
            )
            for quando, tipo, fim, usuario in etapas
            if quando
        ]
    return eventos


def fonte_acessos(pessoa: dict) -> list[Evento]:
    eventos: list[Evento] = []
    for a in _consultar(
        "SELECT a.*, s.nome AS sistema FROM colaborador_acessos a JOIN sistemas s ON s.id = a.sistema_id "
        "WHERE a.colaborador_id = %s ORDER BY a.id",
        (pessoa["id"],),
    ):
        for quando, tipo, titulo, usuario in (
            (a["criado_em"], "acesso_criado", "Acesso criado", a["criado_por"]),
            (a["desativado_em"], "acesso_desativado", "Acesso desativado", a["desativado_por"]),
        ):
            if quando:
                eventos.append(
                    Evento(
                        ocorrido_em=quando, origem="acesso", tipo=tipo, titulo=f"{titulo}: {a['sistema']}",
                        descricao=f"Login {a['login']}", usuario=usuario,
                    )
                )
    return eventos


def fonte_eventos_de_acesso(pessoa: dict) -> list[Evento]:
    eventos: list[Evento] = []
    for e in _consultar("SELECT * FROM acesso_eventos WHERE colaborador_id = %s ORDER BY id", (pessoa["id"],)):
        nome = _EVENTOS[e["tipo"]]
        cargos = [c for c in (e["cargo_anterior"], e["cargo_novo"]) if c]
        # Admissão, mudança e função pedem o feminino; desligamento, o masculino.
        o = "o" if e["tipo"] == "desligamento" else "a"
        for quando, tipo, fim, descricao, usuario in (
            (e["aberto_em"], "evento_aberto", f"abert{o}", " → ".join(cargos) or None, e["aberto_por"]),
            (e["concluido_em"], "evento_concluido", f"concluíd{o}", None, e["concluido_por"]),
            (e["cancelado_em"], "evento_cancelado", f"cancelad{o}", e["motivo_cancelamento"], e["cancelado_por"]),
        ):
            if quando:
                eventos.append(
                    Evento(
                        ocorrido_em=quando, origem="evento", tipo=tipo, titulo=f"{nome} {fim}",
                        descricao=descricao, usuario=usuario, referencia_id=e["id"],
                    )
                )
    return eventos


def fonte_linhas(pessoa: dict) -> list[Evento]:
    """A troca de usuário guarda só o nome: com nome repetido no cadastro, não há como saber de quem é."""
    eventos = [
        Evento(
            ocorrido_em=linha["criada_em"], origem="linha", tipo="linha_recebida",
            titulo=f"Recebeu a linha {formatar_numero_linha(linha['numero'])}",
        )
        for linha in _consultar(
            "SELECT l.numero, l.criada_em FROM linhas l WHERE l.colaborador_id = %s AND NOT EXISTS "
            "(SELECT 1 FROM linha_eventos e WHERE e.linha_id = l.id AND e.tipo = 'troca_usuario')",
            (pessoa["id"],),
        )
    ]
    nome = pessoa["nome"]
    if _consultar("SELECT COUNT(*) AS n FROM colaboradores WHERE nome = %s", (nome,))[0]["n"] != 1:
        return eventos
    for e in _consultar(
        "SELECT e.*, l.numero, e.para_valor = %s AS recebeu FROM linha_eventos e JOIN linhas l ON l.id = e.linha_id "
        "WHERE e.tipo = 'troca_usuario' AND (e.de_valor = %s OR e.para_valor = %s) ORDER BY e.id",
        (nome, nome, nome),
    ):
        numero = formatar_numero_linha(e["numero"])
        eventos.append(
            Evento(
                ocorrido_em=e["ocorrido_em"], origem="linha",
                tipo="linha_recebida" if e["recebeu"] else "linha_deixada",
                titulo=f"{'Recebeu' if e['recebeu'] else 'Deixou'} a linha {numero}",
                descricao=e["observacao"], usuario=e["por_usuario"],
            )
        )
    return eventos


def fonte_chamados(pessoa: dict) -> list[Evento]:
    eventos: list[Evento] = []
    for c in _consultar(
        "SELECT id, titulo, status, solucao, aberto_por, aberto_em, encerrado_por, encerrado_em "
        "FROM chamados WHERE colaborador_id = %s ORDER BY id",
        (pessoa["id"],),
    ):
        eventos.append(
            Evento(
                ocorrido_em=c["aberto_em"], origem="chamado", tipo="chamado_aberto",
                titulo=f"Chamado #{c['id']} aberto", descricao=c["titulo"], usuario=c["aberto_por"],
                referencia_id=c["id"],
            )
        )
        if c["encerrado_em"]:
            eventos.append(
                Evento(
                    ocorrido_em=c["encerrado_em"], origem="chamado", tipo=f"chamado_{c['status']}",
                    titulo=f"Chamado #{c['id']} {c['status']}", descricao=c["solucao"] or c["titulo"],
                    usuario=c["encerrado_por"], referencia_id=c["id"],
                )
            )
    return eventos


# Na mesma data e hora, a fonte que vem depois aparece primeiro (é a mais recente na vida real).
FONTES = (
    fonte_rh, fonte_eventos_de_acesso, fonte_equipamentos, fonte_termos, fonte_linhas, fonte_acessos, fonte_chamados,
)


@dataclass
class HistoricoColaborador:
    resumo: dict
    eventos: list[Evento] = field(default_factory=list)
    fontes_com_erro: list[str] = field(default_factory=list)


def _resumo(colaborador_id: int) -> dict:
    """O que está com a pessoa agora."""
    contagem = _consultar(
        "SELECT (SELECT COUNT(*) FROM colaborador_acessos WHERE colaborador_id = %s AND status = 'ativo') AS acessos, "
        "(SELECT COUNT(*) FROM linhas WHERE colaborador_id = %s AND status <> 'cancelada') AS linhas, "
        "(SELECT COUNT(*) FROM chamados WHERE colaborador_id = %s AND status IN %s) AS chamados",
        (colaborador_id, colaborador_id, colaborador_id, STATUS_ABERTOS),
    )[0]
    return {"equipamentos": len(AcessoDBManager().equipamentos_com_colaborador(colaborador_id)), **contagem}


def montar_historico(pessoa: dict) -> HistoricoColaborador:
    eventos: list[tuple[datetime, int, int, Evento]] = []
    com_erro: list[str] = []
    for posicao, fonte in enumerate(FONTES):
        try:
            eventos += [(e.ocorrido_em, posicao, n, e) for n, e in enumerate(fonte(pessoa))]
        except Exception:
            logger.exception("Fonte %s do histórico falhou (colaborador %s).", fonte.__name__, pessoa["id"])
            com_erro.append(fonte.__name__)
    eventos.sort(key=lambda t: t[:3], reverse=True)
    return HistoricoColaborador(_resumo(pessoa["id"]), [t[3] for t in eventos], com_erro)
