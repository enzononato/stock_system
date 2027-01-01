"""Monitoramento: o que o Zabbix diz agora e os níveis de falha da empresa.

- GET  /api/zabbix/resumo       problemas abertos e equipamentos monitorados (Gestor e Técnico)
- GET  /api/zabbix/links        links de internet nas últimas 24 horas (Gestor e Técnico)
- GET  /api/zabbix/links/quedas  quando cada link caiu e por quanto tempo (Gestor e Técnico)
- GET  /api/zabbix/links/{id}/historico  latência, perda, disponibilidade e quedas de um link (Gestor e Técnico)
- GET  /api/zabbix/links/fora-da-lista  links que a TI não quer ver aqui (Gestor e Técnico)
- PUT e DELETE /api/zabbix/links/{id}/fora-da-lista  tira da lista e traz de volta (Gestor e Técnico)
- PUT  /api/zabbix/links/{id}   operadora, contato e endereço de um link (Gestor e Técnico)
- GET  /api/zabbix/servidores   processador, memória e discos dos servidores (Gestor e Técnico)
- GET  /api/zabbix/maquinas     computadores: antivírus, atualizações, disco e cadastro (Gestor e Técnico)
- GET  /api/zabbix/conferencia  diferenças entre o Zabbix e o cadastro (Gestor e Técnico)
- GET  /api/zabbix/graficos     processador, memória, rede e resposta ao longo do tempo (Gestor e Técnico)
- GET  /api/zabbix/quedas       quedas por dia e quem mais caiu (Gestor e Técnico)
- GET  /api/zabbix/itens/{id}   o que o Zabbix sabe de um equipamento do Patrimônio (Gestor e Técnico)
- GET  /api/zabbix/niveis       níveis de falha (Gestor e Técnico)
- POST /api/zabbix/niveis, PUT e DELETE /api/zabbix/niveis/{id}  cadastro dos níveis (Gestor)

O navegador nunca fala com o Zabbix nem recebe o token.
"""
from contextlib import contextmanager
from typing import Literal

from fastapi import APIRouter, Depends, HTTPException, Query, status

from app.db.inventory_manager_db import InventoryDBManager
from app.db.link_internet_db import LinkInternetDBManager
from app.db.nivel_falha_db import NivelFalhaDBManager, NivelRepetido
from app.db.zabbix_vinculo_db import itens_para_conferir, itens_por_host, nome_curto
from app.dependencies import (
    CurrentUser,
    get_audit_context,
    get_inventory_db,
    gestor_only,
    gestor_or_tecnico,
)
from app.schemas.sites import QuedaDe
from app.schemas.zabbix import (
    Conferencia,
    DadosOperadora,
    FichaZabbix,
    Graficos,
    HistoricoLink,
    Link,
    LinkForaDaLista,
    Maquinas,
    NivelFalha,
    NivelFalhaResponse,
    Quedas,
    ResumoZabbix,
    Servidor,
)
from app.services import zabbix, zabbix_graficos, zabbix_links, zabbix_maquinas, zabbix_servidores
from app.services.audit import AuditContext

router = APIRouter(prefix="/api/zabbix", tags=["Monitoramento"])

MSG_NAO_CONFIGURADO = "O Zabbix ainda não foi configurado neste servidor."
MSG_INDISPONIVEL = (
    "Não foi possível falar com o Zabbix. "
    "Confira se ele está no ar e se este servidor alcança a rede da empresa."
)
MSG_RECUSOU = (
    "O Zabbix recusou o pedido. Confira se o token ainda vale "
    "e se o usuário dele pode ver os equipamentos."
)
MSG_REPETIDO = "Já existe um nível com esse nome ou com essa gravidade."
MSG_NAO_ENCONTRADO = "Nível não encontrado."
MSG_LINK_NAO_ENCONTRADO = "Link não encontrado. Ele pode ter saído do Zabbix."


Periodo = Literal["1h", "6h", "24h", "7d", "30d"]


def get_nivel_falha_db() -> NivelFalhaDBManager:
    return NivelFalhaDBManager()


@contextmanager
def _erros_do_zabbix():
    """Falha do Zabbix vira 503 com o que a pessoa deve conferir."""
    try:
        yield
    except zabbix.ZabbixNaoConfigurado:
        raise HTTPException(status.HTTP_503_SERVICE_UNAVAILABLE, MSG_NAO_CONFIGURADO)
    except zabbix.ZabbixRecusou:
        raise HTTPException(status.HTTP_503_SERVICE_UNAVAILABLE, MSG_RECUSOU)
    except zabbix.ZabbixIndisponivel:
        raise HTTPException(status.HTTP_503_SERVICE_UNAVAILABLE, MSG_INDISPONIVEL)


def _com_nivel(problemas: list[dict], db: NivelFalhaDBManager) -> list[dict]:
    """Os níveis entram fora do cache: mudar um nível vale na próxima leitura da tela."""
    niveis = db.listar()
    return [{**p, "nivel": zabbix.nivel_do_problema(p["severidade"], niveis)} for p in problemas]


@router.get("/resumo", response_model=ResumoZabbix)
def obter_resumo(
    _: CurrentUser = Depends(gestor_or_tecnico),
    db: NivelFalhaDBManager = Depends(get_nivel_falha_db),
):
    with _erros_do_zabbix():
        dados = zabbix.resumo()
    return {**dados, "problemas": _com_nivel(dados["problemas"], db)}


@router.get("/links", response_model=list[Link])
def listar_links(_: CurrentUser = Depends(gestor_or_tecnico)):
    with _erros_do_zabbix():
        lidos = zabbix_links.links()
    # Fora do cache: a operadora trocada aparece na próxima leitura da tela.
    operadoras = LinkInternetDBManager().todos()
    return [{**link, **operadoras.get(link["equipamento"]["id"], {})} for link in lidos]


@router.get("/links/quedas", response_model=list[QuedaDe])
def quedas_dos_links(dias: int = Query(7, ge=1, le=30), _: CurrentUser = Depends(gestor_or_tecnico)):
    with _erros_do_zabbix():
        return zabbix_links.quedas(dias)


@router.get("/links/{link_id}/historico", response_model=HistoricoLink)
def historico_do_link(
    link_id: str,
    periodo: Literal["1h", "6h", "24h", "3d", "7d"] = "24h",
    _: CurrentUser = Depends(gestor_or_tecnico),
):
    with _erros_do_zabbix():
        dados = zabbix_links.historico(link_id, periodo)
    if dados is None:
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_LINK_NAO_ENCONTRADO)
    return dados


@router.put("/links/{link_id}", response_model=DadosOperadora)
def guardar_operadora(
    link_id: str,
    body: DadosOperadora,
    _: CurrentUser = Depends(gestor_or_tecnico),
    ctx: AuditContext = Depends(get_audit_context),
):
    with _erros_do_zabbix():
        link = zabbix_links.localizar(link_id)
    if link is None:
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_LINK_NAO_ENCONTRADO)
    LinkInternetDBManager().definir(ctx, link_id, body.model_dump())
    return body


@router.get("/links/fora-da-lista", response_model=list[LinkForaDaLista])
def links_fora_da_lista(_: CurrentUser = Depends(gestor_or_tecnico)):
    return LinkInternetDBManager().fora_da_lista()


@router.put("/links/{link_id}/fora-da-lista", status_code=status.HTTP_204_NO_CONTENT)
def tirar_da_lista(
    link_id: str,
    _: CurrentUser = Depends(gestor_or_tecnico),
    ctx: AuditContext = Depends(get_audit_context),
):
    with _erros_do_zabbix():
        link = zabbix_links.localizar(link_id)
    if link is None:
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_LINK_NAO_ENCONTRADO)
    LinkInternetDBManager().tirar_da_lista(ctx, link_id, link["nome"])


@router.delete("/links/{link_id}/fora-da-lista", status_code=status.HTTP_204_NO_CONTENT)
def devolver_a_lista(
    link_id: str,
    _: CurrentUser = Depends(gestor_or_tecnico),
    ctx: AuditContext = Depends(get_audit_context),
):
    if not LinkInternetDBManager().devolver_a_lista(ctx, link_id):
        raise HTTPException(status.HTTP_404_NOT_FOUND, "Este link já está na lista.")


@router.get("/servidores", response_model=list[Servidor])
def listar_servidores(_: CurrentUser = Depends(gestor_or_tecnico)):
    with _erros_do_zabbix():
        return zabbix_servidores.servidores()


@router.get("/maquinas", response_model=Maquinas)
def listar_maquinas(_: CurrentUser = Depends(gestor_or_tecnico)):
    with _erros_do_zabbix():
        equipamentos = zabbix.resumo()["equipamentos"]
        leituras = zabbix_maquinas.maquinas()
    itens = itens_por_host()
    return {
        "maquinas": [
            {**leituras[e["id"]], "equipamento": e, "item": itens.get(nome_curto(e["nome"]))}
            for e in equipamentos if e["id"] in leituras
        ]
    }


@router.get("/conferencia", response_model=Conferencia)
def conferir_inventario(_: CurrentUser = Depends(gestor_or_tecnico)):
    with _erros_do_zabbix():
        equipamentos = zabbix.resumo()["equipamentos"]
    return zabbix_maquinas.conferir(itens_para_conferir(list(zabbix_maquinas.TIPOS_CONFERIDOS)), equipamentos)


@router.get("/itens/{item_id}", response_model=FichaZabbix)
def ficha_do_item(
    item_id: int,
    _: CurrentUser = Depends(gestor_or_tecnico),
    inv: InventoryDBManager = Depends(get_inventory_db),
    db: NivelFalhaDBManager = Depends(get_nivel_falha_db),
):
    item = inv.get_item(item_id)
    if not item:
        raise HTTPException(status.HTTP_404_NOT_FOUND, "Item não encontrado.")
    with _erros_do_zabbix():
        dados = zabbix.resumo()
    vinculo, equipamento = zabbix_maquinas.localizar(item, dados["equipamentos"])
    if equipamento is None:
        return {"vinculo": None, "equipamento": None, "problemas": [], "maquina": None}
    return {
        "vinculo": vinculo,
        "equipamento": equipamento,
        "problemas": _com_nivel([p for p in dados["problemas"] if p["equipamento"]["id"] == equipamento["id"]], db),
        "maquina": zabbix_maquinas.maquina(equipamento["id"]),
    }


@router.get("/itens/{item_id}/graficos", response_model=Graficos)
def graficos_do_item(
    item_id: int,
    periodo: Periodo = "24h",
    _: CurrentUser = Depends(gestor_or_tecnico),
    inv: InventoryDBManager = Depends(get_inventory_db),
):
    item = inv.get_item(item_id)
    if not item:
        raise HTTPException(status.HTTP_404_NOT_FOUND, "Item não encontrado.")
    with _erros_do_zabbix():
        _vinculo, equipamento = zabbix_maquinas.localizar(item, zabbix.resumo()["equipamentos"])
        return zabbix_graficos.do_equipamento(equipamento, periodo)


@router.get("/graficos", response_model=Graficos)
def graficos_do_grupo(
    grupo: Literal["servidores", "links"],
    periodo: Periodo = "24h",
    _: CurrentUser = Depends(gestor_or_tecnico),
):
    with _erros_do_zabbix():
        return zabbix_graficos.do_grupo(grupo, periodo)


@router.get("/quedas", response_model=Quedas)
def listar_quedas(dias: int = Query(7, ge=1, le=30), _: CurrentUser = Depends(gestor_or_tecnico)):
    with _erros_do_zabbix():
        return zabbix_graficos.quedas(dias)


@router.get("/niveis", response_model=list[NivelFalhaResponse])
def listar_niveis(
    _: CurrentUser = Depends(gestor_or_tecnico),
    db: NivelFalhaDBManager = Depends(get_nivel_falha_db),
):
    return db.listar()


@router.post("/niveis", response_model=NivelFalhaResponse, status_code=status.HTTP_201_CREATED)
def criar_nivel(
    body: NivelFalha,
    _: CurrentUser = Depends(gestor_only),
    db: NivelFalhaDBManager = Depends(get_nivel_falha_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    try:
        return db.criar(ctx, body.model_dump())
    except NivelRepetido:
        raise HTTPException(status.HTTP_409_CONFLICT, MSG_REPETIDO)


@router.put("/niveis/{nivel_id}", response_model=NivelFalhaResponse)
def atualizar_nivel(
    nivel_id: int,
    body: NivelFalha,
    _: CurrentUser = Depends(gestor_only),
    db: NivelFalhaDBManager = Depends(get_nivel_falha_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    try:
        nivel = db.atualizar(ctx, nivel_id, body.model_dump())
    except NivelRepetido:
        raise HTTPException(status.HTTP_409_CONFLICT, MSG_REPETIDO)
    if nivel is None:
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_NAO_ENCONTRADO)
    return nivel


@router.delete("/niveis/{nivel_id}", status_code=status.HTTP_204_NO_CONTENT)
def apagar_nivel(
    nivel_id: int,
    _: CurrentUser = Depends(gestor_only),
    db: NivelFalhaDBManager = Depends(get_nivel_falha_db),
    ctx: AuditContext = Depends(get_audit_context),
):
    if not db.apagar(ctx, nivel_id):
        raise HTTPException(status.HTTP_404_NOT_FOUND, MSG_NAO_ENCONTRADO)
