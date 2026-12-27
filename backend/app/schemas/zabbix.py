"""Schemas do monitoramento (Zabbix) e dos níveis de falha."""
from datetime import date
from typing import Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator

from app.schemas.sites import PontoSite, endereco_http

# Tons de `StatusPill` no frontend.
Tom = Literal["danger", "maintenance", "pending", "loaned", "available", "neutral"]
Situacao = Literal["no_ar", "fora", "manutencao", "sem_dados"]


class NivelFalha(BaseModel):
    """Nível cadastrado pelo Gestor. `severidade_min` é a menor gravidade do Zabbix que ele cobre."""

    model_config = ConfigDict(extra="forbid")

    nome: str
    descricao: Optional[str] = None
    tom: Tom
    severidade_min: int = Field(ge=0, le=5)

    @field_validator("nome")
    @classmethod
    def _nome(cls, v: str) -> str:
        v = " ".join(v.split())
        if not v:
            raise ValueError("Dê um nome para o nível.")
        if len(v) > 40:
            raise ValueError("O nome do nível tem no máximo 40 caracteres.")
        return v

    @field_validator("descricao")
    @classmethod
    def _descricao(cls, v: Optional[str]) -> Optional[str]:
        v = (v or "").strip()
        if len(v) > 200:
            raise ValueError("A orientação tem no máximo 200 caracteres.")
        return v or None


class NivelFalhaResponse(NivelFalha):
    id: int


class EquipamentoRef(BaseModel):
    id: str
    nome: str
    tipo: str
    local: Optional[str]


class EquipamentoMonitorado(EquipamentoRef):
    ip: Optional[str]
    situacao: Situacao
    latencia_ms: Optional[float]
    problemas: int


class Problema(BaseModel):
    id: str
    nome: str
    severidade: int
    nivel: Optional[NivelFalhaResponse]
    seguranca: bool
    # Nome do antivírus que explica o Defender desligado (não é falha).
    outro_antivirus: Optional[str]
    reconhecido: bool
    desde: str
    equipamento: EquipamentoRef


class PontoLink(PontoSite):
    """Um trecho de ping: 15 minutos nas últimas 24 horas, de 1 minuto a 1 hora no histórico."""

    tempo_ms: Optional[float]
    # A leitura mais lenta do trecho.
    pico_ms: Optional[float]


class DadosOperadora(BaseModel):
    """O que o Zabbix não sabe do link. Em branco = sem informação."""

    model_config = ConfigDict(extra="forbid")

    operadora: Optional[str] = None
    contato: Optional[str] = None
    # Tela do roteador; sem ele, o botão Abrir usa o IP do link.
    endereco: Optional[str] = None

    @field_validator("operadora", "contato")
    @classmethod
    def _texto(cls, v: Optional[str], info) -> Optional[str]:
        v = " ".join((v or "").split())
        nome, limite = {"operadora": ("A operadora", 80), "contato": ("O contato", 120)}[info.field_name]
        if len(v) > limite:
            raise ValueError(f"{nome} tem no máximo {limite} caracteres.")
        return v or None

    @field_validator("endereco")
    @classmethod
    def _endereco(cls, v: Optional[str]) -> Optional[str]:
        return endereco_http(v, "http", "http://192.168.0.1") if (v or "").strip() else None


class Link(BaseModel):
    """Últimas 24 horas de um link de internet."""

    equipamento: EquipamentoMonitorado
    operadora: Optional[str] = None
    contato: Optional[str] = None
    endereco: Optional[str] = None
    disponibilidade_pct: Optional[float]
    # Quando caiu ou voltou pela última vez; `None` = o Zabbix nunca viu mudar.
    desde: Optional[str]
    serie: list[PontoLink]


class HistoricoLink(BaseModel):
    """Um link num período. `None` = sem leitura."""

    equipamento: EquipamentoMonitorado
    passo_minutos: int
    # Minutos em que respondeu a pelo menos um dos testes.
    disponibilidade_pct: Optional[float]
    # Testes que ficaram sem resposta.
    perda_pct: Optional[float]
    media_ms: Optional[float]
    menor_ms: Optional[float]
    maior_ms: Optional[float]
    # Quando as leituras começaram, se foi dentro do período.
    leituras_desde: Optional[str]
    serie: list[PontoLink]


class Disco(BaseModel):
    nome: str
    usado_pct: int


class Servidor(BaseModel):
    """Uso agora de um servidor ou máquina virtual; `None` = sem leitura recente."""

    equipamento: EquipamentoMonitorado
    cpu_pct: Optional[int]
    memoria_pct: Optional[int]
    # Do mais cheio ao mais vazio.
    discos: list[Disco]


class ResumoZabbix(BaseModel):
    lido_em: str
    problemas: list[Problema]
    equipamentos: list[EquipamentoMonitorado]


Pendencia = Literal[
    "sem_antivirus", "sem_atualizacao", "windows_sem_suporte", "windows_nao_ativado", "sem_bitlocker", "disco_cheio"
]


class LeituraMaquina(BaseModel):
    """`None` = o Zabbix não tem leitura recente do campo."""

    sistema: Optional[str]
    memoria_gb: Optional[int]
    disco_total_gb: Optional[int]
    disco_usado_pct: Optional[int]
    antivirus: Optional[str]
    dias_sem_atualizacao: Optional[int]
    bitlocker: Optional[bool]
    ativado: Optional[bool]
    ligado_desde: Optional[str]
    lido_em: Optional[str]
    pendencias: list[Pendencia]


class ItemVinculado(BaseModel):
    id: int
    colaborador: Optional[str]
    revenda: Optional[str]


class Maquina(LeituraMaquina):
    equipamento: EquipamentoMonitorado
    # Cadastro do Patrimônio com o mesmo Host.
    item: Optional[ItemVinculado]


class Maquinas(BaseModel):
    maquinas: list[Maquina]


class ItemConferido(BaseModel):
    id: int
    tipo: str
    brand: Optional[str]
    model: Optional[str]
    host: Optional[str]
    ip: Optional[str]
    revenda: Optional[str]
    status: str
    colaborador: Optional[str]


class ItemForaDoZabbix(ItemConferido):
    # ambiguo = o Zabbix tem mais de um equipamento com esse nome ou IP.
    motivo: Literal["sem_identificacao", "nao_encontrado", "ambiguo"]


class CadastroRepetido(BaseModel):
    equipamento: EquipamentoMonitorado
    itens: list[ItemConferido]


class Conferencia(BaseModel):
    # Equipamentos com exatamente um cadastro.
    conferidos: int
    sem_cadastro: list[EquipamentoMonitorado]
    fora_do_zabbix: list[ItemForaDoZabbix]
    repetidos: list[CadastroRepetido]


class MedidasEquipamento(BaseModel):
    """Um valor por momento em cada medida; `None` = sem leitura. Medida ausente = o Zabbix não tem."""

    equipamento: EquipamentoMonitorado
    medidas: dict[
        Literal["cpu_pct", "memoria_pct", "entrada_mbps", "saida_mbps", "resposta_ms", "sem_resposta_pct"],
        list[Optional[float]],
    ]


class Graficos(BaseModel):
    passo_minutos: int
    # Começo de cada ponto, do mais antigo ao mais recente.
    momentos: list[str]
    equipamentos: list[MedidasEquipamento]


class QuedasDia(BaseModel):
    dia: date
    quedas: int


class QuedasEquipamento(BaseModel):
    equipamento: EquipamentoMonitorado
    quedas: int
    minutos_fora: int


class Quedas(BaseModel):
    """Quem parou de responder ao ping, sem os computadores (desligar é rotina)."""

    por_dia: list[QuedasDia]
    # Os que mais caíram primeiro.
    equipamentos: list[QuedasEquipamento]


class FichaZabbix(BaseModel):
    """O que o Zabbix sabe de um equipamento do Patrimônio. Tudo vazio = não localizado."""

    vinculo: Optional[Literal["host", "ip"]]
    equipamento: Optional[EquipamentoMonitorado]
    problemas: list[Problema]
    maquina: Optional[LeituraMaquina]
