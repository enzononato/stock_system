"""Schemas dos chamados da TI."""
from datetime import datetime
from typing import Annotated, Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

from app.schemas.validators import blank_to_none

Categoria = Literal["computador", "impressora", "rede", "sistema", "acesso", "telefonia", "camera", "outro"]
Prioridade = Literal["baixa", "normal", "alta", "urgente"]
StatusChamado = Literal["aberto", "em_atendimento", "aguardando", "resolvido", "cancelado"]

STATUS_ABERTOS = ("aberto", "em_atendimento", "aguardando")
STATUS_ENCERRADOS = ("resolvido", "cancelado")
# O prazo só corre nestes: aguardando a pessoa, a peça ou o fornecedor, o relógio para.
STATUS_ATIVOS = ("aberto", "em_atendimento")
PRIORIDADES = ("urgente", "alta", "normal", "baixa")
LIMITE_TEXTO = 2000


def _titulo(v: Optional[str]) -> str:
    v = " ".join((v or "").split())
    if not v:
        raise ValueError("Diga em poucas palavras o que aconteceu.")
    if len(v) > 150:
        raise ValueError("O título tem no máximo 150 caracteres.")
    return v


def _texto(v: Optional[str]) -> Optional[str]:
    v = blank_to_none(v)
    if v and len(v) > LIMITE_TEXTO:
        raise ValueError(f"O texto tem no máximo {LIMITE_TEXTO} caracteres.")
    return v


class ChamadoCreate(BaseModel):
    model_config = ConfigDict(extra="forbid")

    titulo: str
    categoria: Categoria
    descricao: Optional[str] = None
    prioridade: Prioridade = "normal"
    colaborador_id: Optional[int] = None
    item_id: Optional[int] = None
    unidade_id: Optional[int] = None

    _v_titulo = field_validator("titulo")(_titulo)
    _v_descricao = field_validator("descricao")(_texto)


class ChamadoUpdate(BaseModel):
    """Chave ausente = sem mudança; `null` limpa descrição, pessoa, equipamento e unidade."""

    model_config = ConfigDict(extra="forbid")

    titulo: Optional[str] = None
    categoria: Optional[Categoria] = None
    descricao: Optional[str] = None
    prioridade: Optional[Prioridade] = None
    colaborador_id: Optional[int] = None
    item_id: Optional[int] = None
    unidade_id: Optional[int] = None

    _v_titulo = field_validator("titulo")(_titulo)
    _v_descricao = field_validator("descricao")(_texto)

    @field_validator("categoria", "prioridade")
    @classmethod
    def _v_obrigatorios(cls, v):
        if v is None:
            raise ValueError("Escolha uma opção.")
        return v


class AndamentoCreate(BaseModel):
    """Comentário, mudança de situação ou "deixa comigo" (`assumir`)."""

    model_config = ConfigDict(extra="forbid")

    texto: Optional[str] = None
    para_status: Optional[StatusChamado] = None
    assumir: bool = False
    # Nota da TI: quem abriu pelo portal não lê nem recebe por e-mail
    interno: bool = False

    _v_texto = field_validator("texto")(_texto)

    @model_validator(mode="after")
    def _v_conteudo(self):
        if not (self.texto or self.para_status or self.assumir):
            raise ValueError("Escreva um comentário ou mude a situação.")
        if self.para_status == "resolvido" and not self.texto:
            raise ValueError("Conte como o chamado foi resolvido.")
        if self.para_status == "cancelado" and not self.texto:
            raise ValueError("Diga por que o chamado foi cancelado.")
        return self


class Andamento(BaseModel):
    id: int
    texto: Optional[str]
    para_status: Optional[StatusChamado]
    por_usuario: str
    ocorrido_em: datetime
    interno: bool
    pelo_colaborador: bool


class ChamadoResumo(BaseModel):
    id: int
    titulo: str
    categoria: Categoria
    prioridade: Prioridade
    status: StatusChamado
    colaborador_id: Optional[int]
    colaborador_nome: Optional[str]
    item_id: Optional[int]
    item_descricao: Optional[str]
    unidade_id: Optional[int]
    unidade_nome: Optional[str]
    responsavel: Optional[str]
    # `portal` = aberto pela própria pessoa
    origem: Literal["ti", "portal"]
    aberto_por: str
    aberto_em: datetime
    encerrado_em: Optional[datetime]
    atualizado_em: datetime
    # `None` = aberto antes de existir prazo
    prazo_em: Optional[datetime]
    # Passou do prazo, ou foi encerrado depois dele
    atrasado: bool


class Chamado(ChamadoResumo):
    descricao: Optional[str]
    encerrado_por: Optional[str]
    solucao: Optional[str]
    andamentos: list[Andamento]


class TotalCategoria(BaseModel):
    categoria: Categoria
    total: int


class ResumoChamados(BaseModel):
    abertos: int
    urgentes: int
    sem_responsavel: int
    # Passaram do prazo e ninguém está esperando resposta de fora
    atrasados: int
    resolvidos_30d: int
    # Dos resolvidos nos últimos 30 dias. None = nenhum com prazo.
    no_prazo_pct: Optional[int]
    # Da abertura à solução, nos resolvidos dos últimos 30 dias. None = nenhum.
    tempo_medio_horas: Optional[float]
    # Abertos nos últimos 30 dias, da categoria com mais chamados para a com menos.
    por_categoria: list[TotalCategoria]
    portal_ligado: bool


class PrazoPrioridade(BaseModel):
    prioridade: Prioridade
    horas: int = Field(ge=1, le=720)
    # Conta também à noite e no fim de semana
    corrido: bool


Hora = Annotated[str, Field(pattern=r"^([01]\d|2[0-3]):[0-5]\d$")]


class ExpedienteTI(BaseModel):
    inicio: Hora
    fim: Hora
    # 1 = segunda a 7 = domingo
    dias: list[Annotated[int, Field(ge=1, le=7)]] = Field(min_length=1)

    @field_validator("dias")
    @classmethod
    def _v_dias(cls, v: list[int]) -> list[int]:
        return sorted(set(v))

    @model_validator(mode="after")
    def _v_ordem(self):
        if self.inicio >= self.fim:
            raise ValueError("O fim do expediente precisa ser depois do início.")
        return self


class PrazosChamados(BaseModel):
    prazos: list[PrazoPrioridade]
    expediente: ExpedienteTI
    avisar_antes_min: int = Field(ge=0, le=1440)

    @field_validator("prazos")
    @classmethod
    def _v_prazos(cls, v: list[PrazoPrioridade]) -> list[PrazoPrioridade]:
        if sorted(p.prioridade for p in v) != sorted(PRIORIDADES):
            raise ValueError("Informe um prazo para cada prioridade.")
        return v
