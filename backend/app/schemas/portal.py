"""Schemas do portal do colaborador. Nada de CPF, prioridade ou nome de quem é da TI."""
from datetime import datetime
from typing import Annotated, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator

from app.schemas.chamados import Categoria, StatusChamado, _texto, _titulo
from app.schemas.validators import validar_email


class PedidoCodigo(BaseModel):
    model_config = ConfigDict(extra="forbid")

    email: Annotated[str, Field(max_length=200)]

    @field_validator("email")
    @classmethod
    def _v_email(cls, v: str) -> str:
        return validar_email(v) or _falta("Informe o seu e-mail.")


class Entrada(PedidoCodigo):
    codigo: Annotated[str, Field(max_length=20)]

    @field_validator("codigo")
    @classmethod
    def _v_codigo(cls, v: str) -> str:
        return "".join(v.split())


class EquipamentoPortal(BaseModel):
    id: int
    descricao: str


class PessoaPortal(BaseModel):
    nome: str
    unidade_nome: Optional[str]
    equipamentos: list[EquipamentoPortal]


class NovoChamadoPortal(BaseModel):
    model_config = ConfigDict(extra="forbid")

    titulo: str
    categoria: Categoria
    descricao: Optional[str] = None
    item_id: Optional[int] = None
    # Sem conseguir trabalhar: entra com prioridade alta
    parado: bool = False

    _v_titulo = field_validator("titulo")(_titulo)
    _v_descricao = field_validator("descricao")(_texto)


class RespostaPortal(BaseModel):
    model_config = ConfigDict(extra="forbid")

    texto: str
    # "Não resolveu": só para chamado resolvido
    reabrir: bool = False

    @field_validator("texto")
    @classmethod
    def _v_resposta(cls, v: str) -> str:
        return _texto(v) or _falta("Escreva a resposta.")


class ChamadoPortalResumo(BaseModel):
    id: int
    titulo: str
    categoria: Categoria
    status: StatusChamado
    aberto_em: datetime
    atualizado_em: datetime


class PassoPortal(BaseModel):
    texto: Optional[str]
    para_status: Optional[StatusChamado]
    # Escrito pela própria pessoa; senão, é da TI
    meu: bool
    ocorrido_em: datetime


class ChamadoPortal(ChamadoPortalResumo):
    descricao: Optional[str]
    item_descricao: Optional[str]
    passos: list[PassoPortal]


def _falta(mensagem: str):
    raise ValueError(mensagem)
