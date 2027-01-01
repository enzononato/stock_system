"""Schemas dos limites e alertas do monitoramento."""
from datetime import datetime
from typing import Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

from app.schemas.validators import validar_email

Medida = Literal[
    "processador", "memoria", "disco", "servidor_fora", "link_fora", "link_lento", "energia", "zabbix_fora",
    "site_fora", "site_lento", "site_certificado", "site_dominio",
]
Gravidade = Literal["atencao", "critico"]

# Medidas em que basta acontecer: não há número para comparar.
SEM_VALOR = ("servidor_fora", "link_fora", "zabbix_fora", "site_fora")
# Aqui o valor são os dias que faltam: o alerta vem quando ele fica pequeno.
VENCIMENTOS = ("site_certificado", "site_dominio")
MAXIMO_EMAILS = 20
_MAXIMO = {"link_lento": 10_000, "site_lento": 10_000, "site_certificado": 365, "site_dominio": 365}


class Limite(BaseModel):
    """`alvo_id` vazio = vale para todos; o limite de um alvo só vale no lugar do geral."""

    model_config = ConfigDict(extra="forbid")

    medida: Medida
    alvo_id: Optional[str] = Field(None, max_length=100)
    alvo_nome: Optional[str] = Field(None, max_length=150)
    # Porcentagem; na internet e no site lentos, milissegundos; nos vencimentos, dias.
    valor: Optional[int] = None
    duracao_min: int = Field(ge=0, le=1440)
    gravidade: Gravidade
    ativo: bool = True
    avisar_email: bool = True
    abrir_chamado: bool = False

    @field_validator("alvo_id", "alvo_nome")
    @classmethod
    def _texto(cls, v: Optional[str]) -> Optional[str]:
        return (v or "").strip() or None

    @model_validator(mode="after")
    def _conferir(self) -> "Limite":
        if self.medida in SEM_VALOR:
            self.valor = None
        else:
            maximo = _MAXIMO.get(self.medida, 100)
            if self.valor is None or not 1 <= self.valor <= maximo:
                raise ValueError(f"O limite precisa ficar entre 1 e {maximo}.")
        if self.medida == "zabbix_fora" and self.alvo_id:
            raise ValueError("Este limite vale para o Zabbix inteiro.")
        if self.alvo_id is None:
            self.alvo_nome = None
        elif self.alvo_nome is None:
            raise ValueError("Diga para qual equipamento ou unidade o limite vale.")
        return self


class LimiteResponse(Limite):
    id: int


class Alerta(BaseModel):
    """Datas em horário de Brasília."""

    id: int
    medida: Medida
    alvo_id: str
    alvo_nome: str
    local: Optional[str]
    gravidade: Gravidade
    valor: Optional[int]
    pior_valor: Optional[int]
    limite: Optional[int]
    detalhe: Optional[str]
    # O que aconteceu, numa frase pronta para a tela.
    texto: str
    desde: datetime
    encerrado_em: Optional[datetime]
    chamado_id: Optional[int]


class AlertasAbertos(BaseModel):
    alertas: list[Alerta]
    # Última conferência que deu certo (UTC). `None` = nunca rodou neste servidor.
    conferido_em: Optional[datetime]


class Destinatarios(BaseModel):
    model_config = ConfigDict(extra="forbid")

    emails: list[str] = Field(max_length=MAXIMO_EMAILS)

    @field_validator("emails")
    @classmethod
    def _emails(cls, v: list[str]) -> list[str]:
        return sorted({email for email in (validar_email(e) for e in v) if email})
