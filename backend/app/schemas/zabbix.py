"""Schemas do monitoramento (Zabbix) e dos níveis de falha."""
from typing import Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator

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
    reconhecido: bool
    desde: str
    equipamento: EquipamentoRef


class ResumoZabbix(BaseModel):
    lido_em: str
    problemas: list[Problema]
    equipamentos: list[EquipamentoMonitorado]
