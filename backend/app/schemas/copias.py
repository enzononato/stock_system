"""Schemas da cópia de segurança."""
from datetime import datetime
from typing import Literal, Optional

from pydantic import BaseModel


class Copia(BaseModel):
    id: int
    status: Literal["em_andamento", "ok", "erro"]
    iniciada_em: datetime
    terminada_em: Optional[datetime]
    # Falso quando a cópia falhou ou o arquivo já foi apagado por ser antigo
    disponivel: bool
    tamanho_bytes: Optional[int]
    registros: Optional[int]
    anexos: Optional[int]
    fora_do_servidor: Optional[bool]
    erro: Optional[str]
    pedida_por: Optional[str]


class Copias(BaseModel):
    horario: str
    manter: int
    lugar_externo: bool
    # O que está errado agora; None = em dia
    problema: Optional[str]
    copias: list[Copia]


class BaixarCopia(BaseModel):
    senha: str
