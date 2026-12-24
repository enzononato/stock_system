from typing import Literal, Optional

from pydantic import BaseModel, field_validator

from app.schemas.validators import blank_to_none, validar_email_corporativo


class UserCreate(BaseModel):
    """Conta nova: só o e-mail corporativo e o papel. Não há senha — a pessoa recebe
    um convite e cria a própria; o `username` (só para o histórico) é gerado do e-mail."""

    email: str
    role: Literal["Gestor", "Técnico", "Jovem Aprendiz", "Portaria"]
    # Cidades de câmeras que o Agente de portaria vê; ignorado para os outros papéis.
    grupos_cameras: list[str] = []

    @field_validator("grupos_cameras")
    @classmethod
    def _grupos(cls, v: list[str]) -> list[str]:
        return normalizar_grupos(v)

    @field_validator("email")
    @classmethod
    def _email(cls, v: str) -> str:
        return validar_email_corporativo(v)


class UserUpdate(BaseModel):
    # Chave obrigatória (aceita null, que limpa o e-mail).
    email: Optional[str]

    @field_validator("email")
    @classmethod
    def _email(cls, v: Optional[str]) -> Optional[str]:
        v = blank_to_none(v)
        return None if v is None else validar_email_corporativo(v)


def normalizar_grupos(grupos: list[str]) -> list[str]:
    """Apara, descarta vazios e repetidos, ordena. Cada nome tem até 100 caracteres."""
    limpos = sorted({(g or "").strip() for g in grupos} - {""})
    for g in limpos:
        if len(g) > 100:
            raise ValueError("Nome de cidade com mais de 100 caracteres.")
    return limpos


class GruposCamerasUpdate(BaseModel):
    grupos: list[str]

    @field_validator("grupos")
    @classmethod
    def _grupos(cls, v: list[str]) -> list[str]:
        return normalizar_grupos(v)


class UserResponse(BaseModel):
    id: int
    username: str
    role: str
    email: Optional[str] = None
    email_confirmado: bool = False
    senha_definida: bool = True
    totp_ativo: bool = False
    grupos_cameras: list[str] = []
