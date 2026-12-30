from datetime import datetime

from pydantic import BaseModel, field_validator, model_validator

from app.services.cameras import ID_CAMERA

MAX_CAMERAS = 32


class TelaCameras(BaseModel):
    """Tela salva: nome (1 a 60 caracteres), quadros da grade e câmeras (1 a 32, sem `_hd`)."""

    nome: str
    divisao: int
    cameras: list[str]

    @field_validator("nome")
    @classmethod
    def _nome(cls, v: str) -> str:
        v = (v or "").strip()
        if not v:
            raise ValueError("Dê um nome para a tela.")
        if len(v) > 60:
            raise ValueError("O nome da tela tem no máximo 60 caracteres.")
        return v

    @field_validator("divisao")
    @classmethod
    def _divisao(cls, v: int) -> int:
        if not 1 <= v <= MAX_CAMERAS:
            raise ValueError(f"A tela tem de 1 a {MAX_CAMERAS} quadros.")
        return v

    @field_validator("cameras")
    @classmethod
    def _cameras(cls, v: list[str]) -> list[str]:
        if not v:
            raise ValueError("Escolha ao menos uma câmera.")
        if len(v) > MAX_CAMERAS:
            raise ValueError(f"No máximo {MAX_CAMERAS} câmeras por tela.")
        if len(set(v)) != len(v):
            raise ValueError("A mesma câmera aparece mais de uma vez.")
        if any(not ID_CAMERA.match(c) for c in v):
            raise ValueError("Câmera inválida.")
        return v

    @model_validator(mode="after")
    def _cabe(self) -> "TelaCameras":
        if len(self.cameras) > self.divisao:
            raise ValueError("Há mais câmeras do que quadros na tela.")
        return self


class TelaCamerasResponse(BaseModel):
    id: int
    nome: str
    divisao: int
    cameras: list[str]
    atualizado_em: datetime
