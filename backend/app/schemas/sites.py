"""Schemas dos sites acompanhados."""
import ipaddress
from datetime import date
from typing import Literal, Optional
from urllib.parse import urlsplit

from pydantic import BaseModel, ConfigDict, field_validator

SituacaoSite = Literal["no_ar", "instavel", "fora", "sem_dados", "pausado"]


def endereco_proibido(host: str) -> bool:
    """O próprio servidor e a rede interna da máquina virtual não são sites da empresa."""
    if host.lower().rstrip(".") == "localhost":
        return True
    try:
        ip = ipaddress.ip_address(host)
    except ValueError:
        return False
    return ip.is_loopback or ip.is_link_local or ip.is_unspecified or ip.is_multicast


def endereco_http(v: str, protocolo: str = "https", exemplo: str = "https://www.revalle.com.br") -> str:
    """Endereço http ou https sem usuário nem senha; sem protocolo, entra o padrão."""
    v = v.strip()
    if "://" not in v:
        v = f"{protocolo}://{v}"
    erro = f"Informe um endereço válido, como {exemplo}."
    try:
        partes = urlsplit(v)
        host, _ = partes.hostname, partes.port
    except ValueError:
        raise ValueError(erro)
    if partes.scheme not in ("http", "https") or not host or any(c.isspace() for c in v) or len(v) > 500:
        raise ValueError(erro)
    if partes.username or partes.password:
        raise ValueError("Não coloque usuário nem senha no endereço.")
    return v


class SiteDados(BaseModel):
    model_config = ConfigDict(extra="forbid")

    nome: str
    url: str
    ativo: bool = True

    @field_validator("nome")
    @classmethod
    def _nome(cls, v: str) -> str:
        v = " ".join(v.split())
        if not v:
            raise ValueError("Dê um nome para o site.")
        if len(v) > 80:
            raise ValueError("O nome do site tem no máximo 80 caracteres.")
        return v

    @field_validator("url")
    @classmethod
    def _url(cls, v: str) -> str:
        v = endereco_http(v)
        if endereco_proibido(urlsplit(v).hostname):
            raise ValueError("Este endereço é do próprio servidor. Informe o endereço do site.")
        return v


class PontoSite(BaseModel):
    """Meia hora de visitas."""

    inicio: str
    tempo_ms: Optional[int]
    visitas: int
    falhas: int


class Queda(BaseModel):
    """Duas ou mais leituras seguidas sem resposta."""

    inicio: str
    # `None` = ainda está fora.
    fim: Optional[str]
    minutos: int
    motivo: Optional[str]


class QuedaDe(Queda):
    """Queda numa lista com vários sites ou links."""

    id: str
    nome: str


class PontoHistorico(PontoSite):
    tempo_ms: Optional[float]
    # A resposta mais lenta do trecho.
    pico_ms: Optional[float]


class Historico(BaseModel):
    """Um site ou link num período. `None` = sem leitura."""

    passo_minutos: int
    disponibilidade_pct: Optional[float]
    media_ms: Optional[float]
    menor_ms: Optional[float]
    maior_ms: Optional[float]
    # Quando as leituras começaram, se foi dentro do período.
    leituras_desde: Optional[str]
    serie: list[PontoHistorico]
    quedas: list[Queda]


class Site(BaseModel):
    id: int
    nome: str
    url: str
    ativo: bool
    # Por que a última visita não chegou ao site. Não é falha dele.
    aviso: Optional[str]
    # Até quando valem o certificado de segurança e o domínio. `None` = não se sabe.
    certificado_ate: Optional[date]
    dominio_ate: Optional[date]
    situacao: SituacaoSite
    verificado_em: Optional[str]
    http_status: Optional[int]
    tempo_ms: Optional[int]
    erro: Optional[str]
    # Das últimas 24 horas; None = nenhuma visita.
    disponibilidade_pct: Optional[float]
    serie: list[PontoSite]
