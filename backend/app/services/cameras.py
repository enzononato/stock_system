"""Ponte das câmeras: conversa com o go2rtc que roda no computador do CPD.

O go2rtc fica na rede da empresa e é alcançado pela VPS por um túnel WireGuard
(GO2RTC_URL, ex.: http://100.70.0.2:1984). Ele exige usuário e senha (Basic) e
guarda a senha das câmeras só no computador do CPD. Daqui só saem:
- a lista de câmeras (`/cameras.json`, gerada pelo instalador da ponte: id, nome, grupo, fala);
- o vídeo de uma câmera (`/api/ws?src=<id>`), repassado ao navegador pelo router. Pelo
  mesmo WebSocket passa a negociação WebRTC do botão de falar (a voz em si vai direto
  ao go2rtc pela porta WebRTC encaminhada na VPS).

Tudo o que vem do go2rtc é tratado como dado não confiável.
"""
from __future__ import annotations

import base64
import re
from typing import Optional

import httpx

from app.core.config import settings

# Ids gerados pelo instalador da ponte: cam_<ip com _>, e a versão _hd (imagem principal).
ID_CAMERA = re.compile(r"^cam_\d{1,3}(?:_\d{1,3}){3}$")
ID_VIDEO = re.compile(r"^cam_\d{1,3}(?:_\d{1,3}){3}(?:_hd)?$")
LIMITE_TEXTO = 80
TIMEOUT_SEGUNDOS = 5

# Transporte HTTP alternativo (testes). None = rede de verdade.
_transporte: Optional[httpx.BaseTransport] = None


class PonteNaoConfigurada(Exception):
    """GO2RTC_URL ou GO2RTC_SENHA vazios."""


class PonteIndisponivel(Exception):
    """O go2rtc não respondeu, recusou a senha ou devolveu algo inesperado."""


def configurada() -> bool:
    return bool(settings.GO2RTC_URL.strip() and settings.GO2RTC_SENHA)


def cabecalho_autorizacao() -> str:
    par = f"{settings.GO2RTC_USUARIO}:{settings.GO2RTC_SENHA}".encode("utf-8")
    return "Basic " + base64.b64encode(par).decode("ascii")


def _base() -> str:
    return settings.GO2RTC_URL.strip().rstrip("/")


def _texto(valor, padrao: str) -> str:
    texto = valor.strip() if isinstance(valor, str) else ""
    return (texto or padrao)[:LIMITE_TEXTO]


def listar_cameras() -> list[dict]:
    """Lista [{id, nome, grupo, fala}] publicada pela ponte, só com ids válidos."""
    if not configurada():
        raise PonteNaoConfigurada()
    try:
        with httpx.Client(base_url=_base(), timeout=TIMEOUT_SEGUNDOS, transport=_transporte) as cliente:
            resp = cliente.get("/cameras.json", headers={"Authorization": cabecalho_autorizacao()})
            resp.raise_for_status()
            dados = resp.json()
    except (httpx.HTTPError, ValueError) as erro:
        raise PonteIndisponivel() from erro
    if not isinstance(dados, list):
        raise PonteIndisponivel()

    cameras = []
    vistos = set()
    for item in dados:
        if not isinstance(item, dict):
            continue
        ident = item.get("id")
        if not isinstance(ident, str) or not ID_CAMERA.match(ident) or ident in vistos:
            continue
        vistos.add(ident)
        cameras.append({
            "id": ident,
            "nome": _texto(item.get("nome"), f"Câmera {ident}"),
            "grupo": _texto(item.get("grupo"), "Outras"),
            # Aparelho com saída de som (alto-falante): mostra o botão de falar.
            "fala": item.get("fala") is True,
        })
    return cameras


def url_video(ident: str) -> str:
    """Endereço WebSocket do vídeo de uma câmera no go2rtc."""
    base = _base()
    if base.startswith("https://"):
        base = "wss://" + base[len("https://"):]
    elif base.startswith("http://"):
        base = "ws://" + base[len("http://"):]
    return f"{base}/api/ws?src={ident}"
