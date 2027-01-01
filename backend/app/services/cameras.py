"""Ponte das câmeras: conversa com o go2rtc que roda no computador do CPD.

O go2rtc fica na rede da empresa e é alcançado pela VPS por um túnel WireGuard
(GO2RTC_URL, ex.: http://100.70.0.2:1984). Ele exige usuário e senha (Basic) e
guarda a senha das câmeras só no computador do CPD. Daqui só saem:
- a lista de câmeras (`/cameras.json`, gerada pelo instalador da ponte: id, nome, grupo);
- o vídeo de uma câmera (`/api/ws?src=<id>`), repassado ao navegador pelo router.

Tudo o que vem do go2rtc é tratado como dado não confiável.
"""
from __future__ import annotations

import base64
import json
import re
import threading
import time
from typing import Optional

import httpx

from app.core.config import settings

# Ids gerados pelo instalador da ponte: cam_<ip com _> para uma câmera ligada direto na rede,
# cam_<ip com _>_c<canal> para um canal de gravador (DVR/NVR), e a versão _hd (imagem principal).
ID_CAMERA = re.compile(r"^cam_\d{1,3}(?:_\d{1,3}){3}(?:_c\d{1,3})?$")
ID_VIDEO = re.compile(r"^cam_\d{1,3}(?:_\d{1,3}){3}(?:_c\d{1,3})?(?:_hd)?$")
LIMITE_TEXTO = 80
TIMEOUT_SEGUNDOS = 5

# Transporte HTTP alternativo (testes). None = rede de verdade.
_transporte: Optional[httpx.BaseTransport] = None

# Lista guardada por pouco tempo para conferir, a cada vídeo aberto, a cidade da câmera.
CACHE_LISTA_SEGUNDOS = 60
# Falha da ponte guardada por pouco tempo: sem isso, cada vídeo de cada porteiro esperaria
# o próprio pedido (até 5 s) com a ponte fora do ar, ocupando o pool de threads.
CACHE_FALHA_SEGUNDOS = 10
_cache_lista: Optional[tuple[float, "list[dict] | Exception"]] = None
_trava_cache = threading.Lock()

# Codecs de áudio que o navegador anuncia ao go2rtc (`{"type":"mse","value":"..."}`).
_PREFIXOS_AUDIO = ("mp4a", "opus", "flac", "alaw", "ulaw")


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
    """Lista [{id, nome, grupo}] publicada pela ponte, só com ids válidos."""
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


def listar_cameras_cache() -> list[dict]:
    """`listar_cameras()` reaproveitada por até 60 s (abrir 32 vídeos não faz 32 pedidos à ponte)."""
    global _cache_lista
    with _trava_cache:
        agora = time.monotonic()
        if _cache_lista is not None:
            momento, valor = _cache_lista
            validade = CACHE_FALHA_SEGUNDOS if isinstance(valor, Exception) else CACHE_LISTA_SEGUNDOS
            if agora - momento < validade:
                if isinstance(valor, Exception):
                    raise type(valor)()
                return valor
        try:
            lista = listar_cameras()
        except (PonteNaoConfigurada, PonteIndisponivel) as erro:
            _cache_lista = (agora, erro)
            raise
        _cache_lista = (agora, lista)
        return lista


def id_base(src: str) -> str:
    """Id da câmera sem o `_hd` da imagem principal."""
    return src[: -len("_hd")] if src.endswith("_hd") else src


def aplicar_nomes(cameras: list[dict], nomes: dict[str, str]) -> list[dict]:
    """Troca o nome das câmeras renomeadas pela equipe; o da ponte vai em `nome_original`."""
    return [
        {**c, "nome": nomes[c["id"]], "nome_original": c["nome"]} if c["id"] in nomes else c
        for c in cameras
    ]


def filtrar_por_grupos(cameras: list[dict], grupos: Optional[set[str]]) -> list[dict]:
    """`grupos` None = sem restrição (Gestor e Técnico)."""
    if grupos is None:
        return cameras
    return [c for c in cameras if c["grupo"] in grupos]


def pedido_sem_audio(texto: str) -> Optional[str]:
    """Pedido do navegador refeito sem áudio, ou None para descartar.

    Só passa o pedido que o player manda (`{"type": "mse", "value": "<codecs>"}`, com as
    chaves exatamente assim), reconstruído do zero e sem os codecs de áudio. Qualquer
    outra mensagem (outro `type`, chaves em outra caixa, binário) é descartada: o
    go2rtc aceita outros formatos que trariam o áudio de volta."""
    try:
        dados = json.loads(texto)
    except ValueError:
        return None
    if not isinstance(dados, dict) or not isinstance(dados.get("value"), str):
        return None
    if any(k.lower() == "type" for k in dados if k != "type") or dados.get("type") != "mse":
        return None
    if any(k.lower() == "value" for k in dados if k != "value"):
        return None
    codecs = [c for c in dados["value"].split(",") if c.strip() and not c.strip().lower().startswith(_PREFIXOS_AUDIO)]
    return json.dumps({"type": "mse", "value": ",".join(codecs)})
