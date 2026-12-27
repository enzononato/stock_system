"""Quedas de um site ou de um link, a partir das leituras de cada minuto."""
from __future__ import annotations

from datetime import datetime
from typing import Iterable, Optional

from app.core.tempo import FUSO_BRASILIA

INTERVALO_SEGUNDOS = 60
# Uma falha sozinha é instabilidade.
MINIMO_DE_FALHAS = 2
# Uma leitura que faltou não encerra a queda; sem leitura por mais que isto, não se sabe se ela continuou.
BURACO_SEGUNDOS = 180


def achar(leituras: Iterable[tuple[float, bool, Optional[str]]], agora: float) -> list[dict]:
    """`leituras`: (momento em segundos, respondeu, motivo), da mais antiga à mais nova.

    Devolve a queda mais recente primeiro; `fim` vazio = ainda está fora.
    """
    quedas: list[dict] = []
    falhas: list[tuple[float, Optional[str]]] = []

    def encerrar(fim: Optional[float]) -> None:
        if len(falhas) >= MINIMO_DE_FALHAS:
            inicio = falhas[0][0]
            quedas.append({
                "inicio": _iso(inicio),
                "fim": None if fim is None else _iso(fim),
                "minutos": max(1, round(((agora if fim is None else fim) - inicio) / 60)),
                "motivo": falhas[0][1],
            })
        falhas.clear()

    for momento, respondeu, motivo in leituras:
        if falhas and momento - falhas[-1][0] > BURACO_SEGUNDOS:
            encerrar(falhas[-1][0] + INTERVALO_SEGUNDOS)
        if not respondeu:
            falhas.append((momento, motivo))
        elif falhas:
            encerrar(momento)
    if falhas:
        encerrar(None if agora - falhas[-1][0] <= BURACO_SEGUNDOS else falhas[-1][0] + INTERVALO_SEGUNDOS)
    return quedas[::-1]


def _iso(momento: float) -> str:
    return datetime.fromtimestamp(int(momento), FUSO_BRASILIA).isoformat()
