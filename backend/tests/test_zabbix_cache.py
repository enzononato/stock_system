"""Leitura do Zabbix guardada: quem abre a tela não espera a releitura."""
import threading
import time

import pytest

from app.services import zabbix as servico

pytestmark = pytest.mark.unit


@pytest.fixture()
def guardado(monkeypatch):
    """Põe no cache uma leitura feita há `idade` segundos."""
    monkeypatch.setattr(servico, "configurado", lambda: True)

    def _por(idade: float) -> None:
        monkeypatch.setattr(servico, "_cache", (time.monotonic() - idade, {"lido_em": "antiga"}))

    return _por


def _esperar(condicao) -> None:
    limite = time.monotonic() + 5
    while not condicao():
        assert time.monotonic() < limite, "a releitura não terminou"
        time.sleep(0.01)


def test_leitura_recente_volta_na_hora_e_uma_so_releitura_roda_por_tras(monkeypatch, guardado):
    guardado(60)
    liberar, leituras = threading.Event(), []

    def _ler():
        leituras.append(1)
        assert liberar.wait(5)
        return {"lido_em": "nova"}

    monkeypatch.setattr(servico, "_ler", _ler)
    assert [servico.leitura()["lido_em"] for _ in range(5)] == ["antiga"] * 5
    liberar.set()
    _esperar(lambda: servico.leitura()["lido_em"] == "nova")
    assert len(leituras) == 1


def test_leitura_velha_demais_espera_a_nova(monkeypatch, guardado):
    guardado(servico.CACHE_VELHO_SEGUNDOS + 1)
    monkeypatch.setattr(servico, "_ler", lambda: {"lido_em": "nova"})
    assert servico.leitura()["lido_em"] == "nova"


def test_falha_na_releitura_aparece_na_proxima_vez(monkeypatch, guardado):
    guardado(60)

    def _ler():
        raise servico.ZabbixIndisponivel("fora")

    monkeypatch.setattr(servico, "_ler", _ler)
    assert servico.leitura()["lido_em"] == "antiga"
    _esperar(lambda: isinstance(servico._cache[1], Exception))
    with pytest.raises(servico.ZabbixIndisponivel):
        servico.leitura()
    # A trava foi solta: depois da falha, dá para reler.
    assert servico._relendo.acquire(timeout=5)
    servico._relendo.release()
