"""Prazo contado só no horário de trabalho."""
from datetime import datetime, time, timedelta
from typing import Iterable, Iterator, NamedTuple, Optional

Intervalo = tuple[datetime, datetime]


class Expediente(NamedTuple):
    inicio: time
    fim: time
    # 1 = segunda a 7 = domingo
    dias: frozenset[int]


def _janelas(desde: datetime, expediente: Optional[Expediente]) -> Iterator[Intervalo]:
    """Os trechos em que o relógio anda, a partir de `desde`. Sem expediente, ele nunca para."""
    dia = desde.date()
    while True:
        if expediente is None:
            abre, fecha = datetime.combine(dia, time.min), datetime.combine(dia + timedelta(days=1), time.min)
        else:
            abre, fecha = datetime.combine(dia, expediente.inicio), datetime.combine(dia, expediente.fim)
        if (expediente is None or dia.isoweekday() in expediente.dias) and fecha > desde:
            yield max(abre, desde), fecha
        dia += timedelta(days=1)


def _fora_das_pausas(trecho: Intervalo, pausas: list[Intervalo]) -> Iterator[Intervalo]:
    comeco, fim = trecho
    for parou, voltou in pausas:
        if parou >= fim:
            break
        if voltou <= comeco:
            continue
        if parou > comeco:
            yield comeco, parou
        comeco = max(comeco, voltou)
    if comeco < fim:
        yield comeco, fim


def prazo(inicio: datetime, horas: int, expediente: Optional[Expediente], pausas: Iterable[Intervalo] = ()) -> datetime:
    """Quando terminam `horas` de trabalho contadas desde `inicio`, sem contar as pausas."""
    if expediente is not None and (not expediente.dias or expediente.inicio >= expediente.fim):
        raise ValueError("Expediente sem nenhuma hora de trabalho.")
    falta, paradas = timedelta(hours=horas), sorted(pausas)
    for janela in _janelas(inicio, expediente):
        for comeco, fim in _fora_das_pausas(janela, paradas):
            if fim - comeco >= falta:
                return comeco + falta
            falta -= fim - comeco
    raise AssertionError("inalcançável")
