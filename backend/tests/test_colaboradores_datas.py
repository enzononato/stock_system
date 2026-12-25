"""Datas do RH: leitura de texto ou data da base Postgres e exposição na API."""
from datetime import date, datetime

import pytest

pytestmark = pytest.mark.unit


@pytest.mark.parametrize("valor,esperado", [
    (date(2020, 3, 2), date(2020, 3, 2)),
    (datetime(2020, 3, 2, 10, 30), date(2020, 3, 2)),
    ("2020-03-02", date(2020, 3, 2)),
    ("2020-03-02 00:00:00", date(2020, 3, 2)),
    ("02/03/2020", date(2020, 3, 2)),
    ("", None), (None, None), ("em breve", None), (45000, None),
])
def test_dia(valor, esperado):
    from app.services.colaboradores_source import dia

    assert dia(valor) == esperado


def test_descobre_a_coluna_de_admissao():
    from app.services.colaboradores_source import descobrir_colunas

    assert descobrir_colunas(["CPF", "Nome", "Data Admissão"])["admissao"] == "Data Admissão"
