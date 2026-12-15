from datetime import datetime, timedelta

import pytest

from app.dependencies import CurrentUser
from app.routers import coletor


@pytest.mark.unit
def test_andamento_retorna_usuario_windows_da_coleta_recebida(monkeypatch):
    class Banco:
        def por_id(self, coleta_id):
            return {
                "criado_por_id": 1,
                "expira_em": datetime.utcnow() + timedelta(minutes=5),
                "recebido_em": datetime.utcnow(),
                "dados": {"versao_coletor": "1", "usuario_windows": "  REVALLE\\tecnico  "},
            }

        def correspondencias(self, serial, macs, anydesk):
            return []

    monkeypatch.setattr(coletor, "ColetaDBManager", Banco)
    resultado = coletor.andamento(1, CurrentUser(id=1, username="tecnico", role="Técnico"))
    assert resultado["status"] == "recebido"
    assert resultado["campos"]["usuario_windows"] == "REVALLE\\tecnico"
