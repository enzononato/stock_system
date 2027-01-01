"""O contêiner sobe a API com um usuário comum (backend/entrada.sh)."""
from pathlib import Path

import pytest

pytestmark = pytest.mark.unit
RAIZ = Path(__file__).resolve().parents[1]


def test_contêiner_troca_de_usuario_antes_de_subir_a_api():
    dockerfile = (RAIZ / "Dockerfile").read_text(encoding="utf-8")
    assert 'ENTRYPOINT ["/usr/bin/tini", "--", "./entrada.sh"]' in dockerfile
    script = (RAIZ / "entrada.sh").read_text(encoding="utf-8")
    assert script.startswith("#!/bin/sh\n")
    assert "setpriv --reuid=app" in script


def test_script_sem_fim_de_linha_do_windows():
    assert b"\r" not in (RAIZ / "entrada.sh").read_bytes()
