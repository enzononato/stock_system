"""Cópia de segurança: o que é copiado volta igual, e a falha aparece para o Gestor."""
import zipfile
from datetime import timedelta
from pathlib import Path

import pytest

from app.core import config
from app.core.tempo import agora_local
from tests.fixtures_auth import linhas_auditoria

pytestmark = pytest.mark.integration
URL = "/api/copias"


@pytest.fixture
def arquivos(client, tmp_path, monkeypatch):
    """Pasta de arquivos própria, com um termo assinado dentro."""
    monkeypatch.setattr(config.settings, "LOCAL_STORAGE_PATH", str(tmp_path / "storage"))
    monkeypatch.setattr(config.settings, "STORAGE_BACKEND", "local")
    monkeypatch.setattr(config.settings, "COPIA_PASTA", "")
    monkeypatch.setattr(config.settings, "COPIA_S3_BUCKET", "")
    termo = tmp_path / "storage" / "termos_assinados" / "termo-1.pdf"
    termo.parent.mkdir(parents=True)
    termo.write_bytes(b"%PDF assinado")
    return tmp_path / "storage"


@pytest.fixture
def servico():
    from app.services import copia_seguranca

    return copia_seguranca


def _ler(sql: str) -> list[dict]:
    from app.db.database_mysql import get_cursor

    with get_cursor(commit=False) as cur:
        cur.execute(sql)
        return list(cur.fetchall())


def _retrato() -> dict:
    """Tudo o que há no banco, tabela por tabela: a estrutura e as linhas."""
    tabelas = [next(iter(t.values())) for t in _ler("SHOW FULL TABLES WHERE Table_type = 'BASE TABLE'")]
    return {
        t: (_ler(f"SHOW CREATE TABLE `{t}`")[0]["Create Table"], sorted(map(repr, _ler(f"SELECT * FROM `{t}`"))))
        for t in tabelas if t != "copias_seguranca"
    }


def test_o_que_e_copiado_volta_igual(arquivos, servico, criar_item, executar_sql):
    texto = "aspas ' \" barra \\ quebra\nde linha; ponto e vírgula;\nacento ção 🖨️ %s NULL"
    criar_item()
    executar_sql(
        "INSERT INTO chamados (titulo, descricao, categoria, aberto_por, aberto_em, atualizado_em) "
        "VALUES ('Impressora', %s, 'impressora', 'ti', '2026-12-31 23:59:59', NOW())", (texto,),
    )
    antes = _retrato()

    copia = servico.executar(servico.iniciar())
    assert copia["status"] == "ok" and copia["anexos"] == 1 and copia["registros"] > 0

    caminho = Path(servico.pasta(), copia["arquivo"])
    executar_sql("DELETE FROM chamados")
    executar_sql("UPDATE items SET brand = 'HP'")
    (arquivos / "termos_assinados" / "termo-1.pdf").unlink()
    with pytest.raises(servico.CopiaFalhou, match="não está vazio"):
        servico.restaurar(caminho)
    servico.restaurar(caminho, substituir=True)

    assert _retrato() == antes
    assert _ler("SELECT descricao FROM chamados")[0]["descricao"] == texto
    assert (arquivos / "termos_assinados" / "termo-1.pdf").read_bytes() == b"%PDF assinado"


def test_a_copia_nao_leva_as_outras_copias(arquivos, servico):
    primeira = servico.executar(servico.iniciar())
    segunda = servico.executar(servico.iniciar())
    with zipfile.ZipFile(Path(servico.pasta(), segunda["arquivo"])) as pacote:
        nomes = pacote.namelist()
    assert "arquivos/termos_assinados/termo-1.pdf" in nomes
    assert not any(primeira["arquivo"] in n for n in nomes)


def test_guarda_so_as_mais_novas(arquivos, servico, monkeypatch):
    monkeypatch.setattr(config.settings, "COPIA_MANTER", 2)
    estranho = servico.pasta() / "backup-feito-a-mao.zip"
    estranho.parent.mkdir(parents=True)
    estranho.write_bytes(b"nao e nosso")
    copias = [servico.executar(servico.iniciar()) for _ in range(3)]
    restantes = {p.name for p in servico.pasta().iterdir()}
    assert restantes == {copias[1]["arquivo"], copias[2]["arquivo"], estranho.name}


def test_sem_espaco_nao_deixa_arquivo_pela_metade(arquivos, servico, monkeypatch):
    monkeypatch.setattr(servico, "FOLGA_BYTES", 10**18)
    with pytest.raises(servico.CopiaFalhou, match="espaço"):
        servico.executar(servico.iniciar())
    assert list(servico.pasta().iterdir()) == []
    assert servico.problema() == "Nenhuma cópia de segurança deu certo até agora"


def test_envio_para_fora(arquivos, servico, monkeypatch):
    enviados = []

    class S3:
        def upload_file(self, caminho, bucket, nome):
            assert zipfile.is_zipfile(caminho)
            enviados.append((bucket, nome))

    monkeypatch.setattr(config.settings, "COPIA_S3_BUCKET", "guardados")
    monkeypatch.setattr(servico, "_cliente_s3", S3)
    copia = servico.executar(servico.iniciar())
    assert enviados == [("guardados", copia["arquivo"])] and copia["fora_do_servidor"] == 1
    assert servico.problema() is None


def test_envio_que_falha_aparece_mas_a_copia_vale(arquivos, servico, monkeypatch):
    def sem_acesso():
        raise RuntimeError("chave AKIA-SECRETA recusada")

    monkeypatch.setattr(config.settings, "COPIA_S3_BUCKET", "guardados")
    monkeypatch.setattr(servico, "_cliente_s3", sem_acesso)
    copia = servico.executar(servico.iniciar())
    assert copia["status"] == "ok" and copia["fora_do_servidor"] == 0 and "AKIA" not in copia["erro"]
    assert servico.problema() == "A cópia foi feita, mas não foi enviada para fora do servidor"


def test_avisa_quando_as_copias_param(arquivos, servico, executar_sql):
    assert servico.problema() is None  # sistema novo ainda não teve tempo de copiar
    servico.executar(servico.iniciar())
    assert servico.problema() is None
    executar_sql("UPDATE copias_seguranca SET iniciada_em = %s", (agora_local() - timedelta(days=3, hours=1),))
    assert servico.problema() == "Sem cópia de segurança há 3 dia(s)"


def test_uma_copia_por_vez_e_a_interrompida_nao_trava(arquivos, servico, executar_sql, client_gestor):
    from app.db.copia_db import CopiaDBManager

    servico.iniciar()
    with pytest.raises(servico.CopiaFalhou, match="em andamento"):
        servico.iniciar()
    executar_sql("UPDATE copias_seguranca SET iniciada_em = %s", (agora_local() - timedelta(minutes=5),))
    with CopiaDBManager().fazendo():  # demorada, mas alguém ainda está copiando
        assert client_gestor.get(URL).json()["copias"][0]["status"] == "em_andamento"
    # O servidor reiniciou no meio: a tela mostra que parou e o botão volta a funcionar.
    parou = client_gestor.get(URL).json()
    assert (parou["copias"][0]["status"], parou["copias"][0]["erro"]) == ("erro", "A cópia foi interrompida antes de terminar.")
    assert parou["problema"] == "Nenhuma cópia de segurança deu certo até agora"
    assert servico.iniciar()


def test_sobra_de_copia_interrompida_e_apagada(arquivos, servico):
    pasta = arquivos / "copias"
    pasta.mkdir()
    (pasta / "patrimonio-2027-01-01-023000-9.parcial").write_bytes(b"pela metade")
    (pasta / "anotacao.parcial").write_bytes(b"de outra pessoa")
    servico.executar(servico.iniciar())
    assert [a.name for a in pasta.glob("*.parcial")] == ["anotacao.parcial"]


def test_so_o_gestor_ve_e_pede(arquivos, client_gestor, client_tecnico):
    assert client_tecnico.get(URL).status_code == 403
    assert client_tecnico.post(URL).status_code == 403
    assert client_tecnico.post(f"{URL}/1/baixar", json={"senha": "x"}).status_code == 403

    pedida = client_gestor.post(URL)
    assert pedida.status_code == 202, pedida.text
    corpo = client_gestor.get(URL).json()
    assert corpo["copias"][0]["status"] == "ok" and corpo["copias"][0]["disponivel"]
    assert corpo["problema"] is None and corpo["lugar_externo"] is False
    assert "arquivo" not in corpo["copias"][0]
    assert linhas_auditoria("copia_seguranca", "criar")


def test_baixar_pede_a_senha(arquivos, client_gestor, senha_padrao_teste):
    copia_id = client_gestor.post(URL).json()["id"]
    url = f"{URL}/{copia_id}/baixar"
    assert client_gestor.post(url, json={"senha": "errada"}).status_code == 403
    assert not linhas_auditoria("copia_seguranca", "baixar")
    resp = client_gestor.post(url, json={"senha": senha_padrao_teste})
    assert resp.status_code == 200 and resp.content[:2] == b"PK"
    assert linhas_auditoria("copia_seguranca", "baixar")
    assert client_gestor.post(f"{URL}/99999/baixar", json={"senha": senha_padrao_teste}).status_code == 404
