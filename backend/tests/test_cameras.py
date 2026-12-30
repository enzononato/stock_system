"""Câmeras: lista, passe de vídeo e repasse do vídeo do go2rtc (ponte no computador do CPD)."""
import base64
import json
import threading

import httpx
import pytest
from starlette.websockets import WebSocketDisconnect

pytestmark = pytest.mark.integration

SENHA_PONTE = "senha-da-ponte-de-teste"
LISTA_GO2RTC = [
    {"id": "cam_10_0_5_9", "nome": "Portaria externo", "grupo": "Portaria"},
    {"id": "cam_10_0_5_133", "nome": "G1C02", "grupo": "G1"},
    {"id": "../api/streams", "nome": "intruso", "grupo": "X"},  # id fora do padrão: descartado
    {"id": "cam_10_0_5_134", "nome": "", "grupo": ""},  # sem nome/grupo: recebe padrão
    {"id": "cam_10_0_50_10_c5", "nome": "Gravador .10 canal 5", "grupo": "Ribeira do Pombal"},  # canal de DVR
    "lixo",
]


def _basic(usuario: str, senha: str) -> str:
    return "Basic " + base64.b64encode(f"{usuario}:{senha}".encode()).decode()


@pytest.fixture
def ponte(monkeypatch):
    """Configura a ponte e devolve o registro das chamadas HTTP feitas ao go2rtc."""
    from app.services.cameras import settings  # a mesma que o serviço usa (test_auth recarrega o config)
    from app.services import cameras

    chamadas = []

    def responder(request: httpx.Request) -> httpx.Response:
        chamadas.append(request)
        if request.headers.get("Authorization") != _basic("patrimonio", SENHA_PONTE):
            return httpx.Response(401)
        if request.url.path == "/cameras.json":
            return httpx.Response(200, json=LISTA_GO2RTC)
        return httpx.Response(404)

    monkeypatch.setattr(settings, "GO2RTC_URL", "http://ponte-teste:1984")
    monkeypatch.setattr(settings, "GO2RTC_USUARIO", "patrimonio")
    monkeypatch.setattr(settings, "GO2RTC_SENHA", SENHA_PONTE)
    monkeypatch.setattr(cameras, "_transporte", httpx.MockTransport(responder))
    monkeypatch.setattr(cameras, "_cache_lista", None)
    return chamadas


# ── Lista ────────────────────────────────────────────────────────────────────

def test_lista_para_tecnico_filtra_e_completa(client_tecnico, ponte):
    resp = client_tecnico.get("/api/cameras")
    assert resp.status_code == 200, resp.text
    assert resp.json() == {
        "cameras": [
            {"id": "cam_10_0_5_9", "nome": "Portaria externo", "grupo": "Portaria"},
            {"id": "cam_10_0_5_133", "nome": "G1C02", "grupo": "G1"},
            {"id": "cam_10_0_5_134", "nome": "Câmera cam_10_0_5_134", "grupo": "Outras"},
            {"id": "cam_10_0_50_10_c5", "nome": "Gravador .10 canal 5", "grupo": "Ribeira do Pombal"},
        ]
    }
    assert len(ponte) == 1  # uma chamada, com a senha da ponte


def test_lista_para_gestor(client_gestor, ponte):
    assert client_gestor.get("/api/cameras").status_code == 200


def test_lista_negada_ao_jovem_aprendiz(client_aprendiz, ponte):
    assert client_aprendiz.get("/api/cameras").status_code == 403
    assert ponte == []


def test_lista_exige_login(client, ponte):
    assert client.get("/api/cameras").status_code == 401


def test_lista_sem_ponte_configurada(client_tecnico, monkeypatch):
    from app.services.cameras import settings  # a mesma que o serviço usa (test_auth recarrega o config)

    monkeypatch.setattr(settings, "GO2RTC_URL", "")
    resp = client_tecnico.get("/api/cameras")
    assert resp.status_code == 503
    assert "configuradas" in resp.json()["detail"]


def test_lista_com_ponte_fora_do_ar(client_tecnico, ponte, monkeypatch):
    from app.services import cameras

    def falhar(request):
        raise httpx.ConnectError("sem rota", request=request)

    monkeypatch.setattr(cameras, "_transporte", httpx.MockTransport(falhar))
    resp = client_tecnico.get("/api/cameras")
    assert resp.status_code == 503
    assert "computador das câmeras" in resp.json()["detail"]


def test_lista_nao_expoe_senha(client_tecnico, ponte):
    assert SENHA_PONTE not in client_tecnico.get("/api/cameras").text


# ── Passe ────────────────────────────────────────────────────────────────────

def test_passe_para_tecnico(client_tecnico):
    from app.core.security import decode_token

    resp = client_tecnico.post("/api/cameras/passe")
    assert resp.status_code == 200, resp.text
    corpo = resp.json()
    assert corpo["validade_segundos"] == 60
    dados = decode_token(corpo["passe"], expected_type="passe_cameras")
    assert dados["role"] == "Técnico"


def test_passe_negado_ao_jovem_aprendiz(client_aprendiz):
    assert client_aprendiz.post("/api/cameras/passe").status_code == 403


def test_passe_exige_login(client):
    assert client.post("/api/cameras/passe").status_code == 401


# ── Vídeo (WebSocket) ────────────────────────────────────────────────────────

@pytest.fixture
def go2rtc_falso(monkeypatch):
    """Servidor WebSocket que imita o /api/ws do go2rtc."""
    from websockets.sync.server import serve
    from websockets.http11 import Response
    from websockets.datastructures import Headers

    from app.services.cameras import settings  # a mesma que o serviço usa (test_auth recarrega o config)

    recebido = {"pedidos": [], "mensagens": []}

    def verificar(conexao, pedido):
        recebido["pedidos"].append((pedido.path, pedido.headers.get("Authorization")))
        if pedido.headers.get("Authorization") != _basic("patrimonio", SENHA_PONTE):
            return Response(401, "Unauthorized", Headers())
        return None

    def atender(ws):
        for msg in ws:
            recebido["mensagens"].append(msg)
            ws.send(json.dumps({"type": "mse", "value": "video/mp4; codecs=\"avc1.640029\""}))
            ws.send(b"\x00\x00\x00\x18ftypiso5")

    servidor = serve(atender, "127.0.0.1", 0, process_request=verificar)
    porta = servidor.socket.getsockname()[1]
    threading.Thread(target=servidor.serve_forever, daemon=True).start()
    monkeypatch.setattr(settings, "GO2RTC_URL", f"http://127.0.0.1:{porta}")
    monkeypatch.setattr(settings, "GO2RTC_USUARIO", "patrimonio")
    monkeypatch.setattr(settings, "GO2RTC_SENHA", SENHA_PONTE)
    yield recebido
    servidor.shutdown()


def _passe(cliente) -> str:
    return cliente.post("/api/cameras/passe").json()["passe"]


def test_video_repassa_nos_dois_sentidos(client_tecnico, go2rtc_falso):
    passe = _passe(client_tecnico)
    with client_tecnico.websocket_connect(f"/api/cameras/ws?src=cam_10_0_5_9_hd&passe={passe}") as ws:
        ws.send_text(json.dumps({"type": "mse", "value": "avc1.640029"}))
        assert json.loads(ws.receive_text())["type"] == "mse"
        assert ws.receive_bytes().startswith(b"\x00\x00\x00\x18ftyp")
    caminho, autorizacao = go2rtc_falso["pedidos"][0]
    assert caminho == "/api/ws?src=cam_10_0_5_9_hd"
    assert autorizacao == _basic("patrimonio", SENHA_PONTE)
    assert json.loads(go2rtc_falso["mensagens"][0]) == {"type": "mse", "value": "avc1.640029"}


def _codigo_de_fechamento(cliente, url) -> int:
    with pytest.raises(WebSocketDisconnect) as erro:
        with cliente.websocket_connect(url) as ws:
            ws.receive_text()
    return erro.value.code


def test_video_sem_passe(client, go2rtc_falso):
    assert _codigo_de_fechamento(client, "/api/cameras/ws?src=cam_10_0_5_9") == 4401
    assert go2rtc_falso["pedidos"] == []


def test_video_recusa_access_token_como_passe(client_tecnico, token_tecnico, go2rtc_falso):
    url = f"/api/cameras/ws?src=cam_10_0_5_9&passe={token_tecnico}"
    assert _codigo_de_fechamento(client_tecnico, url) == 4401


def test_video_recusa_camera_fora_do_padrao(client_tecnico, go2rtc_falso):
    passe = _passe(client_tecnico)
    url = f"/api/cameras/ws?src=../api/streams&passe={passe}"
    assert _codigo_de_fechamento(client_tecnico, url) == 4400
    assert go2rtc_falso["pedidos"] == []


def test_video_com_ponte_fora_do_ar(client_tecnico, monkeypatch):
    from app.services.cameras import settings  # a mesma que o serviço usa (test_auth recarrega o config)

    passe = _passe(client_tecnico)
    monkeypatch.setattr(settings, "GO2RTC_URL", "http://127.0.0.1:9")  # porta fechada
    monkeypatch.setattr(settings, "GO2RTC_SENHA", SENHA_PONTE)
    url = f"/api/cameras/ws?src=cam_10_0_5_9&passe={passe}"
    assert _codigo_de_fechamento(client_tecnico, url) == 4503


def test_video_passe_de_sessao_encerrada(client_tecnico, usuario_tecnico, executar_sql, go2rtc_falso):
    passe = _passe(client_tecnico)
    executar_sql("UPDATE usuarios SET sessao_versao = sessao_versao + 1 WHERE id = %s", (usuario_tecnico["id"],))
    url = f"/api/cameras/ws?src=cam_10_0_5_9&passe={passe}"
    assert _codigo_de_fechamento(client_tecnico, url) == 4401


# ── Agente de portaria: só as cidades liberadas, sem áudio ───────────────────

def _liberar(usuario, *grupos):
    from app.db.user_manager_db import UserDBManager

    UserDBManager().definir_grupos_cameras(usuario["id"], list(grupos))


def test_lista_do_porteiro_so_mostra_cidades_liberadas(client_porteiro, usuario_porteiro, ponte):
    _liberar(usuario_porteiro, "G1", "Outras")
    resp = client_porteiro.get("/api/cameras")
    assert resp.status_code == 200, resp.text
    assert [c["id"] for c in resp.json()["cameras"]] == ["cam_10_0_5_133", "cam_10_0_5_134"]


def test_porteiro_sem_cidade_ve_lista_vazia(client_porteiro, ponte):
    resp = client_porteiro.get("/api/cameras")
    assert resp.status_code == 200
    assert resp.json() == {"cameras": []}


def test_passe_para_porteiro(client_porteiro):
    assert client_porteiro.post("/api/cameras/passe").status_code == 200


@pytest.mark.parametrize("src", ["cam_10_0_5_9", "cam_10_0_5_9_hd", "cam_10_0_5_250"])
def test_video_de_outra_cidade_recusado_ao_porteiro(client_porteiro, usuario_porteiro, ponte, go2rtc_falso, src):
    _liberar(usuario_porteiro, "G1")
    passe = _passe(client_porteiro)
    assert _codigo_de_fechamento(client_porteiro, f"/api/cameras/ws?src={src}&passe={passe}") == 4403
    assert go2rtc_falso["pedidos"] == []


def test_video_da_cidade_liberada_abre_sem_audio(client_porteiro, usuario_porteiro, ponte, go2rtc_falso):
    _liberar(usuario_porteiro, "G1")
    passe = _passe(client_porteiro)
    with client_porteiro.websocket_connect(f"/api/cameras/ws?src=cam_10_0_5_133_hd&passe={passe}") as ws:
        ws.send_text(json.dumps({"type": "mse", "value": "avc1.640029,mp4a.40.2,opus,flac"}))
        assert json.loads(ws.receive_text())["type"] == "mse"
    assert go2rtc_falso["pedidos"][0][0] == "/api/ws?src=cam_10_0_5_133_hd"
    assert json.loads(go2rtc_falso["mensagens"][0]) == {"type": "mse", "value": "avc1.640029"}


def test_canal_de_gravador_abre_para_porteiro_da_cidade(client_porteiro, usuario_porteiro, ponte, go2rtc_falso):
    _liberar(usuario_porteiro, "Ribeira do Pombal")
    passe = _passe(client_porteiro)
    with client_porteiro.websocket_connect(f"/api/cameras/ws?src=cam_10_0_50_10_c5_hd&passe={passe}") as ws:
        ws.send_text(json.dumps({"type": "mse", "value": "avc1.640029"}))
        assert json.loads(ws.receive_text())["type"] == "mse"
    assert go2rtc_falso["pedidos"][0][0] == "/api/ws?src=cam_10_0_50_10_c5_hd"


def test_tecnico_mantem_audio(client_tecnico, ponte, go2rtc_falso):
    passe = _passe(client_tecnico)
    with client_tecnico.websocket_connect(f"/api/cameras/ws?src=cam_10_0_5_133&passe={passe}") as ws:
        ws.send_text(json.dumps({"type": "mse", "value": "avc1.640029,mp4a.40.2"}))
        ws.receive_text()
    assert json.loads(go2rtc_falso["mensagens"][0])["value"] == "avc1.640029,mp4a.40.2"


def test_pedido_sem_audio_tira_todos_os_codecs_de_audio():
    from app.services.cameras import pedido_sem_audio

    msg = json.dumps({"type": "mse", "value": "avc1.640029,mp4a.40.2,opus,hvc1.1.6.L153.B0,flac,alaw,ulaw"})
    assert json.loads(pedido_sem_audio(msg)) == {"type": "mse", "value": "avc1.640029,hvc1.1.6.L153.B0"}


def test_id_base():
    from app.services.cameras import id_base

    assert id_base("cam_10_0_5_9_hd") == "cam_10_0_5_9"
    assert id_base("cam_10_0_5_9") == "cam_10_0_5_9"


def test_porteiro_nao_contorna_a_retirada_do_audio(client_porteiro, usuario_porteiro, ponte, go2rtc_falso):
    """Só o pedido `mse` exato passa (reconstruído e sem áudio); o resto é descartado."""
    _liberar(usuario_porteiro, "G1")
    passe = _passe(client_porteiro)
    with client_porteiro.websocket_connect(f"/api/cameras/ws?src=cam_10_0_5_133&passe={passe}") as ws:
        ws.send_text(json.dumps({"type": "mp4", "value": "avc1.640029,mp4a.40.2"}))
        ws.send_text(json.dumps({"Type": "mse", "Value": "avc1.640029,mp4a.40.2"}))
        ws.send_text(json.dumps({"type": "mse", "TYPE": "mp4", "value": "avc1.640029,mp4a.40.2"}))
        ws.send_bytes(json.dumps({"type": "mse", "value": "avc1.640029,mp4a.40.2"}).encode())
        ws.send_text(json.dumps({"type": "mse", "value": "avc1.640029,mp4a.40.2"}))
        assert json.loads(ws.receive_text())["type"] == "mse"
    assert [json.loads(m) for m in go2rtc_falso["mensagens"]] == [{"type": "mse", "value": "avc1.640029"}]


def test_pedido_sem_audio():
    from app.services.cameras import pedido_sem_audio

    assert pedido_sem_audio(json.dumps({"type": "mse", "value": "avc1.640029,opus", "extra": 1})) == json.dumps(
        {"type": "mse", "value": "avc1.640029"}
    )
    assert pedido_sem_audio(json.dumps({"type": "mp4", "value": "avc1"})) is None
    assert pedido_sem_audio(json.dumps({"Type": "mse", "value": "avc1"})) is None
    assert pedido_sem_audio(json.dumps({"type": "mse", "TYPE": "mp4", "value": "avc1"})) is None
    assert pedido_sem_audio("não é json") is None


def test_cache_guarda_a_falha_da_ponte_por_pouco_tempo(monkeypatch, ponte):
    """Com a ponte fora do ar, vários vídeos abrindo juntos não fazem um pedido (de até 5 s) cada."""
    from app.services import cameras

    chamadas = []

    def falhar(request):
        chamadas.append(request)
        raise httpx.ConnectError("sem rota", request=request)

    monkeypatch.setattr(cameras, "_transporte", httpx.MockTransport(falhar))
    for _ in range(3):
        with pytest.raises(cameras.PonteIndisponivel):
            cameras.listar_cameras_cache()
    assert len(chamadas) == 1
