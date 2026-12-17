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
    {"id": "cam_10_0_5_9", "nome": "Portaria externo", "grupo": "Portaria", "fala": True},
    {"id": "cam_10_0_5_133", "nome": "G1C02", "grupo": "G1", "fala": "sim"},  # só true conta
    {"id": "../api/streams", "nome": "intruso", "grupo": "X"},  # id fora do padrão: descartado
    {"id": "cam_10_0_5_134", "nome": "", "grupo": ""},  # sem nome/grupo: recebe padrão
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
    return chamadas


# ── Lista ────────────────────────────────────────────────────────────────────

def test_lista_para_tecnico_filtra_e_completa(client_tecnico, ponte):
    resp = client_tecnico.get("/api/cameras")
    assert resp.status_code == 200, resp.text
    assert resp.json() == {
        "cameras": [
            {"id": "cam_10_0_5_9", "nome": "Portaria externo", "grupo": "Portaria", "fala": True},
            {"id": "cam_10_0_5_133", "nome": "G1C02", "grupo": "G1", "fala": False},
            {"id": "cam_10_0_5_134", "nome": "Câmera cam_10_0_5_134", "grupo": "Outras", "fala": False},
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
