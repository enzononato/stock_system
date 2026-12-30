"""Formato dos ids de câmera publicados pela ponte (sem banco)."""
import pytest

from app.services.cameras import ID_CAMERA, ID_VIDEO, id_base

pytestmark = pytest.mark.unit


@pytest.mark.parametrize("ident", [
    "cam_10_0_5_9",          # câmera ligada direto na rede
    "cam_10_0_50_10_c5",     # canal 5 de um gravador (DVR/NVR)
    "cam_10_0_50_10_c32",
    "cam_10_0_50_11_c117",
])
def test_id_de_camera_valido(ident):
    assert ID_CAMERA.match(ident)
    assert ID_VIDEO.match(ident)
    assert ID_VIDEO.match(ident + "_hd")


@pytest.mark.parametrize("ident", [
    "cam_10_0_50_10_c",       # canal sem número
    "cam_10_0_50_10_c1234",   # canal grande demais
    "cam_10_0_50_10_c5x",
    "cam_10_0_50_10_5",       # sem o "c"
    "cam_10_0_50_10_hd_c5",   # _hd tem que ficar no fim
    "cam_10_0_50_10_c5_c6",
    "../api/streams",
])
def test_id_de_camera_invalido(ident):
    assert not ID_CAMERA.match(ident)
    assert not ID_VIDEO.match(ident)


def test_hd_nao_e_id_de_camera():
    """Na lista e nas telas só entra o id sem _hd; o _hd é só para abrir o vídeo."""
    assert not ID_CAMERA.match("cam_10_0_5_9_hd")
    assert not ID_CAMERA.match("cam_10_0_50_10_c5_hd")


def test_id_base_de_canal():
    assert id_base("cam_10_0_50_10_c5_hd") == "cam_10_0_50_10_c5"
    assert id_base("cam_10_0_50_10_c5") == "cam_10_0_50_10_c5"
