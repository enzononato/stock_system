import api from './client'

/** Espelho de `GET /api/cameras` (lista publicada pela ponte do computador do CPD). */
export interface Camera {
  /** `cam_<ip com _>`; a imagem principal é o mesmo id com `_hd` no fim. */
  id: string
  nome: string
  grupo: string
  /** O aparelho tem alto-falante: dá para falar por ele (botão Falar na câmera ampliada). */
  fala?: boolean
}

export async function listarCameras(): Promise<Camera[]> {
  const { data } = await api.get<{ cameras: Camera[] }>('/cameras')
  return data.cameras
}

/** Passe de 60 s para abrir o vídeo (o WebSocket não leva o header Authorization). */
export async function criarPasse(): Promise<string> {
  const { data } = await api.post<{ passe: string; validade_segundos: number }>('/cameras/passe')
  return data.passe
}

/** Endereço do vídeo de uma câmera, no mesmo site (o nginx repassa ao backend). */
export function urlVideo(
  src: string,
  passe: string,
  local: Pick<Location, 'protocol' | 'host'> = window.location
): string {
  const protocolo = local.protocol === 'https:' ? 'wss:' : 'ws:'
  const busca = new URLSearchParams({ src, passe })
  return `${protocolo}//${local.host}/api/cameras/ws?${busca.toString()}`
}
