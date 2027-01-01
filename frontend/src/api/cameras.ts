import api from './client'

/** Espelho de `GET /api/cameras` (lista publicada pela ponte do computador do CPD). */
export interface Camera {
  /** `cam_<ip com _>`; a imagem principal é o mesmo id com `_hd` no fim. */
  id: string
  nome: string
  grupo: string
  /** Só nas câmeras renomeadas pela equipe: o nome que vem da ponte. */
  nome_original?: string
}

export async function listarCameras(): Promise<Camera[]> {
  const { data } = await api.get<{ cameras: Camera[] }>('/cameras')
  return data.cameras
}

/** Troca o nome da câmera para todos; vazio volta ao nome original. */
export async function renomearCamera(id: string, nome: string): Promise<void> {
  await api.put(`/cameras/nomes/${id}`, { nome })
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

/** Tela de câmeras salva pela própria pessoa (`/api/cameras/telas`). */
export interface TelaCameras {
  id: number
  nome: string
  /** Quadros da grade, de 1 a 32. Igual à quantidade de câmeras: um quadro para cada, sem quadro vazio. */
  divisao: number
  /** Ids das câmeras (sem `_hd`), na ordem dos quadros. */
  cameras: string[]
  atualizado_em: string
}

export type DadosTela = Pick<TelaCameras, 'nome' | 'divisao' | 'cameras'>

export async function listarTelas(): Promise<TelaCameras[]> {
  const { data } = await api.get<{ telas: TelaCameras[] }>('/cameras/telas')
  return data.telas
}

export async function criarTela(dados: DadosTela): Promise<TelaCameras> {
  const { data } = await api.post<TelaCameras>('/cameras/telas', dados)
  return data
}

export async function atualizarTela(id: number, dados: DadosTela): Promise<TelaCameras> {
  const { data } = await api.put<TelaCameras>(`/cameras/telas/${id}`, dados)
  return data
}

export async function apagarTela(id: number): Promise<void> {
  await api.delete(`/cameras/telas/${id}`)
}
