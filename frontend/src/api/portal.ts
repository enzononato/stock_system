import axios from 'axios'
import type { CategoriaChamado, StatusChamado } from '@/api/chamados'

/** Espelho de `app/schemas/portal.py`. Datas em horário de Brasília. */
export interface PessoaPortal {
  nome: string
  unidade_nome: string | null
  equipamentos: { id: number; descricao: string }[]
}

export interface ChamadoPortalResumo {
  id: number
  titulo: string
  categoria: CategoriaChamado
  status: StatusChamado
  aberto_em: string
  atualizado_em: string
}

export interface ChamadoPortal extends ChamadoPortalResumo {
  descricao: string | null
  item_descricao: string | null
  passos: { texto: string | null; para_status: StatusChamado | null; meu: boolean; ocorrido_em: string }[]
}

export interface NovoChamadoPortal {
  titulo: string
  categoria: CategoriaChamado
  descricao: string | null
  item_id: number | null
  parado: boolean
}

// Cliente próprio: aqui não há conta do sistema, e um 401 não pode renovar nem encerrar a da TI.
const portal = axios.create({ baseURL: '/api/portal', withCredentials: true })

let aoPerderEntrada: (() => void) | null = null

/** Chamado quando a entrada vence no meio do uso, para a tela voltar a pedir o código. */
export function setAoPerderEntrada(avisar: (() => void) | null) {
  aoPerderEntrada = avisar
}

portal.interceptors.response.use(undefined, (erro) => {
  if (erro.response?.status === 401) aoPerderEntrada?.()
  return Promise.reject(erro)
})

export async function pedirCodigo(email: string): Promise<string> {
  return (await portal.post<{ detail: string }>('/codigo', { email })).data.detail
}

export async function entrarNoPortal(email: string, codigo: string): Promise<PessoaPortal> {
  return (await portal.post<PessoaPortal>('/entrar', { email, codigo })).data
}

export async function sairDoPortal(): Promise<void> {
  await portal.post('/sair')
}

/** `null` = ainda não entrou. */
export async function quemSou(): Promise<PessoaPortal | null> {
  try {
    return (await portal.get<PessoaPortal>('/eu')).data
  } catch (erro) {
    if (axios.isAxiosError(erro) && erro.response?.status === 401) return null
    throw erro
  }
}

export async function meusChamados(): Promise<ChamadoPortalResumo[]> {
  return (await portal.get<ChamadoPortalResumo[]>('/chamados')).data
}

export async function verMeuChamado(id: number): Promise<ChamadoPortal> {
  return (await portal.get<ChamadoPortal>(`/chamados/${id}`)).data
}

export async function abrirMeuChamado(dados: NovoChamadoPortal): Promise<ChamadoPortal> {
  return (await portal.post<ChamadoPortal>('/chamados', dados)).data
}

export async function responderChamado(id: number, texto: string, reabrir: boolean): Promise<ChamadoPortal> {
  return (await portal.post<ChamadoPortal>(`/chamados/${id}/respostas`, { texto, reabrir })).data
}
