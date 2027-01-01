import api, { salvarBlob } from './client'

/** Espelho de `app/schemas/copias.py`. Datas em horário de Brasília. */
export interface Copia {
  id: number
  status: 'em_andamento' | 'ok' | 'erro'
  iniciada_em: string
  terminada_em: string | null
  /** Falso quando a cópia falhou ou o arquivo já foi apagado por ser antigo. */
  disponivel: boolean
  tamanho_bytes: number | null
  registros: number | null
  anexos: number | null
  /** `null` = não há lugar externo configurado. */
  fora_do_servidor: boolean | null
  erro: string | null
  pedida_por: string | null
}

export interface Copias {
  horario: string
  manter: number
  lugar_externo: boolean
  /** O que está errado agora; `null` = em dia. */
  problema: string | null
  copias: Copia[]
}

export const CHAVE_COPIAS = ['copias']

export async function listarCopias(): Promise<Copias> {
  return (await api.get<Copias>('/copias')).data
}

export async function fazerCopia(): Promise<Copia> {
  return (await api.post<Copia>('/copias')).data
}

export async function baixarCopia({ id, senha }: { id: number; senha: string }): Promise<void> {
  const resposta = await api.post(`/copias/${id}/baixar`, { senha }, { responseType: 'blob' })
  salvarBlob(resposta.data as Blob, `patrimonio-copia-${id}.zip`)
}
