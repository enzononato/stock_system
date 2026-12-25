import api from './client'

/** Espelho de `app/schemas/sites.py`. */
export type SituacaoSite = 'no_ar' | 'instavel' | 'fora' | 'sem_dados' | 'pausado'

/** Um trecho do histórico: meia hora nos sites, quinze minutos nos links. */
export interface PontoHistorico {
  inicio: string
  tempo_ms: number | null
  visitas: number
  falhas: number
}

export interface Site {
  id: number
  nome: string
  url: string
  ativo: boolean
  situacao: SituacaoSite
  verificado_em: string | null
  http_status: number | null
  tempo_ms: number | null
  erro: string | null
  /** Das últimas 24 horas; `null` = nenhuma visita. */
  disponibilidade_pct: number | null
  serie: PontoHistorico[]
}

export interface DadosSite {
  nome: string
  url: string
  ativo: boolean
}

export async function listarSites(): Promise<Site[]> {
  const { data } = await api.get<Site[]>('/sites')
  return data
}

export async function salvarSite(id: number | null, dados: DadosSite): Promise<void> {
  if (id === null) await api.post('/sites', dados)
  else await api.put(`/sites/${id}`, dados)
}

export async function apagarSite(id: number): Promise<void> {
  await api.delete(`/sites/${id}`)
}
