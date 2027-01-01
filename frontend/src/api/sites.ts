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

/** Trecho do histórico de um período ou das 24 horas de um link. */
export interface PontoDetalhado extends PontoHistorico {
  /** A resposta mais lenta do trecho. */
  pico_ms: number | null
}

/** Duas ou mais leituras seguidas sem resposta. */
export interface Queda {
  inicio: string
  /** `null` = ainda está fora. */
  fim: string | null
  minutos: number
  motivo: string | null
}

/** Queda numa lista com vários sites ou links. */
export interface QuedaDe extends Queda {
  id: string
  nome: string
}

/** Um site ou link num período; `null` = sem leitura. */
export interface Historico {
  passo_minutos: number
  disponibilidade_pct: number | null
  media_ms: number | null
  menor_ms: number | null
  maior_ms: number | null
  /** Quando as leituras começaram, se foi dentro do período. */
  leituras_desde: string | null
  serie: PontoDetalhado[]
  quedas: Queda[]
}

export type PeriodoSite = '1h' | '6h' | '24h' | '3d' | '7d' | '30d'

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
  /** Até quando valem ('AAAA-MM-DD'); `null` = não se sabe. */
  certificado_ate: string | null
  dominio_ate: string | null
  /** Por que a última visita não chegou ao site (a rede barrou). Não é falha dele. */
  aviso: string | null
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

export async function getHistoricoSite(id: number, periodo: PeriodoSite): Promise<Historico> {
  const { data } = await api.get<Historico>(`/sites/${id}/historico`, { params: { periodo } })
  return data
}

export async function listarQuedasSites(dias: number): Promise<QuedaDe[]> {
  const { data } = await api.get<QuedaDe[]>('/sites/quedas', { params: { dias } })
  return data
}
