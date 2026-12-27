import type { PontoHistorico, Site, SituacaoSite } from '@/api/sites'
import type { StatusTone } from '@/lib/status'

export const CHAVE_SITES = ['sites'] as const

export const SITUACOES_SITE: Record<SituacaoSite, { texto: string; tom: StatusTone }> = {
  fora: { texto: 'Fora do ar', tom: 'danger' },
  instavel: { texto: 'Instável', tom: 'maintenance' },
  no_ar: { texto: 'No ar', tom: 'available' },
  sem_dados: { texto: 'Aguardando visita', tom: 'neutral' },
  pausado: { texto: 'Pausado', tom: 'neutral' },
}

const ORDEM = Object.keys(SITUACOES_SITE) as SituacaoSite[]

/** Quem precisa de atenção vem primeiro. */
export function ordenarSites(sites: Site[]): Site[] {
  return [...sites].sort(
    (a, b) => ORDEM.indexOf(a.situacao) - ORDEM.indexOf(b.situacao) || a.nome.localeCompare(b.nome, 'pt-BR')
  )
}

export function contarSituacoes(situacoes: SituacaoSite[]): { situacao: SituacaoSite; total: number }[] {
  return ORDEM.map((situacao) => ({ situacao, total: situacoes.filter((s) => s === situacao).length })).filter((c) => c.total > 0)
}

/** Sem leitura porque a rede barrou a visita é diferente de site novo, que ainda não foi visitado. */
export function rotuloSite({ situacao, aviso }: Pick<Site, 'situacao' | 'aviso'>): { texto: string; tom: StatusTone } {
  return aviso && situacao === 'sem_dados' ? { texto: 'Bloqueado na rede', tom: 'pending' } : SITUACOES_SITE[situacao]
}

export function formatarPct(pct: number | null): string {
  return pct === null ? '—' : `${pct.toLocaleString('pt-BR', { maximumFractionDigits: 2 })}%`
}

export function enderecoCurto(url: string): string {
  return url.replace(/^https?:\/\//, '').replace(/\/$/, '')
}

export type EstadoPonto = 'vazio' | 'certo' | 'parcial' | 'falha'

export function estadoPonto(p: PontoHistorico): EstadoPonto {
  if (p.visitas === 0) return 'vazio'
  if (p.falhas === 0) return 'certo'
  return p.falhas === p.visitas ? 'falha' : 'parcial'
}
