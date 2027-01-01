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

const DIA_MS = 24 * 60 * 60_000
/** A partir daqui a validade chama a atenção no cartão. */
const VENCE_LOGO_DIAS = 30

export interface Validade {
  texto: string
  logo: boolean
}

function validade(nome: string, ate: string | null, agora: Date): Validade | null {
  if (!ate) return null
  const [ano, mes, dia] = ate.split('-').map(Number)
  const hoje = new Date(agora.getFullYear(), agora.getMonth(), agora.getDate())
  const dias = Math.round((new Date(ano, mes - 1, dia).getTime() - hoje.getTime()) / DIA_MS)
  const data = `${String(dia).padStart(2, '0')}/${String(mes).padStart(2, '0')}/${ano}`
  const logo = dias <= VENCE_LOGO_DIAS
  if (dias < 0) return { texto: `${nome} venceu em ${data}`, logo }
  if (dias === 0) return { texto: `${nome} vence hoje`, logo }
  if (logo) return { texto: `${nome} vence em ${dias} ${dias === 1 ? 'dia' : 'dias'}, ${data}`, logo }
  return { texto: `${nome} até ${data}`, logo }
}

/** Certificado e domínio do site, só o que se sabe. */
export function validades(site: Pick<Site, 'certificado_ate' | 'dominio_ate'>, agora: Date = new Date()): Validade[] {
  return [validade('Certificado', site.certificado_ate, agora), validade('Domínio', site.dominio_ate, agora)].filter((v) => v !== null)
}
