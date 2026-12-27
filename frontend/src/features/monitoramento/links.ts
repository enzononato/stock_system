import type { SituacaoSite } from '@/api/sites'
import type { EquipamentoMonitorado, Graficos, LinkInternet, Medida } from '@/api/zabbix'

/** Leitura de todos os links; o histórico de cada um pendura o id nesta chave. */
export const CHAVE_LINKS = ['zabbix', 'links'] as const

/** Um link de internet ao longo do tempo. */
export interface DadosLink {
  equipamento: EquipamentoMonitorado
  /** Começo de cada ponto, do mais antigo ao mais recente. */
  momentos: string[]
  passoMinutos: number
  /** Latência em ms; `null` = sem resposta ou sem leitura. */
  resposta: (number | null)[]
  /** Quanto faltou de resposta, de 0 a 100; `null` = sem leitura. */
  falha: (number | null)[]
  noArPct: number | null
}

/** `Internet - SENHOR-DO-BONFIM - 1.2.3.4` → de onde é o link e o que o distingue dos outros. */
export function nomeDoLink(nome: string): { lugar: string; detalhe: string | null } {
  const partes = /^Internet\s+(?:-\s+)?(.+?)\s+-\s+(.+)$/i.exec(nome)
  return partes ? { lugar: partes[1].replace(/-/g, ' '), detalhe: partes[2] } : { lugar: nome, detalhe: null }
}

function media(valores: (number | null)[]): number | null {
  const lidos = valores.filter((v): v is number => v !== null)
  return lidos.length ? lidos.reduce((a, b) => a + b, 0) / lidos.length : null
}

/** Só os links com alguma leitura no período. */
export function doPeriodo({ passo_minutos, momentos, equipamentos }: Graficos): DadosLink[] {
  return equipamentos
    .filter(({ medidas }) => medidas.resposta_ms || medidas.sem_resposta_pct)
    .map(({ equipamento, medidas }) => {
      const vazio = momentos.map(() => null)
      const falha = medidas.sem_resposta_pct ?? vazio
      const perdido = media(falha)
      return {
        equipamento, momentos, passoMinutos: passo_minutos, resposta: medidas.resposta_ms ?? vazio, falha,
        noArPct: perdido === null ? null : 100 - perdido,
      }
    })
}

export function resumoLink({ resposta, falha, passoMinutos }: Pick<DadosLink, 'resposta' | 'falha' | 'passoMinutos'>): {
  media: number | null
  pior: number | null
  minutosFora: number
} {
  const valor = media(resposta)
  const lidos = resposta.filter((v): v is number => v !== null)
  return {
    media: valor === null ? null : Math.round(valor * 10) / 10,
    pior: lidos.length ? Math.max(...lidos) : null,
    minutosFora: Math.round(falha.reduce<number>((total, pct) => total + ((pct ?? 0) / 100) * passoMinutos, 0)),
  }
}

/** As mesmas situações dos sites: falhou na última meia hora, está instável. */
export function situacaoDoLink({ equipamento: e, disponibilidade_pct, serie }: Pick<LinkInternet, 'equipamento' | 'disponibilidade_pct' | 'serie'>): SituacaoSite {
  if (e.situacao === 'fora') return 'fora'
  if (e.situacao === 'manutencao') return 'pausado'
  if (e.situacao === 'sem_dados' || disponibilidade_pct === null) return 'sem_dados'
  return serie.slice(-2).some((p) => p.falhas > 0) ? 'instavel' : 'no_ar'
}

/** Primeiro o que está fora do ar, depois o que mais caiu. */
export function ordenarLinks<T extends { equipamento: EquipamentoMonitorado }>(links: T[], noArPct: (link: T) => number | null): T[] {
  const fora = (l: T) => Number(l.equipamento.situacao === 'fora')
  return [...links].sort((a, b) => fora(b) - fora(a) || (noArPct(a) ?? 101) - (noArPct(b) ?? 101))
}

/** Todos os links juntos: a média entre eles e o mais lento em cada instante. */
export function latenciaGeral(links: Pick<LinkInternet, 'serie'>[]): {
  momentos: string[]
  medidas: Partial<Record<Medida, (number | null)[]>>
} {
  const momentos = (links.find((l) => l.serie.length)?.serie ?? []).map((p) => p.inicio)
  const noPonto = (i: number, campo: 'tempo_ms' | 'pico_ms') =>
    links.map((l) => l.serie[i]?.[campo] ?? null).filter((v): v is number => v !== null)
  return {
    momentos,
    medidas: {
      resposta_ms: momentos.map((_, i) => media(noPonto(i, 'tempo_ms'))),
      pico_ms: momentos.map((_, i) => (noPonto(i, 'pico_ms').length ? Math.max(...noPonto(i, 'pico_ms')) : null)),
    },
  }
}

/** Verde até meia hora fora por semana, laranja até oito horas, vermelho daí em diante. */
export function corDaDisponibilidade(pct: number | null): string | undefined {
  if (pct === null) return undefined
  if (pct >= 99.7) return 'var(--status-available)'
  return pct >= 95 ? 'var(--status-maintenance)' : 'var(--status-danger)'
}

/** Telefone, e-mail ou site viram link; outro texto (ou endereço que não seja http) fica só escrito. */
export function linkDoContato(contato: string | null): string | null {
  if (!contato) return null
  if (/^https?:\/\/\S+$/i.test(contato)) return contato
  if (/^[^\s@:/]+@[^\s@:/]+\.[^\s@:/]+$/.test(contato)) return `mailto:${contato}`
  return /^\+?[\d\s().-]{8,}$/.test(contato) ? `tel:${contato.replace(/[^\d+]/g, '')}` : null
}

export function enderecoDoLink({ endereco, equipamento }: Pick<LinkInternet, 'endereco' | 'equipamento'>): string | null {
  return endereco ?? (equipamento.ip ? `http://${equipamento.ip}` : null)
}

/** Num link que responde em 8 ms, a linha de 150 ms achataria o gráfico: ela só entra quando a resposta chega perto. */
export function limiteAparece(limite: number | null, resposta: (number | null)[]): limite is number {
  return limite !== null && resposta.some((v) => v !== null && v >= limite * 0.6)
}
