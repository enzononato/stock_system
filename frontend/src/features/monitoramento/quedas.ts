import type { QuedaDe } from '@/api/sites'

export type TipoQueda = 'site' | 'link'

export interface QuedasDeUm {
  chave: string
  tipo: TipoQueda
  nome: string
  total: number
  /** Tempo fora do ar, somado. */
  minutos: number
  ultima: QuedaDe
}

/** Uma linha por site ou link: quem cai muito não esconde os outros. O que caiu por último vem primeiro. */
export function agruparQuedas(listas: Record<TipoQueda, QuedaDe[]>): QuedasDeUm[] {
  const grupos = new Map<string, QuedasDeUm>()
  for (const tipo of ['site', 'link'] as const) {
    for (const q of listas[tipo]) {
      const chave = `${tipo}-${q.id}`
      const grupo = grupos.get(chave)
      if (!grupo) {
        grupos.set(chave, { chave, tipo, nome: q.nome, total: 1, minutos: q.minutos, ultima: q })
        continue
      }
      grupo.total += 1
      grupo.minutos += q.minutos
      if (instante(q.inicio) > instante(grupo.ultima.inicio)) grupo.ultima = q
    }
  }
  return [...grupos.values()].sort((a, b) => instante(b.ultima.inicio) - instante(a.ultima.inicio))
}

const instante = (iso: string) => new Date(iso).getTime()

/** "hoje às 14:33", "ontem às 05:50", "em 22/12 às 23:43". */
export function quandoCaiu(iso: string, agora: Date = new Date()): string {
  const quando = new Date(iso)
  const hora = quando.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })
  const ontem = new Date(agora)
  ontem.setDate(agora.getDate() - 1)
  const mesmoDia = (d: Date) => d.toDateString() === quando.toDateString()
  if (mesmoDia(agora)) return `hoje às ${hora}`
  if (mesmoDia(ontem)) return `ontem às ${hora}`
  return `em ${quando.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit' })} às ${hora}`
}
