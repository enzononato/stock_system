import type { ChamadoResumo } from '@/api/chamados'
import { formatarDuracao } from '@/lib/format'
import type { StatusTone } from '@/lib/status'
import { estaAberto } from './rotulos'

const HORA = 3_600_000
const DIA = 24 * HORA

export interface TextoPrazo {
  texto: string
  tom: StatusTone
}

const inicioDoDia = (d: Date) => new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime()

/** "Vence em 40 min", "Vence amanhã às 10:00", "Atrasado há 3 h". `null` = não há o que dizer. */
export function textoPrazo(
  c: Pick<ChamadoResumo, 'status' | 'prazo_em' | 'atrasado'>,
  agora: Date = new Date()
): TextoPrazo | null {
  if (!c.prazo_em) return null
  if (!estaAberto(c.status)) {
    if (c.status === 'cancelado') return null
    return c.atrasado ? { texto: 'Resolvido fora do prazo', tom: 'maintenance' } : { texto: 'Resolvido no prazo', tom: 'available' }
  }
  if (c.status === 'aguardando') return { texto: 'Prazo parado', tom: 'neutral' }
  const prazo = new Date(c.prazo_em)
  const falta = prazo.getTime() - agora.getTime()
  if (falta < 0) return { texto: `Atrasado há ${formatarDuracao(Math.round((-falta / HORA) * 10) / 10)}`, tom: 'danger' }
  if (falta < HORA) return { texto: `Vence em ${Math.max(1, Math.round(falta / 60_000))} min`, tom: 'maintenance' }
  const hora = prazo.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })
  const dias = Math.round((inicioDoDia(prazo) - inicioDoDia(agora)) / DIA)
  const dia = dias === 0 ? 'hoje' : dias === 1 ? 'amanhã' : prazo.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit' })
  return { texto: `Vence ${dia} às ${hora}`, tom: 'neutral' }
}
