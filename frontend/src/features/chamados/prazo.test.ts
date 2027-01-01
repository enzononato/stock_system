import { describe, expect, it } from 'vitest'
import type { StatusChamado } from '@/api/chamados'
import { textoPrazo } from './prazo'

const agora = new Date('2027-01-06T09:00:00')
const texto = (prazo_em: string | null, status: StatusChamado = 'aberto', atrasado = false) =>
  textoPrazo({ prazo_em, status, atrasado }, agora)

describe('textoPrazo', () => {
  it('diz quando vence, do minuto ao dia', () => {
    expect(texto('2027-01-06T09:40:00')).toEqual({ texto: 'Vence em 40 min', tom: 'maintenance' })
    expect(texto('2027-01-06T17:00:00')).toEqual({ texto: 'Vence hoje às 17:00', tom: 'neutral' })
    expect(texto('2027-01-07T08:30:00')?.texto).toBe('Vence amanhã às 08:30')
    expect(texto('2027-01-11T10:00:00')?.texto).toBe('Vence 11/01 às 10:00')
  })

  it('diz há quanto tempo atrasou, e para de contar quando aguarda', () => {
    expect(texto('2027-01-06T06:30:00')).toEqual({ texto: 'Atrasado há 2,5 h', tom: 'danger' })
    expect(texto('2027-01-06T06:30:00', 'aguardando')).toEqual({ texto: 'Prazo parado', tom: 'neutral' })
  })

  it('no resolvido diz se foi no prazo; sem prazo ou cancelado, nada', () => {
    expect(texto('2027-01-06T06:30:00', 'resolvido', true)?.texto).toBe('Resolvido fora do prazo')
    expect(texto('2027-01-06T06:30:00', 'resolvido')?.texto).toBe('Resolvido no prazo')
    expect(texto('2027-01-06T06:30:00', 'cancelado', true)).toBeNull()
    expect(texto(null)).toBeNull()
  })
})
