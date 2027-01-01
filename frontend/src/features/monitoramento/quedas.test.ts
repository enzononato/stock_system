import { expect, it } from 'vitest'
import type { QuedaDe } from '@/api/sites'
import { agruparQuedas, quandoCaiu } from './quedas'

const queda = (id: string, inicio: string, minutos: number): QuedaDe => ({ id, nome: `n${id}`, inicio, fim: inicio, minutos, motivo: null })

it('junta as quedas de cada um, sem misturar site e link de mesmo número', () => {
  const grupos = agruparQuedas({
    site: [queda('1', '2026-12-27T10:00:00-03:00', 5)],
    link: [queda('1', '2026-12-26T10:00:00-03:00', 60), queda('1', '2026-12-27T12:00:00-03:00', 10)],
  })
  expect(grupos.map((g) => [g.tipo, g.total, g.minutos, g.ultima.minutos])).toEqual([['link', 2, 70, 10], ['site', 1, 5, 5]])
})

it('diz quando caiu do jeito que se fala', () => {
  const agora = new Date(2026, 11, 27, 15, 0)
  const em = (dia: number, hora: number) => quandoCaiu(new Date(2026, 11, dia, hora, 33).toISOString(), agora)
  expect([em(27, 14), em(26, 23), em(22, 5)]).toEqual(['hoje às 14:33', 'ontem às 23:33', 'em 22/12 às 05:33'])
})
