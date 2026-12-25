import { expect, it } from 'vitest'
import { formatDia, tempoDeCasa } from './format'

it('formatDia não anda um dia para trás por causa do fuso', () => {
  expect(formatDia('2020-03-02')).toBe('02/03/2020')
  expect(formatDia('2020-03-02T00:00:00')).toBe('02/03/2020')
  expect(formatDia(null)).toBe('')
})

it.each([
  ['2020-03-02', null, '6 anos e 9 meses'],
  ['2026-12-26', null, ''],
  ['2026-12-01', null, 'Menos de um mês'],
  ['2025-12-25', null, '1 ano'],
  ['2025-12-26', null, '11 meses'],
  ['2020-01-10', '2021-02-10', '1 ano e 1 mês'],
  [null, null, ''],
])('tempoDeCasa de %s até %s', (admissao, demissao, esperado) => {
  expect(tempoDeCasa(admissao, demissao, new Date(2026, 11, 25))).toBe(esperado)
})
