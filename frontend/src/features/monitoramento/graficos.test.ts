import { expect, it } from 'vitest'
import type { Graficos } from '@/api/zabbix'
import { formatarMedida, inicioDosDias, rotuloMomento, semVazioInicial, trechosSemResposta, ultimoValor } from './graficos'

const equipamento = { id: '1', nome: 'SRV', tipo: 'Servidores', local: null, ip: null, situacao: 'no_ar', latencia_ms: null, problemas: 0 } as const

function graficos(cpu: (number | null)[], memoria: (number | null)[]): Graficos {
  return {
    passo_minutos: 60,
    momentos: cpu.map((_, i) => `2026-12-25T${String(i).padStart(2, '0')}:00:00-03:00`),
    equipamentos: [{ equipamento: { ...equipamento }, medidas: { cpu_pct: cpu, memoria_pct: memoria } }],
  }
}

it('corta o começo em que o Zabbix ainda não tinha dados e diz desde quando há', () => {
  const { dados, desde } = semVazioInicial(graficos([null, null, null, null, 5], [null, null, null, 7, 8]))
  expect(desde).toBe('2026-12-25T03:00:00-03:00')
  expect(dados.momentos).toHaveLength(2)
  expect(dados.equipamentos[0].medidas).toEqual({ cpu_pct: [null, 5], memoria_pct: [7, 8] })
})

it('não corta por atraso de um ponto nem quando não há leitura nenhuma', () => {
  expect(semVazioInicial(graficos([null, 1, 2, 3], [null, 1, 2, 3])).desde).toBeNull()
  expect(semVazioInicial(graficos([null, null, null, null], [null, null, null, null])).dados.momentos).toHaveLength(4)
})

it('junta os momentos seguidos sem resposta', () => {
  expect(trechosSemResposta([0, 60, 100, null, 0, 33])).toEqual([{ de: 1, ate: 2, pct: 80 }, { de: 5, ate: 5, pct: 33 }])
  // Perda pequena ao lado de queda total fica num trecho próprio.
  expect(trechosSemResposta([2, 100])).toEqual([{ de: 0, ate: 0, pct: 2 }, { de: 1, ate: 1, pct: 100 }])
  expect(trechosSemResposta(undefined)).toEqual([])
})

it('escreve a data uma vez por dia e pula dias quando não cabem', () => {
  const horas = (dias: number, porDia: number) =>
    Array.from({ length: dias * porDia }, (_, i) => `2026-11-${String(1 + Math.floor(i / porDia)).padStart(2, '0')}T00:00:00-03:00`)
  expect(inicioDosDias(horas(3, 4))).toEqual([4, 8])
  expect(inicioDosDias(horas(30, 1)).length).toBeLessThanOrEqual(8)
  expect(inicioDosDias([])).toEqual([])
})

it('mostra valores e momentos em português', () => {
  expect(ultimoValor([1, 2, null])).toBe(2)
  expect(ultimoValor(undefined)).toBeNull()
  expect(formatarMedida('entrada_mbps', 1234.56)).toBe('1.234,6 Mb/s')
  expect(formatarMedida('cpu_pct', null)).toBe('—')
  const iso = new Date(2026, 11, 25, 14, 5).toISOString()
  expect([rotuloMomento(iso, 15), rotuloMomento(iso, 60), rotuloMomento(iso, 60, true)]).toEqual(['14:05', '25/12', '25/12 às 14:05'])
})
