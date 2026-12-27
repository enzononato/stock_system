import { describe, expect, it } from 'vitest'
import type { EquipamentoMonitorado } from '@/api/zabbix'
import { doDia, doPeriodo, limiteAparece, nomeDoLink, ordenarLinks, resumoLink } from './links'

const eq = (parcial: Partial<EquipamentoMonitorado> = {}): EquipamentoMonitorado => ({
  id: '1', nome: 'Internet JUAZEIRO - Google', tipo: 'Links', local: null, ip: null, situacao: 'no_ar', latencia_ms: 12, problemas: 0, ...parcial,
})
const ponto = (minuto: string, tempo_ms: number | null, visitas = 15, falhas = 0) => ({ inicio: `2026-12-25T10:${minuto}:00-03:00`, tempo_ms, visitas, falhas })

it.each([
  ['Internet JUAZEIRO - Google', 'JUAZEIRO', 'Google'],
  ['Internet - SENHOR-DO-BONFIM - 203.0.113.178', 'SENHOR DO BONFIM', '203.0.113.178'],
  ['Internet - A IDENTIFICAR - 198.51.100.122', 'A IDENTIFICAR', '198.51.100.122'],
  ['Link reserva', 'Link reserva', null],
])('nomeDoLink(%s)', (nome, lugar, detalhe) => {
  expect(nomeDoLink(nome)).toEqual({ lugar, detalhe })
})

describe('leituras', () => {
  it('do dia: resposta e falta de resposta em cada ponto', () => {
    const d = doDia({ equipamento: eq(), disponibilidade_pct: 77.8, serie: [ponto('00', 10), ponto('15', null, 15, 15), ponto('30', 20, 15, 3), ponto('45', null, 0)] })
    expect(d).toMatchObject({ passoMinutos: 15, resposta: [10, null, 20, null], falha: [0, 100, 20, null], noArPct: 77.8 })
    // 15 min sem resposta nenhuma e 20% de outros 15 min.
    expect(resumoLink(d)).toEqual({ media: 15, pior: 20, minutosFora: 18 })
  })

  it('do período: o tempo no ar vem da falta de resposta', () => {
    const [d] = doPeriodo({
      passo_minutos: 60, momentos: ['a', 'b', 'c'],
      equipamentos: [{ equipamento: eq(), medidas: { resposta_ms: [5, null, 7], sem_resposta_pct: [0, 100, null] } }, { equipamento: eq({ id: '2' }), medidas: {} }],
    })
    expect([d.noArPct, d.passoMinutos]).toEqual([50, 60])
  })
})

it('o link com problema vem primeiro', () => {
  const l = (id: string, noArPct: number | null, situacao: EquipamentoMonitorado['situacao'] = 'no_ar') => ({
    equipamento: eq({ id, situacao }), noArPct, momentos: [], passoMinutos: 15, resposta: [], falha: [],
  })
  expect(ordenarLinks([l('a', 100), l('b', 38), l('c', 99.9, 'fora'), l('d', null)]).map((x) => x.equipamento.id)).toEqual(['c', 'b', 'a', 'd'])
})

it('a linha do limite só aparece quando a resposta chega perto dele', () => {
  expect(limiteAparece(150, [8, 10, null])).toBe(false)
  expect(limiteAparece(150, [8, 120])).toBe(true)
  expect(limiteAparece(null, [500])).toBe(false)
})
