import { describe, expect, it } from 'vitest'
import type { EquipamentoMonitorado, LinkInternet } from '@/api/zabbix'
import { doPeriodo, enderecoDoLink, latenciaGeral, limiteAparece, linkDoContato, nomeDoLink, ordenarLinks, resumoLink } from './links'

const eq = (parcial: Partial<EquipamentoMonitorado> = {}): EquipamentoMonitorado => ({
  id: '1', nome: 'Internet JUAZEIRO - Google', tipo: 'Links', local: null, ip: null, situacao: 'no_ar', latencia_ms: 12, problemas: 0, ...parcial,
})
const ponto = (minuto: string, tempo_ms: number | null, pico_ms = tempo_ms) => ({ inicio: `2026-12-25T10:${minuto}:00-03:00`, tempo_ms, pico_ms, visitas: 15, falhas: 0 })

it.each([
  ['Internet JUAZEIRO - Google', 'JUAZEIRO', 'Google'],
  ['Internet - SENHOR-DO-BONFIM - 203.0.113.178', 'SENHOR DO BONFIM', '203.0.113.178'],
  ['Internet - A IDENTIFICAR - 198.51.100.122', 'A IDENTIFICAR', '198.51.100.122'],
  ['Link reserva', 'Link reserva', null],
])('nomeDoLink(%s)', (nome, lugar, detalhe) => {
  expect(nomeDoLink(nome)).toEqual({ lugar, detalhe })
})

describe('leituras', () => {
  it('o tempo sem resposta soma as falhas de cada ponto', () => {
    // 15 min sem resposta nenhuma e 20% de outros 15 min.
    expect(resumoLink({ resposta: [10, null, 20, null], falha: [0, 100, 20, null], passoMinutos: 15 })).toEqual({ media: 15, pior: 20, minutosFora: 18 })
  })

  it('de todos os links: a média entre eles e o mais lento em cada instante', () => {
    const l = (...serie: LinkInternet['serie']) => ({ serie }) as LinkInternet
    expect(latenciaGeral([l(ponto('00', 10, 12), ponto('15', null)), l(ponto('00', 21, 90), ponto('15', null)), l()])).toEqual({
      momentos: ['2026-12-25T10:00:00-03:00', '2026-12-25T10:15:00-03:00'],
      medidas: { resposta_ms: [15.5, null], pico_ms: [90, null] },
    })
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
  const l = (id: string, pct: number | null, situacao: EquipamentoMonitorado['situacao'] = 'no_ar') => ({ equipamento: eq({ id, situacao }), pct })
  const ordem = ordenarLinks([l('a', 100), l('b', 38), l('c', 99.9, 'fora'), l('d', null)], (x) => x.pct)
  expect(ordem.map((x) => x.equipamento.id)).toEqual(['c', 'b', 'a', 'd'])
})

it.each([
  ['(74) 3541-0000', 'tel:7435410000'],
  ['+55 74 99999-0000', 'tel:+5574999990000'],
  ['0800 123 4567', 'tel:08001234567'],
  ['https://wa.me/5574999990000', 'https://wa.me/5574999990000'],
  ['noc@operadora.com.br', 'mailto:noc@operadora.com.br'],
  ['Falar com o suporte, ramal 12', null],
  ['javascript:alert(1)', null],
  [null, null],
])('linkDoContato(%s)', (contato, esperado) => {
  expect(linkDoContato(contato)).toBe(esperado)
})

it('abre o endereço informado ou, sem ele, o IP do link', () => {
  expect(enderecoDoLink({ endereco: 'http://10.0.0.1:8080', equipamento: eq({ ip: '1.2.3.4' }) })).toBe('http://10.0.0.1:8080')
  expect(enderecoDoLink({ endereco: null, equipamento: eq({ ip: '1.2.3.4' }) })).toBe('http://1.2.3.4')
  expect(enderecoDoLink({ endereco: null, equipamento: eq() })).toBeNull()
})

it('a linha do limite só aparece quando a resposta chega perto dele', () => {
  expect(limiteAparece(150, [8, 10, null])).toBe(false)
  expect(limiteAparece(150, [8, 120])).toBe(true)
  expect(limiteAparece(null, [500])).toBe(false)
})
