import { describe, expect, it } from 'vitest'
import type { EquipamentoMonitorado, Problema } from '@/api/zabbix'
import { contarPorNivel, haQuanto, resumirTipos, rotuloSituacao } from './monitoramento'

function equipamento(tipo: string, situacao: EquipamentoMonitorado['situacao']): EquipamentoMonitorado {
  return { id: '1', nome: 'x', tipo, local: null, ip: null, situacao, latencia_ms: null, problemas: 0 }
}

describe('resumirTipos', () => {
  it('põe a infraestrutura antes dos computadores e conta quem está no ar', () => {
    const tipos = resumirTipos([
      equipamento('PCs', 'fora'),
      equipamento('PCs', 'no_ar'),
      equipamento('APs', 'no_ar'),
      equipamento('Links', 'no_ar'),
      equipamento('Links', 'fora'),
      equipamento('Firewalls', 'sem_dados'),
    ])
    expect(tipos.map((t) => t.tipo)).toEqual(['Links', 'Firewalls', 'APs', 'PCs'])
    expect(tipos[0]).toEqual({ tipo: 'Links', total: 2, noAr: 1, fora: 1, alerta: true })
    // Computador desligado é rotina, não alarme.
    expect(tipos[3]).toMatchObject({ fora: 1, alerta: false })
  })
})

describe('rotuloSituacao', () => {
  it('chama de desligado só o computador', () => {
    expect(rotuloSituacao(equipamento('PCs', 'fora'))).toEqual({ texto: 'Desligado', tom: 'retired' })
    expect(rotuloSituacao(equipamento('Links', 'fora'))).toEqual({ texto: 'Fora do ar', tom: 'danger' })
  })
})

describe('contarPorNivel', () => {
  it('soma por nível, na ordem em que os problemas chegam, com os sem nível no fim', () => {
    const nivel = (id: number, nome: string) => ({ id, nome, descricao: null, tom: 'danger' as const, severidade_min: id })
    const problema = (n: Problema['nivel']) => ({ nivel: n }) as Problema
    expect(
      contarPorNivel([problema(nivel(4, 'Alta')), problema(null), problema(nivel(3, 'Média')), problema(nivel(3, 'Média'))])
    ).toEqual([
      { nome: 'Alta', tom: 'danger', total: 1 },
      { nome: 'Média', tom: 'danger', total: 2 },
      { nome: 'Sem nível', tom: 'neutral', total: 1 },
    ])
  })
})

describe('haQuanto', () => {
  const agora = new Date('2026-12-24T12:00:00-03:00')
  it.each([
    ['2026-12-24T11:59:40-03:00', 'agora'],
    ['2026-12-24T11:15:00-03:00', 'há 45 min'],
    ['2026-12-24T07:00:00-03:00', 'há 5 h'],
    ['2026-12-20T12:00:00-03:00', 'há 4 dias'],
    ['2026-12-23T11:00:00-03:00', 'há 1 dia'],
  ])('%s → %s', (desde, esperado) => expect(haQuanto(desde, agora)).toBe(esperado))
})
