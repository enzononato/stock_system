import { describe, expect, it } from 'vitest'
import type { Limite } from '@/api/alertas'
import type { Site } from '@/api/sites'
import type { EquipamentoMonitorado } from '@/api/zabbix'
import { alvosDe, conferenciaParada, fraseLimite, limiteDe } from './alertas'

const limite = (parcial: Partial<Limite>): Limite => ({
  id: 1, medida: 'memoria', alvo_id: null, alvo_nome: null, valor: 90, duracao_min: 10, gravidade: 'atencao',
  ativo: true, avisar_email: true, abrir_chamado: false, ...parcial,
})
const eq = (id: string, nome: string, tipo: string, local: string | null = null): EquipamentoMonitorado => ({
  id, nome, tipo, local, ip: null, situacao: 'no_ar', latencia_ms: null, problemas: 0,
})

describe('fraseLimite', () => {
  it.each([
    [{}, '90% ou mais por 10 minutos'],
    [{ duracao_min: 1 }, '90% ou mais por 1 minuto'],
    [{ medida: 'site_dominio', valor: 30, duracao_min: 0 }, 'Faltando 30 dias ou menos'],
    [{ medida: 'site_certificado', valor: 1, duracao_min: 0 }, 'Faltando 1 dia ou menos'],
    [{ duracao_min: 0 }, '90% ou mais, avisa na hora'],
    [{ medida: 'link_lento', valor: 150 }, '150 ms ou mais por 10 minutos'],
    [{ medida: 'link_fora', valor: null, duracao_min: 5 }, 'Fora do ar por 5 minutos'],
    [{ medida: 'energia', valor: 60, duracao_min: 3 }, '60% da unidade fora do ar por 3 minutos'],
    [{ medida: 'site_fora', valor: null, duracao_min: 3 }, 'Fora do ar por 3 minutos'],
    [{ medida: 'site_lento', valor: 5000 }, '5000 ms ou mais por 10 minutos'],
    [{ medida: 'zabbix_fora', valor: null, duracao_min: 5 }, 'Sem resposta por 5 minutos'],
  ] as [Partial<Limite>, string][])('%o → %s', (parcial, texto) => {
    expect(fraseLimite(limite(parcial))).toBe(texto)
  })
})

describe('limiteDe', () => {
  const lista = [
    limite({ id: 1 }),
    limite({ id: 2, alvo_id: '7', valor: 95 }),
    limite({ id: 3, alvo_id: '8', ativo: false }),
    limite({ id: 4, medida: 'disco', ativo: false }),
  ]
  it('o do próprio alvo vale no lugar do geral, até para desligar', () => {
    expect(limiteDe(lista, 'memoria', '1')).toBe(90)
    expect(limiteDe(lista, 'memoria', '7')).toBe(95)
    expect(limiteDe(lista, 'memoria', '8')).toBeNull()
    expect(limiteDe(lista, 'disco', '1')).toBeNull()
    expect(limiteDe(undefined, 'memoria', '1')).toBeNull()
  })
})

it('alvosDe lista só quem a medida acompanha', () => {
  const lista = [
    eq('1', 'SRV', 'Servidores', 'JUAZEIRO'), eq('2', 'VM', 'Maquinas virtuais', 'JUAZEIRO'), eq('3', 'Internet A', 'Links'),
    eq('4', 'PC', 'PCs', 'PAULO-AFONSO'), eq('5', 'SW', 'Switches', 'JUAZEIRO'), eq('6', 'AP', 'APs', 'JUAZEIRO'),
  ]
  expect(alvosDe('memoria', lista)).toEqual([{ id: '1', nome: 'SRV' }, { id: '2', nome: 'VM' }])
  expect(alvosDe('link_fora', lista)).toEqual([{ id: '3', nome: 'Internet A' }])
  // Unidade pequena não entra: com menos de 3 equipamentos não dá para deduzir falta de energia.
  expect(alvosDe('energia', lista)).toEqual([{ id: 'JUAZEIRO', nome: 'JUAZEIRO' }])
  expect(alvosDe('zabbix_fora', lista)).toEqual([])
  expect(alvosDe('site_fora', lista, [{ id: 9, nome: 'Portal' } as Site])).toEqual([{ id: '9', nome: 'Portal' }])
})

it('conferenciaParada avisa quando os limites deixaram de ser conferidos', () => {
  const agora = new Date('2026-12-20T13:10:00Z')
  expect(conferenciaParada('2026-12-20T13:09:00Z', agora)).toBe(false)
  expect(conferenciaParada('2026-12-20T13:00:00Z', agora)).toBe(true)
  expect(conferenciaParada(null, agora)).toBe(true)
})
