import { describe, expect, it } from 'vitest'
import type { EquipamentoMonitorado } from '@/api/zabbix'
import { estadoDoZabbix, lerEstadoColetor, unidadeDoLocal } from './estadoColetor'

const equipamento = (parcial: Partial<EquipamentoMonitorado>): EquipamentoMonitorado => ({
  id: '1', nome: 'JZ-1200', tipo: 'PCs', local: 'JUAZEIRO', ip: '10.99.1.16', situacao: 'no_ar', latencia_ms: null, problemas: 0, ...parcial,
})

describe('estadoDoZabbix', () => {
  it('computador vai pelo Host e sem tipo; impressora, pelo IP', () => {
    expect(estadoDoZabbix(equipamento({}))).toEqual({ origem: 'zabbix', local: 'JUAZEIRO', campos: { host: 'JZ-1200' }, tipoSugerido: null })
    expect(estadoDoZabbix(equipamento({ tipo: 'Impressoras' }))).toMatchObject({ campos: { ip: '10.99.1.16' }, tipoSugerido: 'Impressora' })
    expect(estadoDoZabbix(equipamento({ tipo: 'APs', ip: null }))).toMatchObject({ campos: {}, tipoSugerido: 'Access Point' })
  })

  it('passa pela conferência de quem recebe; o que não é preenchimento, não', () => {
    const estado = estadoDoZabbix(equipamento({}))
    expect(lerEstadoColetor(estado)).toEqual(estado)
    expect(lerEstadoColetor({ ...estado, local: 3 })).toBeNull()
    expect(lerEstadoColetor({ ...estado, origem: 'outro' })).toBeNull()
    expect(lerEstadoColetor({ ...estado, origem: 'coletor' })).toBeNull()
  })
})

describe('unidadeDoLocal', () => {
  const unidades = ['Revalle Juazeiro', 'Revalle Bonfim', 'Revalle Ribeira do Pombal', 'Revalle São Félix']
  it('acha a unidade pelo nome da cidade, sem ligar para acento nem traço', () => {
    expect(unidadeDoLocal('SENHOR-DO-BONFIM', unidades)).toBe('Revalle Bonfim')
    expect(unidadeDoLocal('SAO-FELIX', unidades)).toBe('Revalle São Félix')
  })
  it('na dúvida, não escolhe', () => {
    expect(unidadeDoLocal('JUAZEIRO', [...unidades, 'Depósito Juazeiro'])).toBeNull()
    expect(unidadeDoLocal('SERRINHA', unidades)).toBeNull()
    expect(unidadeDoLocal(null, unidades)).toBeNull()
  })
})
