import { describe, expect, it } from 'vitest'
import type { EquipamentoMonitorado, Problema } from '@/api/zabbix'
import type { Site } from '@/api/sites'
import type { Alerta } from '@/api/painel'
import { montarAtencao } from './montarAtencao'

const eq = (parcial: Partial<EquipamentoMonitorado>): EquipamentoMonitorado => ({
  id: '1', nome: 'Catraca', tipo: 'Catracas', local: 'PETROLINA', ip: null, situacao: 'fora', latencia_ms: null, problemas: 0, ...parcial,
})
const problema = (id: string, nome: string, tipo: string, severidade = 3): Problema => ({
  id, nome, severidade, nivel: null, seguranca: false, outro_antivirus: null, reconhecido: false, desde: '',
  equipamento: { id, nome: id, tipo, local: null },
})

describe('montarAtencao', () => {
  it('junta rede, sites, links, servidores, alertas e computadores, com o que parou primeiro', () => {
    const itens = montarAtencao({
      zabbix: {
        lido_em: '',
        equipamentos: [eq({}), eq({ id: '2', nome: 'PC-1', tipo: 'PCs' })],
        problemas: [
          problema('a', 'Windows: Is not licensed', 'PCs'),
          problema('b', 'Windows: Is not licensed', 'PCs'),
          problema('c', 'Computador desligado', 'PCs'),
          problema('d', 'Windows: Firewall [Public] is disabled', 'PCs', 2),
        ],
      },
      links: [
        { equipamento: eq({ id: '5', nome: 'Internet A', tipo: 'Links', situacao: 'no_ar' }), disponibilidade_pct: 38.94, serie: [] },
        { equipamento: eq({ id: '6', nome: 'Internet B', tipo: 'Links', situacao: 'no_ar' }), disponibilidade_pct: 100, serie: [] },
      ],
      servidores: [
        { equipamento: eq({ id: '7', nome: 'SRV', tipo: 'Servidores', situacao: 'no_ar' }), cpu_pct: 1, memoria_pct: 1, discos: [{ nome: 'C:', usado_pct: 91 }, { nome: 'D:', usado_pct: 50 }] },
      ],
      sites: [{ id: 3, nome: 'Vendas', situacao: 'fora', erro: 'Conexão recusada' } as Site],
      alertas: [{ tipo: 'colaborador_desligado', severidade: 'alta' } as Alerta, { tipo: 'garantia_vencendo', severidade: 'baixa' } as Alerta],
    })
    expect(itens.map((i) => i.texto)).toEqual([
      'Catraca está fora do ar',
      'O site Vendas está fora do ar',
      'Internet A caiu nas últimas 24 horas',
      'SRV está com o disco C: 91% cheio',
      'Colaborador desligado com equipamento: 1',
      'Windows não ativado em 2 computadores',
    ])
  })

  it('sem nada lido, não inventa aviso', () => {
    expect(montarAtencao({})).toEqual([])
  })
})
