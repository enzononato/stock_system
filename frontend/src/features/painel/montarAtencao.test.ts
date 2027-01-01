import { describe, expect, it } from 'vitest'
import type { EquipamentoMonitorado, Problema } from '@/api/zabbix'
import type { Site } from '@/api/sites'
import type { Alerta } from '@/api/painel'
import type { AlertaRede } from '@/api/alertas'
import { montarAtencao } from './montarAtencao'

const eq = (parcial: Partial<EquipamentoMonitorado>): EquipamentoMonitorado => ({
  id: '1', nome: 'Catraca', tipo: 'Catracas', local: 'PETROLINA', ip: null, situacao: 'fora', latencia_ms: null, problemas: 0, ...parcial,
})
const problema = (id: string, nome: string, tipo: string, severidade = 3): Problema => ({
  id, nome, severidade, nivel: null, seguranca: false, outro_antivirus: null, reconhecido: false, desde: '',
  equipamento: { id, nome: id, tipo, local: null },
})

const SEM_DADOS = { desde: null, operadora: null, contato: null, endereco: null, serie: [] }

describe('montarAtencao', () => {
  it('o alerta dos limites vem primeiro e não se repete como "fora do ar" nem como disco cheio', () => {
    const ativo = (parcial: Partial<AlertaRede>): AlertaRede => ({
      id: 1, medida: 'servidor_fora', alvo_id: '1', alvo_nome: 'SRV', local: null, gravidade: 'critico', valor: null, pior_valor: null,
      limite: null, detalhe: null, texto: 'Servidor fora do ar.', desde: '', encerrado_em: null, chamado_id: null, ...parcial,
    })
    const itens = montarAtencao({
      zabbix: { lido_em: '', problemas: [], equipamentos: [eq({ nome: 'SRV', tipo: 'Servidores' }), eq({ id: '2' })] },
      servidores: [{ equipamento: eq({ id: '7', nome: 'ERP', situacao: 'no_ar' }), cpu_pct: 1, memoria_pct: 1, discos: [{ nome: 'C:', usado_pct: 95 }] }],
      ativos: [ativo({}), ativo({ id: 2, medida: 'disco', alvo_id: '7', alvo_nome: 'ERP', gravidade: 'atencao', texto: 'Disco C: em 95% (limite 90%).' })],
    })
    expect(itens.map((i) => [i.texto, i.detalhe, i.tom])).toEqual([
      ['SRV', 'Servidor fora do ar.', 'danger'],
      ['ERP', 'Disco C: em 95% (limite 90%).', 'maintenance'],
      ['Catraca está fora do ar', 'Catracas, PETROLINA', 'danger'],
    ])
    expect(itens[0].link).toBe('/monitoramento?aba=alertas')
  })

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
        { equipamento: eq({ id: '5', nome: 'Internet A', tipo: 'Links', situacao: 'no_ar' }), disponibilidade_pct: 38.94, ...SEM_DADOS },
        { equipamento: eq({ id: '6', nome: 'Internet B', tipo: 'Links', situacao: 'no_ar' }), disponibilidade_pct: 100, ...SEM_DADOS },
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

  it('chamado atrasado entra na lista e leva à fila deles', () => {
    expect(montarAtencao({ chamadosAtrasados: 0 })).toEqual([])
    expect(montarAtencao({ chamadosAtrasados: 1 })[0].texto).toBe('1 chamado passou do prazo')
    expect(montarAtencao({ chamadosAtrasados: 3 })[0]).toMatchObject({ texto: '3 chamados passaram do prazo', link: '/chamados?situacao=atrasados' })
  })

  it('cópia de segurança com problema entra na lista e leva à tela dela', () => {
    expect(montarAtencao({ copia: null })).toEqual([])
    expect(montarAtencao({ copia: 'Sem cópia de segurança há 3 dia(s)' })).toEqual([
      { chave: 'copia', texto: 'Sem cópia de segurança há 3 dia(s)', detalhe: 'Cópia de segurança', link: '/copias', tom: 'danger' },
    ])
  })

  it('sem nada lido, não inventa aviso', () => {
    expect(montarAtencao({})).toEqual([])
  })
})
