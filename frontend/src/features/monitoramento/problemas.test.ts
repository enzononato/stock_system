import { describe, expect, it } from 'vitest'
import type { Problema } from '@/api/zabbix'
import { agruparPorCausa, lerProblema } from './problemas'

const ler = (nome: string, outro_antivirus: string | null = null) => lerProblema({ nome, outro_antivirus })

describe('avisos do Zabbix em português', () => {
  it.each([
    ['Computador desligado ou sem comunicacao com o agente', 'Computador desligado ou fora da rede', true],
    ['Fora do ar: sem resposta ao ping', 'Não responde na rede', false],
    ['ICMP Ping: Unavailable by ICMP ping', 'Não responde na rede', false],
    ['Windows updates: No Security KB installed in the last 60 days (current: 2664 days)', 'Sem atualização de segurança há 2.664 dias', false],
    ['Windows: FS [Sistema(C:)]: Space is critically low (used > 90%, total 99.4GB)', 'Disco C: quase cheio', false],
    ['Windows: FS [(D:)]: Space is low (used > 80%, total 99.4GB)', 'Disco D: enchendo', false],
    ['Windows: Firewall [Public] is disabled', 'Firewall do Windows desligado na rede pública', false],
    ['Windows: Interface Realtek(Ethernet): Link down', 'Placa de rede sem conexão', true],
    ['Windows: "mysql" (mysql) is not running (startup type automatic)', 'Banco de dados MySQL parado', false],
    [
      'Windows: "HP LaserJet Service" (HP LaserJet Service) is not running (startup type automatic)',
      'HP LaserJet Service parado', true,
    ],
    ['Windows: Aviso novo', 'Aviso novo', false],
  ])('%s', (nome, titulo, rotina) => {
    expect(ler(nome)).toMatchObject({ titulo, rotina })
  })

  it('Defender desligado só é rotina quando há outro antivírus', () => {
    const nome = 'Windows: Defender real-time protection is off'
    expect(ler(nome).rotina).toBe(false)
    expect(ler(nome, 'Bitdefender').rotina).toBe(true)
  })
})

describe('agruparPorCausa', () => {
  const problema = (id: string, nome: string, severidade: number, equipamento: string): Problema => ({
    id, nome, severidade, nivel: null, seguranca: false, outro_antivirus: null, reconhecido: false, desde: '',
    equipamento: { id: equipamento, nome: equipamento, tipo: 'PCs', local: null },
  })

  it('junta o mesmo motivo, conta máquinas e deixa a rotina por último', () => {
    const grupos = agruparPorCausa([
      problema('1', 'Computador desligado', 4, 'a'),
      problema('2', 'Windows: Firewall [Domain] is disabled', 2, 'b'),
      problema('3', 'Windows: Firewall [Public] is disabled', 2, 'b'),
      problema('4', 'Windows: Is not licensed', 3, 'c'),
    ])
    expect(grupos.map((g) => [g.causa, g.problemas.length, g.equipamentos])).toEqual([
      ['Windows não ativado', 1, 1],
      ['Firewall do Windows desligado', 2, 1],
      ['Computador desligado ou fora da rede', 1, 1],
    ])
  })
})
