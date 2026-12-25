import { describe, expect, it } from 'vitest'
import type { EquipamentoMonitorado, SituacaoEquipamento } from '@/api/zabbix'
import { onlineNaRede } from './naRede'

const camera = (ip: string | null, situacao: SituacaoEquipamento, tipo = 'Cameras'): EquipamentoMonitorado => ({
  id: String(ip), nome: 'Camera', tipo, local: null, ip, situacao, latencia_ms: null, problemas: 0,
})

describe('onlineNaRede', () => {
  it('diz quais câmeras respondem e cala quando não sabe', () => {
    const mapa = onlineNaRede([
      camera('10.0.5.9', 'no_ar'),
      camera('10.0.5.10', 'fora'),
      camera('10.0.5.11', 'sem_dados'),
      camera('10.0.5.12', 'manutencao'),
      camera(null, 'no_ar'),
      camera('10.0.5.13', 'no_ar', 'Impressoras'),
    ])
    expect([...mapa.entries()]).toEqual([['cam_10_0_5_9', true], ['cam_10_0_5_10', false]])
  })
})
