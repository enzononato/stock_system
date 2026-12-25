import { describe, expect, it } from 'vitest'
import { screen } from '@testing-library/react'
import { http, HttpResponse } from 'msw'
import type { Item } from '@/api/items'
import type { FichaZabbix } from '@/api/zabbix'
import { getItemDetailTabs } from '@/features/item-detail/registry'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import tab from './zabbix'

const VAZIA: FichaZabbix = { vinculo: null, equipamento: null, problemas: [], maquina: null }
const FICHA: FichaZabbix = {
  vinculo: 'host',
  equipamento: {
    id: '1', nome: 'JZ-1500', tipo: 'PCs', local: 'JUAZEIRO', ip: '10.99.1.16', situacao: 'no_ar',
    latencia_ms: null, problemas: 1,
  },
  problemas: [
    {
      id: '9', nome: 'Windows: Defender real-time protection is off', severidade: 3, nivel: null, seguranca: false,
      outro_antivirus: 'Bitdefender', reconhecido: false, desde: '2026-12-24T09:00:00-03:00',
      equipamento: { id: '1', nome: 'JZ-1500', tipo: 'PCs', local: 'JUAZEIRO' },
    },
  ],
  maquina: {
    sistema: 'Windows 11 Pro', memoria_gb: 16, disco_total_gb: 476, disco_usado_pct: 95, antivirus: 'Bitdefender',
    dias_sem_atualizacao: 13, bitlocker: false, ativado: true, ligado_desde: null,
    lido_em: '2026-12-24T12:00:00-03:00', pendencias: ['disco_cheio', 'sem_bitlocker'],
  },
}

function montar(ficha: FichaZabbix, item: Partial<Item> = { host: 'JZ-1500' }) {
  server.use(
    http.get('/api/zabbix/itens/7', () => HttpResponse.json(ficha)),
    http.get('/api/zabbix/itens/7/graficos', () => HttpResponse.json({ passo_minutos: 15, momentos: [], equipamentos: [] }))
  )
  return renderWithClient(<tab.Component item={{ id: 7, ...item } as Item} />)
}

describe('Aba Zabbix do equipamento', () => {
  it('mostra a situação, a máquina e os problemas', async () => {
    montar(FICHA)
    expect(await screen.findByText('No ar')).toBeInTheDocument()
    expect(screen.getByText('10.99.1.16')).toBeInTheDocument()
    expect(screen.getByText('476 GB, 95% usado')).toBeInTheDocument()
    expect(screen.getByText('Disco cheio')).toBeInTheDocument()
    expect(screen.getByText('Protegido pelo Bitdefender: não é falha.')).toBeInTheDocument()
  })

  it('impressora não tem dados de máquina, mas mostra o tempo de resposta', async () => {
    montar({ ...FICHA, vinculo: 'ip', maquina: null, problemas: [], equipamento: { ...FICHA.equipamento!, latencia_ms: 2.5 } })
    expect(await screen.findByText('2,5 ms')).toBeInTheDocument()
    expect(screen.queryByText('Antivírus')).not.toBeInTheDocument()
    expect(screen.getByText('Nenhum problema aberto.')).toBeInTheDocument()
  })

  it('diz o que fazer quando não acha o equipamento', async () => {
    montar(VAZIA)
    expect(await screen.findByText(/não tem um equipamento com o Host "JZ-1500"/)).toBeInTheDocument()
  })

  it('sem Host no cadastro, pede para preencher', async () => {
    montar(VAZIA, {})
    expect(await screen.findByText(/preencha no cadastro o Host/)).toBeInTheDocument()
  })

  it('o Jovem Aprendiz não vê a aba', () => {
    expect(getItemDetailTabs('Jovem Aprendiz').map((t) => t.id)).not.toContain('zabbix')
    expect(getItemDetailTabs('Técnico').map((t) => t.id)).toContain('zabbix')
  })
})
