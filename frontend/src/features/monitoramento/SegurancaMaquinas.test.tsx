import { describe, expect, it } from 'vitest'
import { screen, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { http, HttpResponse } from 'msw'
import { MemoryRouter } from 'react-router-dom'
import type { Maquina } from '@/api/zabbix'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import { SegurancaMaquinas } from './SegurancaMaquinas'

function maquina(nome: string, local: string, extra: Partial<Maquina> = {}): Maquina {
  return {
    equipamento: { id: nome, nome, tipo: 'PCs', local, ip: '10.0.0.1', situacao: 'no_ar', latencia_ms: null, problemas: 0 },
    item: null, sistema: 'Windows 11 Pro', memoria_gb: 16, disco_total_gb: 476, disco_usado_pct: 40,
    antivirus: 'Bitdefender', dias_sem_atualizacao: 13, bitlocker: true, ativado: true, ligado_desde: null,
    lido_em: '2026-12-24T12:00:00-03:00', pendencias: [], ...extra,
  }
}

const MAQUINAS = [
  maquina('JZ-1500', 'JUAZEIRO', { item: { id: 7, colaborador: 'Maria Souza', revenda: 'Revalle Juazeiro' } }),
  maquina('PE-1020', 'PETROLINA', {
    antivirus: null, dias_sem_atualizacao: 104, bitlocker: false,
    pendencias: ['sem_antivirus', 'sem_atualizacao', 'sem_bitlocker'],
  }),
  maquina('SE-1006', 'SERRINHA', {
    antivirus: null, sistema: null, dias_sem_atualizacao: null, bitlocker: null, lido_em: null,
  }),
]

function montar(resposta = () => HttpResponse.json({ maquinas: MAQUINAS })) {
  server.use(http.get('/api/zabbix/maquinas', resposta))
  return renderWithClient(
    <MemoryRouter>
      <SegurancaMaquinas />
    </MemoryRouter>
  )
}
const linha = (nome: string) => within(screen.getByText(nome).closest('tr')!)

describe('SegurancaMaquinas', () => {
  it('mostra antivírus, atualização e com quem está o computador', async () => {
    montar()
    expect(await screen.findByRole('link', { name: 'MARIA SOUZA' })).toHaveAttribute('href', '/items/7?aba=zabbix')
    expect(linha('JZ-1500').getByText('Bitdefender')).toBeInTheDocument()
    expect(linha('PE-1020').getByText('Nenhum ativo')).toBeInTheDocument()
    expect(linha('PE-1020').getByText('há 104 dias')).toBeInTheDocument()
    expect(linha('PE-1020').getByText('Sem cadastro')).toBeInTheDocument()
    expect(screen.getByText('2 de 3 computadores com leitura nas últimas 24 horas.')).toBeInTheDocument()
  })

  it('sem leitura não acusa falta de antivírus', async () => {
    montar()
    expect(await screen.findByText(/sem leitura recente/)).toBeInTheDocument()
    expect(linha('SE-1006').queryByText('Nenhum ativo')).not.toBeInTheDocument()
  })

  it('o quadro da pendência filtra, e o segundo clique tira o filtro', async () => {
    montar()
    const quadro = await screen.findByRole('button', { name: /^Sem antivírus\s*1$/ })
    await userEvent.click(quadro)
    expect(screen.queryByText('JZ-1500')).not.toBeInTheDocument()
    expect(screen.getByText('PE-1020')).toBeInTheDocument()
    await userEvent.click(quadro)
    expect(screen.getByText('JZ-1500')).toBeInTheDocument()
  })

  it('com o Zabbix fora do ar, mostra o motivo', async () => {
    montar(() => HttpResponse.json({ detail: 'Não foi possível falar com o Zabbix.' }, { status: 503 }) as never)
    expect(await screen.findByText('Não foi possível falar com o Zabbix.')).toBeInTheDocument()
  })
})
