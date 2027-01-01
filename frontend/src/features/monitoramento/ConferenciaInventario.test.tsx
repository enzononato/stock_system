import { describe, expect, it } from 'vitest'
import { screen, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { http, HttpResponse } from 'msw'
import { MemoryRouter, Route, Routes, useLocation } from 'react-router-dom'
import type { Conferencia, EquipamentoMonitorado, ItemConferido } from '@/api/zabbix'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import { ConferenciaInventario } from './ConferenciaInventario'

const pc = (nome: string): EquipamentoMonitorado => ({
  id: nome, nome, tipo: 'PCs', local: 'JUAZEIRO', ip: '10.99.1.16', situacao: 'no_ar', latencia_ms: null, problemas: 0,
})
const item = (id: number, extra: Partial<ItemConferido> = {}): ItemConferido => ({
  id, tipo: 'Notebook', brand: 'Dell', model: 'Latitude 5420', host: null, ip: null, revenda: 'Revalle Juazeiro',
  status: 'Indisponível', colaborador: 'Maria Souza', ...extra,
})

const DADOS: Conferencia = {
  conferidos: 5,
  sem_cadastro: [pc('JZ-1200')],
  fora_do_zabbix: [
    { ...item(7, { host: 'JZ-0001' }), motivo: 'nao_encontrado' },
    { ...item(8, { tipo: 'Impressora' }), motivo: 'sem_identificacao' },
  ],
  repetidos: [{ equipamento: pc('JZ-1500'), itens: [item(10), item(11)] }],
}

/** O que a tela de cadastro recebe. */
function Recebido() {
  return <pre>{JSON.stringify(useLocation().state)}</pre>
}

function montar(resposta: () => Response = () => HttpResponse.json(DADOS)) {
  server.use(http.get('/api/zabbix/conferencia', resposta))
  return renderWithClient(
    <MemoryRouter>
      <Routes>
        <Route path="/" element={<ConferenciaInventario />} />
        <Route path="/register" element={<Recebido />} />
      </Routes>
    </MemoryRouter>
  )
}

describe('ConferenciaInventario', () => {
  it('abre no que está na rede e não foi cadastrado', async () => {
    montar()
    expect(await screen.findByText('JZ-1200')).toBeInTheDocument()
    expect(screen.getByText(/^5 equipamentos conferem/)).toBeInTheDocument()
    expect(screen.queryByText('JZ-0001')).not.toBeInTheDocument()
  })

  it('leva o que está sem cadastro para o formulário, já preenchido', async () => {
    montar()
    await userEvent.click(await screen.findByRole('link', { name: 'Cadastrar JZ-1200' }))
    expect(screen.getByText(/"origem":"zabbix"/)).toHaveTextContent('"campos":{"host":"JZ-1200"}')
  })

  it('mostra o cadastro que não está no Zabbix e o que fazer', async () => {
    montar()
    await userEvent.click(await screen.findByRole('button', { name: /^Cadastrado e fora do Zabbix\s*2$/ }))
    const linha = within(screen.getByText('JZ-0001').closest('tr')!)
    expect(linha.getByRole('link')).toHaveAttribute('href', '/items/7')
    expect(linha.getByText('Não está no Zabbix')).toBeInTheDocument()
    expect(linha.getByText('MARIA SOUZA')).toBeInTheDocument()
    expect(screen.getByText('Preencher o IP')).toBeInTheDocument()
  })

  it('mostra os cadastros da mesma máquina', async () => {
    montar()
    await userEvent.click(await screen.findByRole('button', { name: /^Cadastro repetido\s*1$/ }))
    const linha = within(screen.getByText('JZ-1500').closest('tr')!)
    expect(linha.getAllByRole('link').map((l) => l.getAttribute('href'))).toEqual(['/items/10', '/items/11'])
  })

  it('com o Zabbix fora do ar, mostra o motivo', async () => {
    montar(() => HttpResponse.json({ detail: 'Não foi possível falar com o Zabbix.' }, { status: 503 }))
    expect(await screen.findByText('Não foi possível falar com o Zabbix.')).toBeInTheDocument()
  })
})
