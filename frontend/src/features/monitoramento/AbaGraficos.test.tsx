import { beforeAll, beforeEach, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { MemoryRouter } from 'react-router-dom'
import { ThemeProvider } from '@/lib/theme'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import { AbaGraficos } from './AbaGraficos'

const eq = (id: string, nome: string, tipo: string) => ({
  id, nome, tipo, local: null, ip: null, situacao: 'no_ar', latencia_ms: null, problemas: 0,
})
const momentos = ['2026-12-25T10:00:00-03:00', '2026-12-25T10:15:00-03:00', '2026-12-25T10:30:00-03:00']
let pedidos: string[]

beforeAll(() => {
  // O ResponsiveContainer do recharts exige ResizeObserver, que o jsdom não traz.
  vi.stubGlobal('ResizeObserver', class { observe() {} unobserve() {} disconnect() {} })
})

beforeEach(() => {
  pedidos = []
  server.use(
    http.get('/api/zabbix/graficos', ({ request }) => {
      const q = new URL(request.url).searchParams
      pedidos.push(`${q.get('grupo')} ${q.get('periodo')}`)
      const equipamentos =
        q.get('grupo') === 'links'
          ? [{ equipamento: eq('5', 'Internet Bonfim', 'Links'), medidas: { resposta_ms: [3, null, 4], sem_resposta_pct: [0, 100, 0] } }]
          : [
              { equipamento: eq('1', 'SRV-ERP', 'Servidores'), medidas: { cpu_pct: [10, 20, 30], memoria_pct: [50, 51, 52.5], entrada_mbps: [1, 2, 3], saida_mbps: [0, 0, 0.5] } },
              { equipamento: eq('2', 'SRV-PARADO', 'Servidores'), medidas: {} },
            ]
      return HttpResponse.json({ passo_minutos: 15, momentos, equipamentos })
    }),
    http.get('/api/zabbix/quedas', ({ request }) => {
      pedidos.push(`quedas ${new URL(request.url).searchParams.get('dias')}`)
      return HttpResponse.json({
        por_dia: [{ dia: '2026-12-24', quedas: 0 }, { dia: '2026-12-25', quedas: 47 }],
        equipamentos: [{ equipamento: eq('5', 'Internet Bonfim', 'Links'), quedas: 47, minutos_fora: 1886 }],
      })
    })
  )
})

function abrir(caminho = '/monitoramento?aba=graficos') {
  renderWithClient(
    <ThemeProvider>
      <MemoryRouter initialEntries={[caminho]}>
        <AbaGraficos />
      </MemoryRouter>
    </ThemeProvider>
  )
}

it('mostra os servidores, os links com a falta de resposta e quem mais caiu', async () => {
  abrir()
  expect(await screen.findByRole('img', { name: 'SRV-ERP: Processador 30%, Memória 52,5%' })).toBeInTheDocument()
  expect(screen.getByText('Sem leitura neste período: SRV-PARADO.')).toBeInTheDocument()
  const links = within(screen.getByRole('region', { name: 'Links de internet' }))
  expect(await links.findByRole('img', { name: 'Internet Bonfim: Latência 4 ms, 1 trecho(s) com falta de resposta' })).toBeInTheDocument()
  expect(links.getByRole('listitem')).toHaveTextContent('66,67% no ar')
  expect(links.getByRole('listitem')).toHaveTextContent('15 min sem resposta')
  expect(links.getByRole('button', { name: 'Histórico de Internet Bonfim' })).toBeInTheDocument()
  // Os links vêm antes dos servidores.
  expect(screen.getAllByRole('region').map((r) => r.getAttribute('aria-label')).slice(0, 2)).toEqual(['Links de internet', 'Servidores e máquinas virtuais'])
  const lista = within(await screen.findByRole('list', { name: 'Quem mais caiu' }))
  expect(lista.getByRole('listitem')).toHaveTextContent('Internet Bonfim47 quedas, 31,4 h fora')
})

it('o período vale para todos os quadros e o tráfego troca só os servidores', async () => {
  const user = userEvent.setup()
  abrir()
  await screen.findByRole('img', { name: /SRV-ERP/ })
  await user.click(screen.getByRole('button', { name: 'Tráfego de rede' }))
  expect(screen.getByRole('img', { name: 'SRV-ERP: Recebido 3 Mb/s, Enviado 0,5 Mb/s' })).toBeInTheDocument()
  await user.click(screen.getByRole('button', { name: '30 dias' }))
  await waitFor(() => expect(pedidos).toEqual(expect.arrayContaining(['servidores 30d', 'links 30d', 'quedas 30'])))
  expect(screen.getByRole('button', { name: '30 dias' })).toHaveAttribute('aria-pressed', 'true')
})
