import { beforeAll, beforeEach, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { MemoryRouter } from 'react-router-dom'
import type { LinkInternet } from '@/api/zabbix'
import { ThemeProvider } from '@/lib/theme'
import { renderWithClient } from '@/test/render'
import { server } from '@/test/server'
import { LinksDoDia } from './CartoesLinks'

const ponto = (minuto: string, tempo_ms: number | null, falhas = 0) => ({
  inicio: `2026-12-27T10:${minuto}:00-03:00`, tempo_ms, pico_ms: tempo_ms && tempo_ms + 5, visitas: 15, falhas,
})
const link = (id: string, nome: string, ip: string, parcial: Partial<LinkInternet> = {}): LinkInternet => ({
  equipamento: { id, nome, tipo: 'Links', local: null, ip, situacao: 'no_ar', latencia_ms: 3, problemas: 0 },
  disponibilidade_pct: 100, desde: null, operadora: null, contato: null, endereco: null,
  serie: [ponto('00', 10), ponto('15', 20)], ...parcial,
})
const BONFIM = link('5', 'Internet - SENHOR-DO-BONFIM - 1.2.3.4', '1.2.3.4', {
  disponibilidade_pct: 53.19, desde: new Date(Date.now() - 34 * 60_000).toISOString(),
  operadora: 'NOC Sertão Fibra', contato: '(74) 3541-0000', serie: [ponto('00', null, 15), ponto('15', 2)],
})
const GOOGLE = link('6', 'Internet JUAZEIRO - Google', '8.8.8.8')
const SEM_PING = link('7', 'Saida de internet - JUAZEIRO', '127.0.0.1', { disponibilidade_pct: null, serie: [] })

let pedidos: string[]
let gravado: unknown

beforeAll(() => {
  // O ResponsiveContainer do recharts exige ResizeObserver, que o jsdom não traz.
  vi.stubGlobal('ResizeObserver', class { observe() {} unobserve() {} disconnect() {} })
})

beforeEach(() => {
  pedidos = []
  gravado = null
  server.use(
    http.get('/api/zabbix/links', () => HttpResponse.json([GOOGLE, SEM_PING, BONFIM])),
    http.get('/api/zabbix/links/:id/historico', ({ request, params }) => {
      const periodo = new URL(request.url).searchParams.get('periodo')
      pedidos.push(`${params.id} ${periodo}`)
      return HttpResponse.json({
        equipamento: BONFIM.equipamento, passo_minutos: 15, disponibilidade_pct: 53.19, perda_pct: 46.8,
        media_ms: 2.3, menor_ms: 1.9, maior_ms: 7.1, serie: BONFIM.serie,
        leituras_desde: periodo === '7d' ? '2026-12-22T23:43:00-03:00' : null,
        quedas: Array.from({ length: 7 }, (_, i) => ({
          inicio: `2026-12-27T0${i}:00:00-03:00`, fim: `2026-12-27T0${i}:20:00-03:00`, minutos: 20, motivo: null,
        })),
      })
    }),
    http.put('/api/zabbix/links/:id', async ({ request, params }) => {
      gravado = [params.id, await request.json()]
      return HttpResponse.json({})
    })
  )
})

async function abrir() {
  renderWithClient(
    <ThemeProvider>
      <MemoryRouter>
        <LinksDoDia />
      </MemoryRouter>
    </ThemeProvider>
  )
  return screen.findAllByRole('listitem')
}

it('um cartão por link, com o que mais caiu na frente', async () => {
  const [bonfim, google, ...resto] = await abrir()
  expect(resto).toEqual([])
  expect(bonfim).toHaveTextContent('SENHOR DO BONFIM')
  expect(bonfim).toHaveTextContent('No ar há 34 min')
  expect(bonfim).toHaveTextContent('53,19% em 24 h')
  expect(within(bonfim).getByRole('img', { name: /falha em 1 de 2 períodos/ })).toBeInTheDocument()
  expect(within(bonfim).getByRole('link', { name: /Sertão Fibra/ })).toHaveAttribute('href', 'tel:7435410000')
  expect(google).toHaveTextContent('Google, 8.8.8.8')
  expect(google).toHaveTextContent('No ar, sem queda registrada')
  expect(within(google).getByRole('link', { name: 'Abrir Internet JUAZEIRO - Google' })).toHaveAttribute('href', 'http://8.8.8.8')
  expect(screen.getByText('Sem leitura de ping: Saida de internet - JUAZEIRO.')).toBeInTheDocument()
  // Média dos links em cada instante e o mais lento deles.
  expect(screen.getByRole('img', { name: 'Todos os links: Média 11 ms, Pico 25 ms' })).toBeInTheDocument()
})

it('o histórico abre em 24 horas, com os números do período, e troca de período', async () => {
  const user = userEvent.setup()
  const [bonfim] = await abrir()
  await user.click(within(bonfim).getByRole('button', { name: 'Histórico de Internet - SENHOR-DO-BONFIM - 1.2.3.4' }))
  const janela = within(await screen.findByRole('dialog', { name: 'SENHOR DO BONFIM' }))
  const valor = async (rotulo: string) => (await janela.findByText(rotulo)).parentElement
  expect(await valor('Disponibilidade')).toHaveTextContent('53,19%')
  expect(await valor('Latência média')).toHaveTextContent('2,3 ms')
  expect(await valor('Menor')).toHaveTextContent('1,9 ms')
  expect(await valor('Maior')).toHaveTextContent('7,1 ms')
  expect(await valor('Perda de testes')).toHaveTextContent('46,8%')
  expect(janela.getByRole('img', { name: /Média 2 ms, Pico 7 ms/ })).toBeInTheDocument()
  expect(janela.queryByText(/leituras deste link começaram/)).not.toBeInTheDocument()
  // As primeiras quedas; as outras, só se pedir.
  const quedas = within(janela.getByRole('region', { name: 'Quedas no período' }))
  expect(quedas.getAllByRole('listitem')).toHaveLength(5)
  await user.click(quedas.getByRole('button', { name: 'Ver as 7 quedas' }))
  expect(quedas.getAllByRole('listitem')).toHaveLength(7)
  await user.click(janela.getByRole('button', { name: '7 dias' }))
  expect(await janela.findByText(/leituras deste link começaram em 22\/12 às 23:43/)).toBeInTheDocument()
  expect(pedidos).toEqual(['5 24h', '5 7d'])
})

it('guarda a operadora do link', async () => {
  const user = userEvent.setup()
  const [, google] = await abrir()
  await user.click(within(google).getByRole('button', { name: 'Editar dados de Internet JUAZEIRO - Google' }))
  const janela = within(await screen.findByRole('dialog'))
  await user.type(janela.getByLabelText('Operadora'), 'Vivo')
  await user.type(janela.getByLabelText('Contato da operadora'), 'https://wa.me/55')
  await user.click(janela.getByRole('button', { name: 'Salvar' }))
  await waitFor(() => expect(gravado).toEqual(['6', { operadora: 'Vivo', contato: 'https://wa.me/55', endereco: '' }]))
  await waitFor(() => expect(screen.queryByRole('dialog')).not.toBeInTheDocument())
})
