import { beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { http, HttpResponse } from 'msw'
import { MemoryRouter } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import App from '@/App'
// A tela é baixada na hora: aqui ela já vem pronta, para o primeiro teste não esperar.
import '@/pages/SitesPage'
import { ThemeProvider } from '@/lib/theme'
import type { Site } from '@/api/sites'

let role = 'Gestor'
vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({
    user: { id: 1, username: 'teste', role },
    isLoading: false,
    login: vi.fn(),
    logout: vi.fn(),
    hasRole: (...roles: string[]) => roles.includes(role),
  }),
}))

const ponto = (hora: string, visitas: number, falhas: number, tempo_ms: number | null = 100) => ({
  inicio: `2026-12-24T${hora}:00-03:00`, visitas, falhas, tempo_ms,
})
const site = (parcial: Partial<Site>): Site => ({
  id: 1, nome: 'Portal', url: 'https://portal.teste/', ativo: true, situacao: 'no_ar', verificado_em: '2026-12-24T10:00:00-03:00',
  http_status: 200, tempo_ms: 180, erro: null, aviso: null, disponibilidade_pct: 99.5, certificado_ate: null, dominio_ate: null,
  serie: [ponto('09:00', 30, 0), ponto('09:30', 30, 0)], ...parcial,
})

const link = (id: string, nome: string, ip: string, parcial = {}) => ({
  equipamento: { id, nome, tipo: 'Links', local: null, ip, situacao: 'no_ar', latencia_ms: 3, problemas: 0 },
  disponibilidade_pct: 100, desde: null, operadora: null, contato: null, endereco: null,
  serie: [{ ...ponto('09:30', 15, 0), pico_ms: 12 }], ...parcial,
})
const queda = (parcial: object) => ({ inicio: '2026-12-22T14:33:00-03:00', fim: '2026-12-22T14:39:00-03:00', minutos: 6, motivo: null, ...parcial })

let sites: Site[]
let respostaLinks: () => Response
let historicos: string[]
let foraDaLista: { id: string; nome: string }[]
let enviados: { metodo: string; corpo: unknown }[]

function montar(rota = '/sites') {
  return renderWithClient(
    <ThemeProvider>
      <MemoryRouter initialEntries={[rota]}>
        <App />
      </MemoryRouter>
    </ThemeProvider>
  )
}

beforeAll(() => {
  // O ResponsiveContainer do recharts exige ResizeObserver, que o jsdom não traz.
  vi.stubGlobal('ResizeObserver', class { observe() {} unobserve() {} disconnect() {} })
})

beforeEach(() => {
  role = 'Gestor'
  enviados = []
  historicos = []
  foraDaLista = []
  respostaLinks = () => HttpResponse.json([link('5', 'Internet - BONFIM - 1.2.3.4', '1.2.3.4'), link('6', 'Internet JUAZEIRO - Google', '8.8.8.8')])
  sites = [
    site({}),
    site({
      id: 2, nome: 'Vendas', url: 'https://vendas.teste', situacao: 'fora', erro: 'Conexão recusada', tempo_ms: null,
      disponibilidade_pct: 50, serie: [ponto('09:00', 30, 0), ponto('09:30', 30, 30, null)],
    }),
  ]
  server.use(
    http.get('/api/sites', () => HttpResponse.json(sites)),
    http.get('/api/zabbix/links', () => respostaLinks()),
    http.get('/api/zabbix/links/fora-da-lista', () => HttpResponse.json(foraDaLista)),
    http.put('/api/zabbix/links/:id/fora-da-lista', () => {
      foraDaLista = [{ id: '6', nome: 'Internet JUAZEIRO - Google' }]
      respostaLinks = () => HttpResponse.json([link('5', 'Internet - BONFIM - 1.2.3.4', '1.2.3.4')])
      return new HttpResponse(null, { status: 204 })
    }),
    http.delete('/api/zabbix/links/:id/fora-da-lista', () => {
      foraDaLista = []
      return new HttpResponse(null, { status: 204 })
    }),
    http.get('/api/sites/quedas', () =>
      HttpResponse.json([queda({ id: '2', nome: 'Vendas', inicio: new Date(Date.now() - 5 * 60_000).toISOString(), fim: null, minutos: 5, motivo: 'Conexão recusada' })])
    ),
    http.get('/api/zabbix/links/quedas', () =>
      HttpResponse.json([queda({ id: '5', nome: 'Internet - BONFIM - 1.2.3.4' }), queda({ id: '5', nome: 'Internet - BONFIM - 1.2.3.4', inicio: '2026-12-21T10:00:00-03:00', minutos: 60 })])
    ),
    http.get('/api/sites/:id/historico', ({ request, params }) => {
      const periodo = new URL(request.url).searchParams.get('periodo')
      historicos.push(`${params.id} ${periodo}`)
      return HttpResponse.json({
        passo_minutos: 15, disponibilidade_pct: 98.5, media_ms: 210, menor_ms: 90, maior_ms: 1900, leituras_desde: null,
        serie: [{ ...ponto('09:00', 15, 0), pico_ms: 300 }],
        quedas: [queda({ motivo: 'O site respondeu com o erro 502' })],
      })
    }),
    http.post('/api/sites', async ({ request }) => {
      enviados.push({ metodo: 'POST', corpo: await request.json() })
      return HttpResponse.json({ id: 3 }, { status: 201 })
    }),
    http.delete('/api/sites/:id', ({ params }) => {
      sites = sites.filter((s) => s.id !== Number(params.id))
      return new HttpResponse(null, { status: 204 })
    })
  )
})

// A tela é baixada sob demanda: com a máquina ocupada, a primeira abertura passa de 1 segundo.
const quadro = async (nome: string) => within(await screen.findByRole('region', { name: nome }, { timeout: 15_000 }))

describe('Sites e links (/sites)', () => {
  it('um cartão por site, com o que está fora do ar na frente e o motivo', async () => {
    montar()
    const [vendas, portal] = await (await quadro('Sites')).findAllByRole('listitem')
    expect(vendas).toHaveTextContent('Vendas')
    expect(vendas).toHaveTextContent('Conexão recusada')
    expect(within(vendas).getByRole('img', { name: 'Últimas 24 horas de Vendas: falha em 1 de 2 períodos' })).toBeInTheDocument()
    expect(portal).toHaveTextContent('99,5% em 24 h')
    expect(portal).toHaveTextContent('180 ms')
    expect(within(portal).getByRole('link', { name: 'Abrir Portal' })).toHaveAttribute('href', 'https://portal.teste/')
    expect(await (await quadro('Links de internet')).findAllByRole('listitem')).toHaveLength(2)
  })

  it('o histórico do site diz quando caiu, por quanto tempo e por quê', async () => {
    montar()
    await userEvent.click(await screen.findByRole('button', { name: 'Histórico de Portal' }))
    const janela = within(await screen.findByRole('dialog', { name: 'Portal' }))
    expect((await janela.findByText('Disponibilidade')).parentElement).toHaveTextContent('98,5%')
    expect(janela.getByText('Resposta média').parentElement).toHaveTextContent('210 ms')
    const quedas = within(janela.getByRole('region', { name: 'Quedas no período' }))
    expect(quedas.getByRole('listitem')).toHaveTextContent('22/12 às 14:33')
    expect(quedas.getByRole('listitem')).toHaveTextContent('6 min')
    expect(quedas.getByRole('listitem')).toHaveTextContent('O site respondeu com o erro 502')
    await userEvent.click(janela.getByRole('button', { name: '30 dias' }))
    await waitFor(() => expect(historicos).toEqual(['1 24h', '1 30d']))
  })

  it('as quedas da semana juntam sites e links, uma linha para cada, a mais recente na frente', async () => {
    montar()
    const [vendas, bonfim, ...resto] = await (await quadro('Quedas')).findAllByRole('listitem')
    expect(resto).toEqual([])
    expect(vendas).toHaveTextContent('Vendas')
    expect(vendas).toHaveTextContent('Fora do ar há 5 min')
    expect(vendas).toHaveTextContent('Conexão recusada')
    expect(bonfim).toHaveTextContent('BONFIM')
    expect(bonfim).toHaveTextContent('2 quedas')
    expect(bonfim).toHaveTextContent('Última em 22/12 às 14:33, por 6 min')
  })

  it('filtra pela situação e pela busca, nos sites e nos links', async () => {
    montar()
    await (await quadro('Links de internet')).findAllByRole('listitem')
    await userEvent.click(screen.getByRole('button', { name: 'Fora do ar 1' }))
    expect((await quadro('Sites')).getAllByRole('listitem')).toHaveLength(1)
    expect((await quadro('Links de internet')).getByText('Nenhum link com este filtro.')).toBeInTheDocument()
    await userEvent.click(screen.getByRole('button', { name: 'Todos 4' }))
    await userEvent.type(screen.getByRole('searchbox', { name: 'Procurar site ou link' }), 'juazeiro')
    expect((await quadro('Sites')).getByText('Nenhum site com este filtro.')).toBeInTheDocument()
    expect((await quadro('Links de internet')).getByRole('listitem')).toHaveTextContent('Google')
  })

  it('site que a rede barrou não aparece como fora do ar', async () => {
    sites = [site({ situacao: 'sem_dados', aviso: 'O proxy da rede pediu usuário e senha para abrir este endereço', tempo_ms: null, disponibilidade_pct: null, serie: [] })]
    montar()
    const cartao = await (await quadro('Sites')).findByRole('listitem')
    expect(cartao).toHaveTextContent('Bloqueado na rede')
    expect(cartao).toHaveTextContent('O proxy da rede pediu usuário e senha para abrir este endereço. Não é falha do site.')
  })

  it('tira um link da lista e traz de volta', async () => {
    montar()
    await userEvent.click(await screen.findByRole('button', { name: 'Editar dados de Internet JUAZEIRO - Google' }))
    await userEvent.click(within(await screen.findByRole('dialog')).getByRole('button', { name: 'Tirar da lista' }))
    const fora = within(await screen.findByRole('region', { name: 'Fora da lista' }))
    await waitFor(() => expect(screen.queryByRole('button', { name: 'Histórico de Internet JUAZEIRO - Google' })).not.toBeInTheDocument())
    await userEvent.click(fora.getByRole('button', { name: 'Trazer de volta Internet JUAZEIRO - Google' }))
    await waitFor(() => expect(screen.queryByRole('region', { name: 'Fora da lista' })).not.toBeInTheDocument())
  })

  it('sem o Zabbix, os sites continuam na tela', async () => {
    respostaLinks = () => HttpResponse.json({ detail: 'Não foi possível falar com o Zabbix.' }, { status: 503 })
    montar()
    expect(await (await quadro('Links de internet')).findByText('Não foi possível falar com o Zabbix.')).toBeInTheDocument()
    expect(await (await quadro('Sites')).findAllByRole('listitem')).toHaveLength(2)
  })

  it('sem nenhum site, convida a adicionar', async () => {
    sites = []
    montar()
    expect(await screen.findByText('Nenhum site acompanhado ainda')).toBeInTheDocument()
    await userEvent.click(screen.getAllByRole('button', { name: 'Adicionar site' })[0])
    await userEvent.type(screen.getByLabelText('Nome'), 'Banco')
    await userEvent.type(screen.getByLabelText('Endereço'), 'banco.teste')
    await userEvent.click(screen.getByRole('button', { name: 'Salvar' }))
    await waitFor(() => expect(enviados).toEqual([{ metodo: 'POST', corpo: { nome: 'Banco', url: 'banco.teste', ativo: true } }]))
  })

  it('"Adicionar site" do botão Novo abre o formulário direto', async () => {
    montar('/sites?novo=1')
    expect(await screen.findByRole('dialog', { name: 'Adicionar site' })).toBeInTheDocument()
  })

  it('remover pede confirmação', async () => {
    montar()
    await userEvent.click(await screen.findByRole('button', { name: 'Remover Vendas' }))
    await userEvent.click(within(await screen.findByRole('alertdialog')).getByRole('button', { name: 'Remover' }))
    await waitFor(() => expect(screen.queryByRole('button', { name: 'Histórico de Vendas' })).not.toBeInTheDocument())
  })

  it('o Técnico adiciona e edita, mas não remove; o Jovem Aprendiz não abre', async () => {
    role = 'Técnico'
    const { unmount } = montar()
    expect(await screen.findByRole('button', { name: 'Editar Vendas' })).toBeInTheDocument()
    expect(screen.getByRole('button', { name: 'Adicionar site' })).toBeInTheDocument()
    expect(screen.queryByRole('button', { name: 'Remover Vendas' })).not.toBeInTheDocument()
    unmount()
    role = 'Jovem Aprendiz'
    montar()
    expect(await screen.findByText(/acesso restrito/i)).toBeInTheDocument()
  })

  it('endereço que não existe avisa, em vez de voltar calado para o Painel', async () => {
    montar('/nao-existe')
    expect(await screen.findByText('Página não encontrada')).toBeInTheDocument()
  })
})
