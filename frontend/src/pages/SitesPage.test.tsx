import { beforeEach, describe, expect, it, vi } from 'vitest'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { http, HttpResponse } from 'msw'
import { MemoryRouter } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import App from '@/App'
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
  http_status: 200, tempo_ms: 180, erro: null, disponibilidade_pct: 99.5,
  serie: [ponto('09:00', 30, 0), ponto('09:30', 30, 0)], ...parcial,
})

let sites: Site[]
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

beforeEach(() => {
  role = 'Gestor'
  enviados = []
  sites = [
    site({}),
    site({
      id: 2, nome: 'Vendas', url: 'https://vendas.teste', situacao: 'fora', erro: 'Conexão recusada', tempo_ms: null,
      disponibilidade_pct: 50, serie: [ponto('09:00', 30, 0), ponto('09:30', 30, 30, null)],
    }),
  ]
  server.use(
    http.get('/api/sites', () => HttpResponse.json(sites)),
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

describe('Sites (/sites)', () => {
  it('mostra primeiro o site fora do ar, com o motivo e as últimas 24 horas', async () => {
    montar()
    const lista = within(await screen.findByRole('region', { name: 'Sites acompanhados' }))
    const linhas = lista.getAllByRole('listitem')
    expect(linhas[0]).toHaveTextContent('Vendas')
    expect(within(linhas[0]).getByText('Conexão recusada.')).toBeInTheDocument()
    expect(within(linhas[0]).getByRole('img', { name: 'Últimas 24 horas de Vendas: falha em 1 de 2 períodos' })).toBeInTheDocument()
    expect(within(linhas[1]).getByText('99,5%')).toBeInTheDocument()
    expect(within(linhas[1]).getByText('180 ms')).toBeInTheDocument()
    expect(within(linhas[1]).getByRole('link', { name: 'portal.teste' })).toHaveAttribute('href', 'https://portal.teste/')
  })

  it('sem nenhum site, convida o Gestor a adicionar', async () => {
    sites = []
    montar()
    expect(await screen.findByText('Nenhum site acompanhado ainda')).toBeInTheDocument()
    await userEvent.click(screen.getByRole('button', { name: 'Adicionar site' }))
    await userEvent.type(screen.getByLabelText('Nome'), 'Banco')
    await userEvent.type(screen.getByLabelText('Endereço'), 'banco.teste')
    await userEvent.click(screen.getByRole('button', { name: 'Salvar' }))
    await waitFor(() => expect(enviados).toEqual([{ metodo: 'POST', corpo: { nome: 'Banco', url: 'banco.teste', ativo: true } }]))
  })

  it('remover pede confirmação', async () => {
    montar()
    await userEvent.click(await screen.findByRole('button', { name: 'Remover Vendas' }))
    await userEvent.click(within(await screen.findByRole('alertdialog')).getByRole('button', { name: 'Remover' }))
    await waitFor(() => expect(screen.queryByText('Vendas')).not.toBeInTheDocument())
  })

  it('o Técnico adiciona e edita, mas não remove; o Jovem Aprendiz não abre', async () => {
    role = 'Técnico'
    const { unmount } = montar()
    expect(await screen.findByText('Vendas')).toBeInTheDocument()
    expect(screen.getByRole('button', { name: 'Adicionar site' })).toBeInTheDocument()
    expect(screen.getByRole('button', { name: 'Editar Vendas' })).toBeInTheDocument()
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
