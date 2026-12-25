import { beforeEach, describe, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { MemoryRouter } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import { ToastContainer } from '@/components/ui/toast'
import { getVisibleNavItems } from '@/components/layout/navigation'
import SistemasPage from './SistemasPage'

vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({
    user: { id: 1, username: 'gestor', role: 'Gestor' },
    isLoading: false,
    login: vi.fn(),
    logout: vi.fn(),
    hasRole: (...roles: string[]) => roles.includes('Gestor'),
  }),
}))

const sistemas = [
  { id: 1, nome: 'AD', descricao: 'Active Directory', tipo: 'servico', endereco: null, suporte: null, ativo: true, pessoas: 12, funcoes: 1 },
  { id: 2, nome: 'Promax', descricao: null, tipo: 'programa', endereco: 'C:\\Promax\\promax.exe', suporte: 'Fornecedor, ramal 10', ativo: false, pessoas: 0, funcoes: 0 },
]
const rh = { id: 5, nome: 'Portal RH', descricao: null, tipo: 'site', endereco: 'https://rh.teste/entrar', suporte: null, ativo: true, pessoas: 3, funcoes: 2 }
const semLocal = { tipo: null, endereco: null, suporte: null }

function renderPagina() {
  return renderWithClient(
    <MemoryRouter>
      <SistemasPage />
      <ToastContainer />
    </MemoryRouter>
  )
}

beforeEach(() => {
  server.use(
    http.get('/api/acessos/sistemas', () => HttpResponse.json(sistemas)),
    http.get('/api/sites', () => HttpResponse.json([]))
  )
})

describe('SistemasPage', () => {
  it('lista os sistemas com a situação de cada um (inclusive desativados)', async () => {
    let query = ''
    server.use(
      http.get('/api/acessos/sistemas', ({ request }) => {
        query = new URL(request.url).search
        return HttpResponse.json(sistemas)
      })
    )
    renderPagina()
    const linhaAd = (await screen.findByText('AD')).closest('tr') as HTMLElement
    expect(within(linhaAd).getByText('Ativo')).toBeInTheDocument()
    const linhaPromax = screen.getByText('Promax').closest('tr') as HTMLElement
    expect(within(linhaPromax).getByText('Desativado')).toBeInTheDocument()
    expect(query).toBe('?include_inactive=true')
  })

  it('cadastra um sistema novo', async () => {
    let corpo: unknown = null
    server.use(
      http.post('/api/acessos/sistemas', async ({ request }) => {
        corpo = await request.json()
        return HttpResponse.json({ id: 3, nome: 'GLPI', descricao: null, ativo: true }, { status: 201 })
      })
    )
    const user = userEvent.setup()
    renderPagina()
    await screen.findByText('AD')
    await user.click(screen.getByRole('button', { name: 'Novo sistema' }))
    await user.type(screen.getByLabelText(/^Nome/), 'GLPI')
    await user.click(screen.getByRole('button', { name: 'Salvar' }))
    await waitFor(() => expect(corpo).toEqual({ nome: 'GLPI', descricao: null, ...semLocal }))
    expect(await screen.findByText('Sistema cadastrado.')).toBeInTheDocument()
  })

  it('mostra o erro da API quando o nome já existe', async () => {
    server.use(
      http.post('/api/acessos/sistemas', () =>
        HttpResponse.json({ detail: 'Já existe um sistema com esse nome.' }, { status: 409 })
      )
    )
    const user = userEvent.setup()
    renderPagina()
    await screen.findByText('AD')
    await user.click(screen.getByRole('button', { name: 'Novo sistema' }))
    await user.type(screen.getByLabelText(/^Nome/), 'ad')
    await user.click(screen.getByRole('button', { name: 'Salvar' }))
    expect(await screen.findByText('Já existe um sistema com esse nome.')).toBeInTheDocument()
  })

  it('cadastra com o link do site', async () => {
    let corpo: unknown = null
    server.use(
      http.post('/api/acessos/sistemas', async ({ request }) => {
        corpo = await request.json()
        return HttpResponse.json(rh, { status: 201 })
      })
    )
    const user = userEvent.setup()
    renderPagina()
    await user.click(await screen.findByRole('button', { name: 'Novo sistema' }))
    await user.type(screen.getByLabelText(/^Nome/), 'Portal RH')
    await user.click(screen.getByLabelText('Como se usa'))
    await user.click(await screen.findByRole('option', { name: /site/ }))
    await user.type(screen.getByLabelText('Link do site'), 'https://rh.teste')
    await user.type(screen.getByLabelText('Suporte'), 'RH')
    await user.click(screen.getByRole('button', { name: 'Salvar' }))
    await waitFor(() =>
      expect(corpo).toEqual({ nome: 'Portal RH', descricao: null, tipo: 'site', endereco: 'https://rh.teste', suporte: 'RH' })
    )
  })

  it('abre o site, copia o caminho do programa e mostra o uso', async () => {
    server.use(
      http.get('/api/acessos/sistemas', () => HttpResponse.json([...sistemas, rh])),
      http.get('/api/sites', () => HttpResponse.json([{ id: 1, nome: 'RH', url: 'https://RH.teste/', situacao: 'fora' }]))
    )
    const user = userEvent.setup()
    renderPagina()
    const link = await screen.findByRole('link', { name: 'Abrir Portal RH' })
    expect(link).toHaveAttribute('href', 'https://rh.teste/entrar')
    expect(link).toHaveAttribute('rel', 'noopener noreferrer')
    expect(await screen.findByText('Fora do ar')).toBeInTheDocument()
    const linha = link.closest('tr') as HTMLElement
    expect(within(linha).getByText('em 2 funções')).toBeInTheDocument()
    await user.click(screen.getByRole('button', { name: 'Copiar o caminho de Promax' }))
    expect(await screen.findByText('Caminho copiado.')).toBeInTheDocument()
    expect(await navigator.clipboard.readText()).toBe('C:\\Promax\\promax.exe')

    await user.type(screen.getByLabelText('Buscar sistema'), 'ramal')
    expect(screen.getByText('Promax')).toBeInTheDocument()
    expect(screen.queryByText('AD')).not.toBeInTheDocument()
  })

  it('passa a acompanhar um site que ainda não está em Sites', async () => {
    let corpo: unknown = null
    server.use(
      http.get('/api/acessos/sistemas', () => HttpResponse.json([rh])),
      http.post('/api/sites', async ({ request }) => {
        corpo = await request.json()
        return HttpResponse.json({}, { status: 201 })
      })
    )
    const user = userEvent.setup()
    renderPagina()
    await user.click(await screen.findByRole('button', { name: 'Acompanhar se está no ar' }))
    await waitFor(() => expect(corpo).toEqual({ nome: 'Portal RH', url: 'https://rh.teste/entrar', ativo: true }))
    expect(await screen.findByText('Site adicionado ao acompanhamento.')).toBeInTheDocument()
  })

  it('desativa um sistema ativo', async () => {
    let corpo: unknown = null
    server.use(
      http.put('/api/acessos/sistemas/1', async ({ request }) => {
        corpo = await request.json()
        return HttpResponse.json({ ...sistemas[0], ativo: false })
      })
    )
    const user = userEvent.setup()
    renderPagina()
    await screen.findByText('AD')
    await user.click(screen.getByRole('button', { name: 'Desativar AD' }))
    await waitFor(() => expect(corpo).toEqual({ ativo: false }))
    expect(await screen.findByText('Sistema desativado.')).toBeInTheDocument()
  })

  it('reativa um sistema desativado', async () => {
    let corpo: unknown = null
    server.use(
      http.put('/api/acessos/sistemas/2', async ({ request }) => {
        corpo = await request.json()
        return HttpResponse.json({ ...sistemas[1], ativo: true })
      })
    )
    const user = userEvent.setup()
    renderPagina()
    await screen.findByText('Promax')
    await user.click(screen.getByRole('button', { name: 'Reativar Promax' }))
    await waitFor(() => expect(corpo).toEqual({ ativo: true }))
    expect(await screen.findByText('Sistema reativado.')).toBeInTheDocument()
  })

  it('edita nome e descrição', async () => {
    let corpo: unknown = null
    server.use(
      http.put('/api/acessos/sistemas/1', async ({ request }) => {
        corpo = await request.json()
        return HttpResponse.json(sistemas[0])
      })
    )
    const user = userEvent.setup()
    renderPagina()
    await screen.findByText('AD')
    await user.click(screen.getByRole('button', { name: 'Editar AD' }))
    const nome = screen.getByLabelText(/^Nome/)
    await user.clear(nome)
    await user.type(nome, 'AD Corp')
    await user.click(screen.getByRole('button', { name: 'Salvar' }))
    await waitFor(() => expect(corpo).toEqual({ nome: 'AD Corp', descricao: 'Active Directory', ...semLocal, tipo: 'servico' }))
    expect(await screen.findByText('Sistema atualizado.')).toBeInTheDocument()
  })

  it('o menu mostra Sistemas só para o Gestor', () => {
    expect(getVisibleNavItems('Técnico').map((i) => i.to)).not.toContain('/acessos/sistemas')
    expect(getVisibleNavItems('Gestor').map((i) => i.to)).toContain('/acessos/sistemas')
  })
})
