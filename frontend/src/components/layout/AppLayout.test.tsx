import { describe, it, expect, vi, afterEach } from 'vitest'
import { fireEvent, screen, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { http, HttpResponse } from 'msw'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import { MemoryRouter, Route, Routes } from 'react-router-dom'
import { ThemeProvider } from '@/lib/theme'
import AppLayout from './AppLayout'

let liberarLogout!: () => void
const pendente = new Promise<void>((r) => {
  liberarLogout = r
})
const logout = vi.fn(() => pendente)

vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({
    user: { id: 1, username: 'gestor.teste', role: 'Gestor' },
    isLoading: false,
    login: vi.fn(),
    logout,
    hasRole: (...roles: string[]) => roles.includes('Gestor'),
  }),
}))

function TelaQuebrada(): JSX.Element {
  throw new Error('quebrou')
}

function renderLayout(caminho = '/stock') {
  return renderWithClient(
    <ThemeProvider>
      <MemoryRouter initialEntries={[caminho]}>
        <Routes>
          <Route element={<AppLayout />}>
            <Route path="/stock" element={<p>conteúdo</p>} />
            <Route path="/" element={<p>painel</p>} />
            <Route path="/peripherals" element={<p>periféricos</p>} />
            <Route path="/quebrada" element={<TelaQuebrada />} />
            <Route path="/register" element={<p>cadastro</p>} />
            <Route path="/register/coletor" element={<p>coletor</p>} />
          </Route>
          <Route path="/login" element={<p>login</p>} />
        </Routes>
      </MemoryRouter>
    </ThemeProvider>
  )
}

describe('AppLayout', () => {
  afterEach(() => {
    liberarLogout()
  })

  it('o sininho conta os alertas de agora e leva até eles', async () => {
    server.use(
      http.get('/api/alertas', () =>
        HttpResponse.json({ alertas: [{ id: 1, gravidade: 'critico' }, { id: 2, gravidade: 'atencao' }], conferido_em: null })
      )
    )
    renderLayout()
    expect(await screen.findByRole('link', { name: '2 alertas agora' })).toHaveAttribute('href', '/monitoramento?aba=alertas')
  })

  it.each(['/stock', '/register', '/register/coletor'])('em %s o menu mostra "Estoque e em uso" como a tela atual', (caminho) => {
    renderLayout(caminho)
    const menu = within(screen.getByRole('navigation', { name: 'Principal' }))
    expect(menu.getByRole('link', { name: 'Estoque e em uso' })).toHaveAttribute('aria-current', 'page')
    expect(menu.getByRole('link', { name: 'Periféricos' })).not.toHaveAttribute('aria-current')
  })

  it('abre uma área do menu por vez', async () => {
    renderLayout()
    await userEvent.click(screen.getByRole('button', { name: 'Movimentações' }))
    expect(screen.getByRole('link', { name: 'Manutenções' })).toBeInTheDocument()
    expect(screen.queryByRole('link', { name: 'Periféricos' })).not.toBeInTheDocument()
  })

  it('a tela nova abre do começo, não na altura em que a anterior estava', async () => {
    renderLayout()
    const rolar = vi.fn()
    screen.getByRole('main').scrollTo = rolar
    await userEvent.click(screen.getByRole('link', { name: 'Periféricos' }))
    expect(rolar).toHaveBeenCalledWith(0, 0)
  })

  it('erro numa tela mostra um aviso e mantém o menu', async () => {
    const silencio = vi.spyOn(console, 'error').mockImplementation(() => {})
    renderLayout('/quebrada')
    expect(screen.getByRole('alert')).toHaveTextContent('Esta tela parou de funcionar')
    await userEvent.click(screen.getByRole('link', { name: /Gestão de TI/ }))
    expect(screen.queryByRole('alert')).not.toBeInTheDocument()
    silencio.mockRestore()
  })

  it('gaveta abre como diálogo e fecha pelo botão', () => {
    renderLayout()
    fireEvent.click(screen.getByRole('button', { name: 'Abrir menu de navegação' }))
    expect(screen.getByRole('dialog', { name: 'Menu de navegação' })).toBeInTheDocument()
    fireEvent.click(screen.getByRole('button', { name: 'Fechar menu' }))
    expect(screen.queryByRole('dialog', { name: 'Menu de navegação' })).not.toBeInTheDocument()
  })

  it('gaveta: o foco vai para "Fechar menu" ao abrir e volta ao botão do menu ao fechar (Escape e botão)', async () => {
    renderLayout()
    const user = userEvent.setup()
    const abrir = screen.getByRole('button', { name: 'Abrir menu de navegação' })
    await user.click(abrir)
    expect(screen.getByRole('button', { name: 'Fechar menu' })).toHaveFocus()
    await user.keyboard('{Escape}')
    expect(screen.queryByRole('dialog', { name: 'Menu de navegação' })).not.toBeInTheDocument()
    expect(abrir).toHaveFocus()

    await user.click(abrir)
    await user.click(screen.getByRole('button', { name: 'Fechar menu' }))
    expect(abrir).toHaveFocus()
  })

  it('botão de busca abre a paleta de comandos', () => {
    renderLayout()
    fireEvent.click(screen.getByRole('button', { name: 'Buscar tela (Ctrl+K)' }))
    expect(screen.getByRole('dialog', { name: 'Paleta de comandos' })).toBeInTheDocument()
  })

  it('sair com duplo clique chama logout uma vez', () => {
    renderLayout()
    const sair = screen.getByRole('button', { name: 'Sair do sistema' })
    fireEvent.click(sair)
    fireEvent.click(sair)
    expect(logout).toHaveBeenCalledTimes(1)
    expect(sair).toHaveAttribute('aria-busy', 'true')
  })
})
