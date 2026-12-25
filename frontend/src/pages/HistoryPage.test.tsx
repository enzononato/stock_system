import { beforeEach, describe, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { screen, waitFor } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import HistoryPage from '@/pages/HistoryPage'

// HistoryPage só mostra a coluna/botão de estorno para quem tem o papel
// 'Gestor' (ver hasRole('Gestor') em HistoryPage.tsx). Mocka-se o contexto de
// autenticação em vez de logar de verdade, porque o que este teste caracteriza
// é o fluxo de confirmação de senha do estorno, não o login em si (já coberto
// em LoginPage.test.tsx e client.test.ts).
vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({
    user: { id: 1, username: 'gestor.teste', role: 'Gestor' },
    isLoading: false,
    login: vi.fn(),
    logout: vi.fn(),
    hasRole: (...roles: string[]) => roles.includes('Gestor'),
  }),
}))

const entradaCadastro = {
  id: 10,
  item_id: 5,
  operador: 'gestor.teste',
  operation: 'Cadastro',
  data_operacao: '2026-01-10T09:00:00',
}

function mockHistoryList() {
  server.use(
    http.get('/api/history', () =>
      HttpResponse.json({ items: [entradaCadastro], total: 1 })
    )
  )
}

describe('HistoryPage — estorno', () => {
  it('o botão de estornar abre o painel de confirmação pedindo senha, sem chamar a API antes de confirmar', async () => {
    mockHistoryList()
    let chamadasReverse = 0
    server.use(
      http.post('/api/history/10/reverse', () => {
        chamadasReverse += 1
        return HttpResponse.json({ detail: 'ok' })
      })
    )

    const user = userEvent.setup()
    renderWithClient(<HistoryPage />)

    const botaoEstornar = await screen.findByRole('button', { name: /Estornar/i })
    await user.click(botaoEstornar)

    // O restyle passou o dígito para <span className="num">, então o texto some do textContent direto do nó — usa matcher de função comparando o textContent completo do <h3>.
    expect(
      screen.getByText((_, el) => el instanceof HTMLHeadingElement && el.textContent === 'Confirmar Estorno — Operação #10')
    ).toBeInTheDocument()
    // BUG DE ACESSIBILIDADE (encontrado, não corrigido — fora da posse deste módulo):
    // o <Label>Confirme sua senha</Label> em HistoryPage.tsx não tem `htmlFor`/`id`
    // associando-o ao <Input>, então getByLabelText não encontra a associação
    // programática. Consultamos pelo placeholder como contorno neste teste.
    expect(screen.getByPlaceholderText('Sua senha de acesso')).toBeInTheDocument()
    expect(chamadasReverse).toBe(0)

    // O botão "Confirmar" começa desabilitado sem senha digitada.
    expect(screen.getByRole('button', { name: 'Confirmar' })).toBeDisabled()
  })

  it('só chama a API de estorno depois de confirmar com senha preenchida', async () => {
    mockHistoryList()
    let chamadasReverse = 0
    let senhaRecebida: string | null = null
    server.use(
      http.post('/api/history/10/reverse', async ({ request }) => {
        chamadasReverse += 1
        const body = (await request.json()) as { password: string }
        senhaRecebida = body.password
        return HttpResponse.json({ detail: 'Operação estornada com sucesso.' })
      })
    )

    const user = userEvent.setup()
    renderWithClient(<HistoryPage />)

    await user.click(await screen.findByRole('button', { name: /Estornar/i }))
    await user.type(screen.getByPlaceholderText('Sua senha de acesso'), 'SenhaForte#123')
    await user.click(screen.getByRole('button', { name: 'Confirmar' }))

    await waitFor(() => expect(chamadasReverse).toBe(1))
    expect(senhaRecebida).toBe('SenhaForte#123')

    // Painel fecha depois do sucesso.
    // O restyle passou o dígito para <span className="num">, então o texto some do textContent direto do nó — usa matcher de função comparando o textContent completo do <h3>.
    await waitFor(() =>
      expect(
        screen.queryByText((_, el) => el instanceof HTMLHeadingElement && el.textContent === 'Confirmar Estorno — Operação #10')
      ).not.toBeInTheDocument()
    )
  })

  it('senha errada (403) mantém o painel aberto mostrando a mensagem de erro', async () => {
    mockHistoryList()
    server.use(
      http.post('/api/history/10/reverse', () =>
        HttpResponse.json({ detail: 'Senha incorreta.' }, { status: 403 })
      )
    )

    const user = userEvent.setup()
    renderWithClient(<HistoryPage />)

    await user.click(await screen.findByRole('button', { name: /Estornar/i }))
    await user.type(screen.getByPlaceholderText('Sua senha de acesso'), 'senha-errada')
    await user.click(screen.getByRole('button', { name: 'Confirmar' }))

    expect(await screen.findByText('Senha incorreta. Ação não autorizada.')).toBeInTheDocument()
    // O painel continua aberto para o usuário tentar de novo.
    // O restyle passou o dígito para <span className="num">, então o texto some do textContent direto do nó — usa matcher de função comparando o textContent completo do <h3>.
    expect(
      screen.getByText((_, el) => el instanceof HTMLHeadingElement && el.textContent === 'Confirmar Estorno — Operação #10')
    ).toBeInTheDocument()
    expect(screen.getByPlaceholderText('Sua senha de acesso')).toBeInTheDocument()
  })

  it('cancelar fecha o painel sem chamar a API', async () => {
    mockHistoryList()
    let chamadasReverse = 0
    server.use(
      http.post('/api/history/10/reverse', () => {
        chamadasReverse += 1
        return HttpResponse.json({ detail: 'ok' })
      })
    )

    const user = userEvent.setup()
    renderWithClient(<HistoryPage />)

    await user.click(await screen.findByRole('button', { name: /Estornar/i }))
    await user.click(screen.getByRole('button', { name: 'Cancelar' }))

    // O restyle passou o dígito para <span className="num">, então o texto some do textContent direto do nó — usa matcher de função comparando o textContent completo do <h3>.
    expect(
      screen.queryByText((_, el) => el instanceof HTMLHeadingElement && el.textContent === 'Confirmar Estorno — Operação #10')
    ).not.toBeInTheDocument()
    expect(chamadasReverse).toBe(0)
  })
})

describe('HistoryPage — listagem', () => {
  beforeEach(() => localStorage.clear())

  it('pede 25 por página e mostra a paginação padrão', async () => {
    const pedidos: URLSearchParams[] = []
    server.use(
      http.get('/api/history', ({ request }) => {
        pedidos.push(new URL(request.url).searchParams)
        return HttpResponse.json({ items: [entradaCadastro], total: 1 })
      })
    )
    renderWithClient(<HistoryPage />)
    expect(await screen.findByText('Mostrando 1–1 de 1')).toBeInTheDocument()
    expect(pedidos[0].get('limit')).toBe('25')
    expect(pedidos[0].get('offset')).toBe('0')
  })

  it('revenda em CAIXA ALTA nos detalhes', async () => {
    server.use(
      http.get('/api/history', () =>
        HttpResponse.json({ items: [{ ...entradaCadastro, revenda: 'Revalle Juazeiro' }], total: 1 })
      )
    )
    const user = userEvent.setup()
    renderWithClient(<HistoryPage />)
    await user.click(await screen.findByRole('button', { name: 'Expandir detalhes' }))
    expect(screen.getByText('REVALLE JUAZEIRO')).toBeInTheDocument()
  })

  it('confirmar estorno com duplo clique envia uma requisição só', async () => {
    mockHistoryList()
    let liberar!: () => void
    const pendente = new Promise<void>((r) => {
      liberar = r
    })
    let chamadasReverse = 0
    server.use(
      http.post('/api/history/10/reverse', async () => {
        chamadasReverse += 1
        await pendente
        return HttpResponse.json({ detail: 'ok' })
      })
    )
    const user = userEvent.setup()
    renderWithClient(<HistoryPage />)
    await user.click(await screen.findByRole('button', { name: /Estornar/i }))
    await user.type(screen.getByPlaceholderText('Sua senha de acesso'), 'SenhaForte#123')
    const confirmar = screen.getByRole('button', { name: 'Confirmar' })
    await user.click(confirmar)
    await user.click(confirmar)
    await waitFor(() => expect(chamadasReverse).toBe(1))
    expect(confirmar).toHaveAttribute('aria-busy', 'true')
    liberar()
  })

  it('limpar a busca não ressuscita a página antiga (pedido com offset 0 e sem termo)', async () => {
    const pedidos: URLSearchParams[] = []
    server.use(
      http.get('/api/history', ({ request }) => {
        pedidos.push(new URL(request.url).searchParams)
        return HttpResponse.json({ items: [entradaCadastro], total: 60 })
      })
    )
    const user = userEvent.setup()
    renderWithClient(<HistoryPage />)
    await screen.findByText('Mostrando 1–25 de 60')
    await user.click(screen.getByRole('button', { name: 'Próxima' }))
    await waitFor(() => expect(pedidos.some((p) => p.get('offset') === '25')).toBe(true))
    const campo = screen.getByLabelText('Busca geral')
    await user.type(campo, 'ana')
    await waitFor(() => expect(pedidos.some((p) => p.get('search') === 'ana')).toBe(true))
    const antes = pedidos.length
    await user.clear(campo)
    await waitFor(() => expect(pedidos.slice(antes).some((p) => p.get('search') === null)).toBe(true))
    expect(pedidos.slice(antes).every((p) => p.get('offset') === '0')).toBe(true)
  })

  it('busca com atraso volta à página 1 sem pedir (novo termo, página antiga)', async () => {
    const pedidos: URLSearchParams[] = []
    server.use(
      http.get('/api/history', ({ request }) => {
        const params = new URL(request.url).searchParams
        pedidos.push(params)
        return HttpResponse.json({ items: [entradaCadastro], total: 60 })
      })
    )
    const user = userEvent.setup()
    renderWithClient(<HistoryPage />)
    await screen.findByText('Mostrando 1–25 de 60')
    await user.click(screen.getByRole('button', { name: 'Próxima' }))
    await waitFor(() => expect(pedidos.some((p) => p.get('offset') === '25')).toBe(true))
    await user.type(screen.getByLabelText('Busca geral'), 'ana')
    await waitFor(() => expect(pedidos.some((p) => p.get('search') === 'ana')).toBe(true))
    expect(pedidos.filter((p) => p.get('search') === 'ana').every((p) => p.get('offset') === '0')).toBe(true)
  })
})

describe('HistoryPage — exportação (F7)', () => {
  it('exporta Excel/PDF com a busca da tela e mantém o CSV', async () => {
    const buscas: (string | null)[] = []
    server.use(
      http.get('/api/history', ({ request }) => {
        buscas.push(new URL(request.url).searchParams.get('search'))
        return HttpResponse.json({ items: [entradaCadastro], total: 1 })
      })
    )
    const urls: URL[] = []
    URL.createObjectURL = vi.fn(() => 'blob:teste')
    URL.revokeObjectURL = vi.fn()
    vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {})
    server.use(
      http.get('/api/exportacoes/historico', ({ request }) => {
        urls.push(new URL(request.url))
        return new HttpResponse(new Blob(['x']))
      })
    )
    const user = userEvent.setup()
    renderWithClient(<HistoryPage />)
    await screen.findByRole('button', { name: /Estornar/i })
    expect(screen.getByRole('button', { name: /CSV desta página/ })).toBeInTheDocument()

    await user.type(screen.getByLabelText('Busca geral'), 'SN-1')
    await waitFor(() => expect(buscas).toContain('SN-1')) // a busca já passou pelo debounce
    await user.click(screen.getByRole('button', { name: 'Exportar em PDF' }))

    await waitFor(() => expect(urls).toHaveLength(1))
    expect(urls[0].search).toBe('?search=SN-1&formato=pdf')
  })
})

describe('HistoryPage — estorno só no lançamento mais novo do item', () => {
  it('esconde "Estornar" quando a página tem um lançamento mais novo que muda a situação do mesmo item', async () => {
    const base = { operador: 'gestor.teste', data_operacao: '2026-01-10T09:00:00' }
    server.use(
      http.get('/api/history', () =>
        HttpResponse.json({
          items: [
            { ...base, id: 25, item_id: 5, operation: 'Edição' },
            { ...base, id: 21, item_id: 5, operation: 'Confirmação Empréstimo' },
            { ...base, id: 20, item_id: 5, operation: 'Empréstimo' },
            { ...base, id: 12, item_id: 9, operation: 'Cadastro' },
          ],
          total: 4,
        })
      )
    )
    renderWithClient(<HistoryPage />)
    await screen.findByText(/Confirmação Empréstimo/)
    // Confirmação #21 (item 5) e Cadastro #12 (item 9): estornáveis; Empréstimo #20 foi
    // superado pela Confirmação #21 (a Edição #25 não muda a situação).
    expect(screen.getAllByRole('button', { name: /Estornar/i })).toHaveLength(2)
  })
})
