import { beforeEach, describe, expect, it, vi } from 'vitest'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { http, HttpResponse } from 'msw'
import { MemoryRouter } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import App from '@/App'
import { ThemeProvider } from '@/lib/theme'
import type { Copia, Copias } from '@/api/copias'
import { tamanho } from './CopiasPage'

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

const copia = (parcial: Partial<Copia>): Copia => ({
  id: 1, status: 'ok', iniciada_em: '2027-01-01T02:30:00', terminada_em: '2027-01-01T02:30:20', disponivel: true,
  tamanho_bytes: 5 * 1024 * 1024, registros: 12345, anexos: 10, fora_do_servidor: null, erro: null, pedida_por: null, ...parcial,
})

let resposta: Copias

function montar() {
  return renderWithClient(
    <ThemeProvider>
      <MemoryRouter initialEntries={['/copias']}>
        <App />
      </MemoryRouter>
    </ThemeProvider>
  )
}

beforeEach(() => {
  role = 'Gestor'
  resposta = { horario: '02:30', manter: 7, lugar_externo: false, problema: null, copias: [copia({})] }
  server.use(http.get('/api/copias', () => HttpResponse.json(resposta)))
})

describe('CopiasPage', () => {
  it('diz que está em dia, avisa que só há cópia no servidor e lista as últimas', async () => {
    resposta.copias.push(copia({ id: 2, status: 'erro', disponivel: false, erro: 'Falta espaço no servidor.', pedida_por: 'Ana' }))
    montar()
    expect(await screen.findByText('Em dia. A próxima é feita às 02:30.')).toBeInTheDocument()
    expect(screen.getByRole('note')).toHaveTextContent('As cópias ficam só no servidor.')
    expect(screen.getByText(/12\.345 registros e 10 arquivos, 5 MB/)).toBeInTheDocument()
    expect(screen.getByText(/Falta espaço no servidor\. Pedida por Ana\./)).toBeInTheDocument()
    expect(screen.getAllByRole('button', { name: /^Baixar a cópia de/ })).toHaveLength(1)
  })

  it('mostra o problema em destaque', async () => {
    resposta = { ...resposta, lugar_externo: true, problema: 'Sem cópia de segurança há 3 dia(s)' }
    montar()
    expect(await screen.findByText('Sem cópia de segurança há 3 dia(s)')).toBeInTheDocument()
    expect(screen.queryByRole('note')).not.toBeInTheDocument()
  })

  it('faz uma cópia agora e mostra que está em andamento', async () => {
    server.use(
      http.post('/api/copias', () => {
        const nova = copia({ id: 3, status: 'em_andamento', disponivel: false, terminada_em: null })
        resposta = { ...resposta, copias: [nova, ...resposta.copias] }
        return HttpResponse.json(nova, { status: 202 })
      })
    )
    montar()
    await userEvent.click(await screen.findByRole('button', { name: 'Fazer cópia agora' }))
    expect(await screen.findByText('Em andamento')).toBeInTheDocument()
    expect(screen.getByRole('button', { name: /Copiando/ })).toBeDisabled()
  })

  it('pede a senha para baixar e explica quando ela está errada', async () => {
    const senhas: string[] = []
    server.use(
      http.post('/api/copias/1/baixar', async ({ request }) => {
        const { senha } = (await request.json()) as { senha: string }
        senhas.push(senha)
        if (senha !== 'certa') return HttpResponse.json({ detail: 'Senha incorreta.' }, { status: 403 })
        return new HttpResponse('zip', { headers: { 'Content-Type': 'application/zip' } })
      })
    )
    const criar = vi.fn(() => 'blob:x')
    vi.stubGlobal('URL', Object.assign(URL, { createObjectURL: criar, revokeObjectURL: vi.fn() }))
    montar()
    await userEvent.click(await screen.findByRole('button', { name: /^Baixar a cópia de/ }))
    const janela = within(await screen.findByRole('dialog'))
    expect(janela.getByRole('button', { name: 'Baixar' })).toBeDisabled()
    await userEvent.type(janela.getByLabelText('Confirme sua senha'), 'errada')
    await userEvent.click(janela.getByRole('button', { name: 'Baixar' }))
    expect(await janela.findByRole('alert')).toHaveTextContent('Senha incorreta.')
    await userEvent.clear(janela.getByLabelText('Confirme sua senha'))
    await userEvent.type(janela.getByLabelText('Confirme sua senha'), 'certa')
    await userEvent.click(janela.getByRole('button', { name: 'Baixar' }))
    await waitFor(() => expect(screen.queryByRole('dialog')).not.toBeInTheDocument())
    expect(senhas).toEqual(['errada', 'certa'])
    expect(criar).toHaveBeenCalled()
  })

  it('o Técnico não abre a tela', async () => {
    role = 'Técnico'
    montar()
    await waitFor(() => expect(screen.queryByText(/Carregando/)).not.toBeInTheDocument())
    expect(screen.queryByRole('heading', { name: 'Cópia de segurança' })).not.toBeInTheDocument()
  })

  it('escreve o tamanho numa unidade que dá para ler', () => {
    expect([tamanho(500), tamanho(300 * 1024), tamanho(1.5 * 1024 ** 2), tamanho(2.25 * 1024 ** 3), tamanho(null)]).toEqual(['1 KB', '300 KB', '1,5 MB', '2,3 GB', ''])
  })
})
