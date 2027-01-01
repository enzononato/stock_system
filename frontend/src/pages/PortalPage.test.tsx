import { beforeEach, describe, expect, it } from 'vitest'
import { http, HttpResponse } from 'msw'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { MemoryRouter, Route, Routes } from 'react-router-dom'
import type { ChamadoPortal, PessoaPortal } from '@/api/portal'
import { ToastContainer } from '@/components/ui/toast'
import { renderWithClient } from '@/test/render'
import { server } from '@/test/server'
import PortalPage from './PortalPage'

const maria: PessoaPortal = { nome: 'MARIA SOUZA', unidade_nome: 'Juazeiro', equipamentos: [{ id: 3, descricao: 'Notebook Dell Latitude' }] }
const chamado: ChamadoPortal = {
  id: 12, titulo: 'Não liga', categoria: 'computador', status: 'aguardando', aberto_em: '2027-01-04T09:00:00', atualizado_em: '2027-01-04T10:00:00',
  descricao: 'Fica preto', item_descricao: 'Notebook Dell Latitude',
  passos: [{ texto: 'Qual luz acende?', para_status: 'aguardando', meu: false, ocorrido_em: '2027-01-04T10:00:00' }],
}

/** Guarda o corpo de cada POST, na ordem. */
let enviados: [string, unknown][]
let dentro: boolean

function responder(caminho: string, resposta: () => Response) {
  server.use(
    http.post(`/api/portal/${caminho}`, async ({ request }) => {
      enviados.push([caminho, await request.json()])
      return resposta()
    })
  )
}

function abrir(caminho = '/ajuda') {
  return renderWithClient(
    <MemoryRouter initialEntries={[caminho]}>
      <Routes>
        <Route path="/ajuda/*" element={<PortalPage />} />
      </Routes>
      <ToastContainer />
    </MemoryRouter>
  )
}

beforeEach(() => {
  enviados = []
  dentro = true
  server.use(
    http.get('/api/portal/eu', () => (dentro ? HttpResponse.json(maria) : HttpResponse.json({ detail: 'x' }, { status: 401 }))),
    http.get('/api/portal/chamados', () => HttpResponse.json([chamado])),
    http.get('/api/portal/chamados/12', () => HttpResponse.json(chamado))
  )
})

describe('PortalPage', () => {
  it('entra com o código do e-mail; código errado deixa tentar de novo', async () => {
    dentro = false
    responder('codigo', () => HttpResponse.json({ detail: 'Se este e-mail estiver na sua ficha, o código chega.' }, { status: 202 }))
    responder('entrar', () => HttpResponse.json({ detail: 'Código inválido ou vencido.' }, { status: 400 }))
    const user = userEvent.setup()
    abrir()
    await user.type(await screen.findByLabelText('Seu e-mail'), 'maria@revalle.com.br')
    await user.click(screen.getByRole('button', { name: 'Receber código' }))
    expect(await screen.findByText('Se este e-mail estiver na sua ficha, o código chega.')).toBeInTheDocument()
    expect(screen.getByRole('button', { name: /^Pedir outro em/ })).toBeDisabled()

    await user.type(screen.getByLabelText('Código'), '12 34-56')
    await user.click(screen.getByRole('button', { name: 'Entrar' }))
    expect(await screen.findByRole('alert')).toHaveTextContent('Código inválido ou vencido.')

    responder('entrar', () => HttpResponse.json(maria))
    await user.click(screen.getByRole('button', { name: 'Entrar' }))
    expect(await screen.findByRole('heading', { name: 'Olá, Maria' })).toBeInTheDocument()
    expect(enviados[2]).toEqual(['entrar', { email: 'maria@revalle.com.br', codigo: '123456' }])
  })

  it('desligado, explica e não pede e-mail', async () => {
    server.use(http.get('/api/portal/eu', () => HttpResponse.json({ detail: 'Ainda não está ligado.' }, { status: 404 })))
    abrir()
    expect(await screen.findByText('Ainda não está ligado.')).toBeInTheDocument()
    expect(screen.queryByLabelText('Seu e-mail')).toBeNull()
  })

  it('abre um chamado do próprio equipamento', async () => {
    responder('chamados', () => HttpResponse.json(chamado, { status: 201 }))
    const user = userEvent.setup()
    abrir()
    expect(await screen.findByRole('link', { name: /Não liga/ })).toHaveAttribute('href', '/ajuda/12')
    await user.click(screen.getByRole('link', { name: 'Abrir chamado' }))
    await user.type(await screen.findByLabelText('O que está acontecendo?'), 'Não liga')
    await user.selectOptions(screen.getByLabelText('Sobre o quê?'), 'computador')
    await user.selectOptions(screen.getByLabelText('Qual equipamento?'), 'Notebook Dell Latitude')
    await user.click(screen.getByLabelText('Estou sem conseguir trabalhar'))
    await user.click(screen.getByRole('button', { name: 'Enviar para a TI' }))
    expect(await screen.findByRole('heading', { name: 'Não liga' })).toBeInTheDocument()
    expect(enviados).toEqual([['chamados', { titulo: 'Não liga', categoria: 'computador', descricao: null, item_id: 3, parado: true }]])
  })

  it('conversa com a TI', async () => {
    responder('chamados/12/respostas', () =>
      HttpResponse.json({ ...chamado, status: 'em_atendimento', passos: [...chamado.passos, { texto: 'A laranja', para_status: 'em_atendimento', meu: true, ocorrido_em: '2027-01-04T11:00:00' }] })
    )
    const user = userEvent.setup()
    abrir('/ajuda/12')
    const conversa = await screen.findByRole('list', { name: 'Conversa' })
    expect(within(conversa).getByText('Qual luz acende?')).toBeInTheDocument()
    await user.type(screen.getByLabelText('Sua resposta'), 'A laranja')
    await user.click(screen.getByRole('button', { name: 'Responder' }))
    expect(await within(conversa).findByText('A laranja')).toBeInTheDocument()
    expect(screen.getByLabelText('Sua resposta')).toHaveValue('')
    expect(enviados).toEqual([['chamados/12/respostas', { texto: 'A laranja', reabrir: false }]])
  })

  it('resolvido pede para contar o que continua; cancelado não recebe resposta', async () => {
    responder('chamados/12/respostas', () => HttpResponse.json({ ...chamado, status: 'aberto' }))
    server.use(http.get('/api/portal/chamados/12', () => HttpResponse.json({ ...chamado, status: 'resolvido' })))
    const user = userEvent.setup()
    const { unmount } = abrir('/ajuda/12')
    await user.type(await screen.findByLabelText('Não resolveu? Conte o que continua acontecendo'), 'Igual')
    await user.click(screen.getByRole('button', { name: 'Não resolveu' }))
    await waitFor(() => expect(enviados[0]).toEqual(['chamados/12/respostas', { texto: 'Igual', reabrir: true }]))
    unmount()
    server.use(http.get('/api/portal/chamados/12', () => HttpResponse.json({ ...chamado, status: 'cancelado' })))
    abrir('/ajuda/12')
    expect(await screen.findByText(/abra outro chamado/)).toBeInTheDocument()
    expect(screen.queryByRole('textbox')).toBeNull()
  })

  it('entrada vencida volta ao código sem perder o aviso', async () => {
    responder('chamados/12/respostas', () => HttpResponse.json({ detail: 'Entre de novo para continuar.' }, { status: 401 }))
    const user = userEvent.setup()
    abrir('/ajuda/12')
    await user.type(await screen.findByLabelText('Sua resposta'), 'Oi')
    await user.click(screen.getByRole('button', { name: 'Responder' }))
    expect(await screen.findByLabelText('Seu e-mail')).toBeInTheDocument()
    expect(screen.getByText('Entre de novo para continuar.')).toBeInTheDocument()
  })

  it('sai', async () => {
    server.use(http.post('/api/portal/sair', () => new HttpResponse(null, { status: 204 })))
    const user = userEvent.setup()
    abrir()
    await user.click(await screen.findByRole('button', { name: 'Sair' }))
    expect(await screen.findByLabelText('Seu e-mail')).toBeInTheDocument()
  })
})
