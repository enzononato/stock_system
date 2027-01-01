import { beforeEach, expect, it } from 'vitest'
import { http, HttpResponse } from 'msw'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { MemoryRouter } from 'react-router-dom'
import type { AlertaRede, Limite } from '@/api/alertas'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import { AbaAlertas } from './AbaAlertas'

const LIMITE: Limite = {
  id: 1, medida: 'memoria', alvo_id: null, alvo_nome: null, valor: 90, duracao_min: 10, gravidade: 'atencao',
  ativo: true, avisar_email: true, abrir_chamado: false,
}
const ALERTA: AlertaRede = {
  id: 5, medida: 'memoria', alvo_id: '7', alvo_nome: 'SRV-ERP', local: 'JUAZEIRO', gravidade: 'critico', valor: 95,
  pior_valor: 97, limite: 90, detalhe: null, texto: 'Memória em 95% (limite 90%).', desde: '2026-12-20T10:00:00',
  encerrado_em: null, chamado_id: 12,
}
let limites: Limite[]
let emails: string[]
let pedidos: { metodo: string; corpo: unknown }[]

beforeEach(() => {
  limites = [LIMITE, { ...LIMITE, id: 2, medida: 'link_fora', valor: null, duracao_min: 5, gravidade: 'critico', ativo: false }]
  emails = ['ti@revalle.com.br']
  pedidos = []
  const anotar = async (request: Request) => {
    const corpo = await request.json()
    pedidos.push({ metodo: request.method, corpo })
    return corpo as Record<string, unknown>
  }
  server.use(
    http.get('/api/alertas', () => HttpResponse.json({ alertas: [ALERTA], conferido_em: new Date().toISOString() })),
    http.get('/api/alertas/historico', () =>
      HttpResponse.json({ items: [{ ...ALERTA, id: 4, alvo_nome: 'VM-VELHA', encerrado_em: '2026-12-20T10:42:00', chamado_id: null }], total: 1 })
    ),
    http.get('/api/alertas/limites', () => HttpResponse.json(limites)),
    http.post('/api/alertas/limites', async ({ request }) => {
      const novo = { id: 9, ...(await anotar(request)) } as Limite
      limites = [...limites, novo]
      return HttpResponse.json(novo, { status: 201 })
    }),
    http.delete('/api/alertas/limites/:id', ({ params }) => {
      limites = limites.filter((l) => l.id !== Number(params.id))
      return new HttpResponse(null, { status: 204 })
    }),
    http.get('/api/alertas/destinatarios', () => HttpResponse.json({ emails })),
    http.put('/api/alertas/destinatarios', async ({ request }) => {
      emails = (await anotar(request)).emails as string[]
      return HttpResponse.json({ emails })
    }),
    http.post('/api/alertas/destinatarios/teste', () => {
      pedidos.push({ metodo: 'TESTE', corpo: null })
      return new HttpResponse(null, { status: 204 })
    }),
    http.get('/api/zabbix/resumo', () =>
      HttpResponse.json({
        lido_em: '', problemas: [],
        equipamentos: [
          { id: '7', nome: 'SRV-ERP', tipo: 'Servidores', local: 'JUAZEIRO', ip: null, situacao: 'no_ar', latencia_ms: null, problemas: 0 },
        ],
      })
    )
  )
})

function abrir(podeEditar = true) {
  renderWithClient(
    <MemoryRouter>
      <AbaAlertas podeEditar={podeEditar} />
    </MemoryRouter>
  )
}
const quadro = (nome: string) => within(screen.getByRole('region', { name: nome }))

it('mostra o que está acontecendo, os limites em frases e o que já passou', async () => {
  abrir()
  expect(await screen.findByText('SRV-ERP')).toBeInTheDocument()
  const agora = quadro('Acontecendo agora')
  expect(agora.getByText('Memória em 95% (limite 90%).')).toBeInTheDocument()
  expect(agora.getByText('Crítico')).toBeInTheDocument()
  expect(agora.getByRole('link', { name: 'Chamado #12' })).toHaveAttribute('href', '/chamados/12')

  const cadastrados = quadro('Limites')
  expect(await cadastrados.findByText('90% ou mais por 10 minutos')).toBeInTheDocument()
  expect(cadastrados.getByText('Todos os links')).toBeInTheDocument()
  expect(cadastrados.getByText('Desligado')).toBeInTheDocument()

  const historico = quadro('Já resolvidos')
  expect(await historico.findByText('VM-VELHA')).toBeInTheDocument()
  expect(historico.getByText(/durou 42 min/)).toBeInTheDocument()
})

it('cadastra um limite só para um servidor', async () => {
  const user = userEvent.setup()
  abrir()
  await user.click(await screen.findByRole('button', { name: 'Novo limite' }))
  const form = within(screen.getByRole('dialog'))
  await user.selectOptions(form.getByLabelText('O que acompanhar'), 'Memória')
  await user.selectOptions(form.getByLabelText('Vale para'), 'SRV-ERP')
  await user.clear(form.getByLabelText('Avisar a partir de (%)'))
  await user.type(form.getByLabelText('Avisar a partir de (%)'), '80')
  await user.clear(form.getByLabelText('Por quantos minutos'))
  await user.type(form.getByLabelText('Por quantos minutos'), '15')
  await user.click(form.getByLabelText('Abrir um chamado sozinho'))
  await user.click(form.getByRole('button', { name: 'Salvar' }))
  await waitFor(() =>
    expect(pedidos).toEqual([
      {
        metodo: 'POST',
        corpo: {
          medida: 'memoria', alvo_id: '7', alvo_nome: 'SRV-ERP', valor: 80, duracao_min: 15, gravidade: 'atencao',
          ativo: true, avisar_email: true, abrir_chamado: true,
        },
      },
    ])
  )
  expect(await screen.findByText('80% ou mais por 15 minutos')).toBeInTheDocument()
})

it('medida sem número não pede valor e confere o que foi digitado', async () => {
  const user = userEvent.setup()
  abrir()
  await user.click(await screen.findByRole('button', { name: 'Novo limite' }))
  const form = within(screen.getByRole('dialog'))
  await user.selectOptions(form.getByLabelText('O que acompanhar'), 'Processador')
  await user.clear(form.getByLabelText('Avisar a partir de (%)'))
  await user.type(form.getByLabelText('Avisar a partir de (%)'), '150')
  await user.click(form.getByRole('button', { name: 'Salvar' }))
  expect(await form.findByRole('alert')).toHaveTextContent('Digite um número de 1 a 100.')
  await user.selectOptions(form.getByLabelText('O que acompanhar'), 'Internet fora do ar')
  expect(form.queryByLabelText(/Avisar a partir de/)).not.toBeInTheDocument()
  expect(pedidos).toEqual([])
})

it('no vencimento pergunta só os dias e avisa na hora', async () => {
  const user = userEvent.setup()
  server.use(http.get('/api/sites', () => HttpResponse.json([])))
  abrir()
  await user.click(await screen.findByRole('button', { name: 'Novo limite' }))
  const form = within(screen.getByRole('dialog'))
  await user.selectOptions(form.getByLabelText('O que acompanhar'), 'Domínio perto de vencer')
  expect(form.queryByLabelText('Por quantos minutos')).not.toBeInTheDocument()
  expect(form.getByLabelText('Avisar quantos dias antes')).toHaveValue(30)
  await user.click(form.getByRole('button', { name: 'Salvar' }))
  await waitFor(() => expect(pedidos).toMatchObject([{ corpo: { medida: 'site_dominio', valor: 30, duracao_min: 0 } }]))
})

it('apaga um limite depois de confirmar', async () => {
  const user = userEvent.setup()
  abrir()
  await user.click(await screen.findByRole('button', { name: 'Apagar limite de Memória, todos os servidores' }))
  await user.click(within(screen.getByRole('alertdialog')).getByRole('button', { name: 'Apagar' }))
  await waitFor(() => expect(screen.queryByText('90% ou mais por 10 minutos')).not.toBeInTheDocument())
})

it('inclui, tira e testa os e-mails avisados', async () => {
  const user = userEvent.setup()
  abrir()
  expect(await screen.findByText('ti@revalle.com.br')).toBeInTheDocument()
  await user.type(screen.getByLabelText('Novo e-mail'), 'cpd@revalle.com.br{Enter}')
  expect(await screen.findByText('cpd@revalle.com.br')).toBeInTheDocument()
  await user.click(screen.getByRole('button', { name: 'Tirar ti@revalle.com.br' }))
  await waitFor(() => expect(screen.queryByText('ti@revalle.com.br')).not.toBeInTheDocument())
  await user.click(screen.getByRole('button', { name: 'Enviar teste' }))
  await waitFor(() =>
    expect(pedidos).toEqual([
      { metodo: 'PUT', corpo: { emails: ['ti@revalle.com.br', 'cpd@revalle.com.br'] } },
      { metodo: 'PUT', corpo: { emails: ['cpd@revalle.com.br'] } },
      { metodo: 'TESTE', corpo: null },
    ])
  )
})

it('o Técnico vê tudo, mas não altera', async () => {
  abrir(false)
  expect(await screen.findByText('90% ou mais por 10 minutos')).toBeInTheDocument()
  expect(await screen.findByText('ti@revalle.com.br')).toBeInTheDocument()
  for (const nome of [/Novo limite/, /Editar/, /Apagar/, /Tirar/, /Enviar teste/])
    expect(screen.queryByRole('button', { name: nome })).not.toBeInTheDocument()
})

it('avisa quando os limites não estão sendo conferidos', async () => {
  server.use(http.get('/api/alertas', () => HttpResponse.json({ alertas: [], conferido_em: null })))
  abrir()
  expect(await screen.findByText(/Os limites não estão sendo conferidos/)).toBeInTheDocument()
})
