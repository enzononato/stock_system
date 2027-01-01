import { beforeEach, describe, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { MemoryRouter, Route, Routes } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import { ToastContainer } from '@/components/ui/toast'
import type { Chamado } from '@/api/chamados'
import ChamadosPage from './ChamadosPage'
import ChamadoDetailPage from './ChamadoDetailPage'

vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({ user: { id: 2, username: 'tecnico.teste', role: 'Técnico' }, hasRole: () => true }),
}))

const chamado: Chamado = {
  id: 12,
  titulo: 'Impressora não puxa papel',
  categoria: 'impressora',
  prioridade: 'urgente',
  status: 'aberto',
  colaborador_id: 7,
  colaborador_nome: 'Ana Souza',
  item_id: 3,
  item_descricao: 'Impressora HP M404',
  unidade_id: 1,
  unidade_nome: 'Juazeiro',
  responsavel: null,
  origem: 'ti',
  aberto_por: 'gestor.teste',
  aberto_em: '2026-12-20T09:00:00',
  encerrado_em: null,
  atualizado_em: '2026-12-20T09:00:00',
  prazo_em: '2026-12-20T13:00:00',
  atrasado: true,
  descricao: 'Faz barulho e para.',
  encerrado_por: null,
  solucao: null,
  andamentos: [],
}

const resumo = {
  abertos: 4,
  urgentes: 1,
  sem_responsavel: 2,
  atrasados: 3,
  resolvidos_30d: 9,
  no_prazo_pct: 78,
  tempo_medio_horas: 60,
  por_categoria: [
    { categoria: 'impressora', total: 6 },
    { categoria: 'rede', total: 3 },
  ],
  portal_ligado: false,
}

let consultas: URLSearchParams[]

function abrir(caminho = '/chamados') {
  return renderWithClient(
    <MemoryRouter initialEntries={[caminho]}>
      <Routes>
        <Route path="/chamados" element={<ChamadosPage />} />
        <Route path="/chamados/:id" element={<ChamadoDetailPage />} />
      </Routes>
      <ToastContainer />
    </MemoryRouter>
  )
}

beforeEach(() => {
  localStorage.clear()
  consultas = []
  server.use(
    http.get('/api/chamados', ({ request }) => {
      consultas.push(new URL(request.url).searchParams)
      return HttpResponse.json({ items: [chamado], total: 1 })
    }),
    http.get('/api/chamados/resumo', () => HttpResponse.json(resumo)),
    http.get('/api/chamados/12', () => HttpResponse.json(chamado)),
    http.get('/api/colaboradores', () => HttpResponse.json({ items: [], total: 0 }))
  )
})

/** Guarda o que foi enviado como andamento e devolve o chamado mudado. */
function aoAndar(mudanca: Partial<Chamado>) {
  const enviados: unknown[] = []
  server.use(
    http.post('/api/chamados/12/andamentos', async ({ request }) => {
      enviados.push(await request.json())
      return HttpResponse.json({ ...chamado, ...mudanca })
    })
  )
  return enviados
}

describe('ChamadosPage', () => {
  it('mostra a fila, com quem pediu, e os números', async () => {
    abrir()
    const linha = (await screen.findByRole('link', { name: '#12 Impressora não puxa papel' })).closest('li') as HTMLElement
    expect(within(linha).getByText('Impressora, ANA SOUZA, JUAZEIRO, Impressora HP M404')).toBeInTheDocument()
    expect(within(linha).getByText('Urgente')).toBeInTheDocument()
    expect(within(linha).getByText('sem responsável')).toBeInTheDocument()
    expect(within(linha).getByText(/^Atrasado há/)).toBeInTheDocument()
    expect(consultas[0].get('situacao')).toBe('abertos')
    expect(within(await screen.findByRole('region', { name: 'Números dos chamados' })).getByText('2,5 dias')).toBeInTheDocument()
  })

  it('abre já nos atrasados quando vem do aviso do Painel', async () => {
    abrir('/chamados?situacao=atrasados')
    expect(await screen.findByLabelText('Situação')).toHaveValue('atrasados')
    await waitFor(() => expect(consultas[0].get('situacao')).toBe('atrasados'))
    expect(screen.getByText('78% no prazo, 30 dias')).toBeInTheDocument()
  })

  it('o Gestor muda os prazos; expediente sem dia não salva', async () => {
    const prazos = {
      prazos: [
        { prioridade: 'urgente', horas: 4, corrido: true }, { prioridade: 'alta', horas: 8, corrido: false },
        { prioridade: 'normal', horas: 24, corrido: false }, { prioridade: 'baixa', horas: 40, corrido: false },
      ],
      expediente: { inicio: '08:00', fim: '18:00', dias: [1] },
      avisar_antes_min: 60,
    }
    let enviado: unknown
    server.use(
      http.get('/api/chamados/prazos', () => HttpResponse.json(prazos)),
      http.put('/api/chamados/prazos', async ({ request }) => {
        enviado = await request.json()
        return HttpResponse.json(enviado as object)
      })
    )
    const user = userEvent.setup()
    abrir()
    await user.click(await screen.findByRole('button', { name: 'Prazos' }))
    const janela = within(await screen.findByRole('dialog'))
    const alta = await janela.findByLabelText('Alta')
    await user.clear(alta)
    await user.type(alta, '6')
    await user.click(janela.getByRole('button', { name: 'Seg' }))
    expect(janela.getByRole('alert')).toHaveTextContent('Marque pelo menos um dia de trabalho.')
    expect(janela.getByRole('button', { name: 'Salvar prazos' })).toBeDisabled()
    await user.click(janela.getByRole('button', { name: 'Sáb' }))
    await user.click(janela.getByRole('button', { name: 'Salvar prazos' }))
    await waitFor(() => expect(screen.queryByRole('dialog')).not.toBeInTheDocument())
    expect(enviado).toEqual({
      ...prazos,
      prazos: prazos.prazos.map((p) => (p.prioridade === 'alta' ? { ...p, horas: 6 } : p)),
      expediente: { inicio: '08:00', fim: '18:00', dias: [6] },
    })
  })

  it('com o portal ligado, mostra o endereço para passar aos colaboradores', async () => {
    server.use(http.get('/api/chamados/resumo', () => HttpResponse.json({ ...resumo, portal_ligado: true })))
    abrir()
    expect(await screen.findByRole('link', { name: `${window.location.origin}/ajuda` })).toHaveAttribute('href', '/ajuda')
  })

  it('filtra pelos meus, pela situação e pelo assunto mais pedido', async () => {
    const user = userEvent.setup()
    abrir()
    await user.click(await screen.findByRole('button', { name: 'Só os meus' }))
    await user.selectOptions(screen.getByLabelText('Situação'), 'encerrados')
    await user.click(screen.getByRole('button', { name: /^Internet e rede/ }))
    await waitFor(() => {
      const ultima = consultas[consultas.length - 1]
      expect([ultima.get('meus'), ultima.get('situacao'), ultima.get('categoria')]).toEqual(['true', 'encerrados', 'rede'])
    })
  })

  it('abre um chamado e vai para ele', async () => {
    let corpo: unknown
    server.use(
      http.post('/api/chamados', async ({ request }) => {
        corpo = await request.json()
        return HttpResponse.json(chamado, { status: 201 })
      })
    )
    const user = userEvent.setup()
    abrir('/chamados?novo=1')
    const dialogo = within(await screen.findByRole('dialog'))
    expect(dialogo.getByRole('button', { name: 'Abrir chamado' })).toBeDisabled()
    await user.type(dialogo.getByLabelText('O que aconteceu'), 'Sem internet')
    await user.selectOptions(dialogo.getByLabelText('Assunto'), 'rede')
    await user.click(dialogo.getByRole('button', { name: 'Abrir chamado' }))
    expect(await screen.findByRole('heading', { name: /Impressora não puxa papel/ })).toBeInTheDocument()
    expect(corpo).toEqual({
      titulo: 'Sem internet', categoria: 'rede', prioridade: 'normal', descricao: null, colaborador_id: null, item_id: null,
    })
  })
})

describe('ChamadoDetailPage', () => {
  it('liga à pessoa e ao equipamento e deixa assumir', async () => {
    const enviados = aoAndar({ status: 'em_atendimento', responsavel: 'tecnico.teste' })
    const user = userEvent.setup()
    abrir('/chamados/12')
    expect(await screen.findByRole('link', { name: 'ANA SOUZA' })).toHaveAttribute('href', '/colaboradores/7')
    expect(screen.getByRole('link', { name: 'Impressora HP M404' })).toHaveAttribute('href', '/items/3')
    await user.click(screen.getByRole('button', { name: 'Assumir' }))
    expect(await screen.findByText('Em atendimento')).toBeInTheDocument()
    expect(enviados).toEqual([{ assumir: true }])
    expect(screen.queryByRole('button', { name: 'Assumir' })).toBeNull()
  })

  it('só resolve contando como foi', async () => {
    const enviados = aoAndar({
      status: 'resolvido',
      andamentos: [{ id: 1, texto: 'Rolete trocado', para_status: 'resolvido', por_usuario: 'tecnico.teste', ocorrido_em: '2026-12-20T10:00:00', interno: false, pelo_colaborador: false }],
    })
    const user = userEvent.setup()
    abrir('/chamados/12')
    await user.click(await screen.findByRole('button', { name: 'Resolver' }))
    expect(screen.getByRole('alert')).toHaveTextContent('Conte como o chamado foi resolvido.')
    expect(enviados).toEqual([])
    await user.type(screen.getByLabelText('Comentário ou solução'), 'Rolete trocado')
    await user.click(screen.getByRole('button', { name: 'Resolver' }))
    expect(await screen.findByRole('button', { name: 'Reabrir' })).toBeInTheDocument()
    expect(enviados).toEqual([{ texto: 'Rolete trocado', para_status: 'resolvido' }])
    expect(within(screen.getByRole('list', { name: 'Andamento' })).getByText('Rolete trocado')).toBeInTheDocument()
  })

  it('no chamado do portal, avisa quem lê e deixa anotar só para a TI', async () => {
    const enviados = aoAndar({
      origem: 'portal',
      andamentos: [{ id: 1, texto: 'Terceira vez', para_status: null, por_usuario: 'tecnico.teste', ocorrido_em: '2026-12-20T10:00:00', interno: true, pelo_colaborador: false }],
    })
    server.use(http.get('/api/chamados/12', () => HttpResponse.json({ ...chamado, origem: 'portal' })))
    const user = userEvent.setup()
    abrir('/chamados/12')
    expect(await screen.findByText(/recebe por e-mail/)).toBeInTheDocument()
    await user.type(screen.getByLabelText('Comentário ou solução'), 'Terceira vez')
    await user.click(screen.getByLabelText('Só para a TI'))
    await user.click(screen.getByRole('button', { name: 'Comentar' }))
    expect(await screen.findByText('só para a TI')).toBeInTheDocument()
    expect(enviados).toEqual([{ texto: 'Terceira vez', interno: true }])
    expect(screen.getByLabelText('Só para a TI')).not.toBeChecked()
  })

  it('falha ao comentar mantém o texto escrito', async () => {
    server.use(http.post('/api/chamados/12/andamentos', () => HttpResponse.json({ detail: 'Falhou.' }, { status: 500 })))
    const user = userEvent.setup()
    abrir('/chamados/12')
    const campo = await screen.findByLabelText('Comentário ou solução')
    await user.type(campo, 'Liguei para a assistência')
    await user.click(screen.getByRole('button', { name: 'Comentar' }))
    await waitFor(() => expect(screen.getByRole('button', { name: 'Comentar' })).toBeEnabled())
    expect(campo).toHaveValue('Liguei para a assistência')
  })

  it('muda a prioridade', async () => {
    let corpo: unknown
    server.use(
      http.put('/api/chamados/12', async ({ request }) => {
        corpo = await request.json()
        return HttpResponse.json({ ...chamado, prioridade: 'baixa' })
      })
    )
    const user = userEvent.setup()
    abrir('/chamados/12')
    await user.selectOptions(await screen.findByLabelText('Prioridade'), 'baixa')
    await waitFor(() => expect(screen.getByLabelText('Prioridade')).toHaveValue('baixa'))
    expect(corpo).toEqual({ prioridade: 'baixa' })
  })

  it('número que não existe', async () => {
    server.use(http.get('/api/chamados/99', () => HttpResponse.json({ detail: 'x' }, { status: 404 })))
    abrir('/chamados/99')
    expect(await screen.findByText('Chamado não encontrado')).toBeInTheDocument()
  })
})
