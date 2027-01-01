import { beforeEach, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { screen, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { MemoryRouter, Route, Routes } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import ColaboradorDetailPage from '@/pages/ColaboradorDetailPage'

vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({ user: { id: 2, username: 'tecnico.teste', role: 'Técnico' }, hasRole: () => true }),
}))

const pessoa = {
  id: 7, cpf: '11144477735', nome: 'Maria Silva', situacao: 'ativo', email_manual: false, telefone_manual: false,
  origem: 'rh', admissao: '2020-03-02', demissao: null,
}
const vazio = { descricao: null, usuario: null }
const historico = {
  colaborador_id: 7,
  resumo: { equipamentos: 2, acessos: 5, linhas: 1, chamados: 3 },
  fontes_com_erro: [] as string[],
  eventos: [
    { ...vazio, ocorrido_em: '2026-12-01T09:00:00', origem: 'chamado', tipo: 'chamado_aberto', titulo: 'Chamado #12 aberto', referencia_id: 12 },
    { ...vazio, ocorrido_em: '2026-01-10T09:00:00', origem: 'equipamento', tipo: 'emprestimo', titulo: 'Recebeu Notebook Dell', referencia_id: 11 },
    { ...vazio, ocorrido_em: '2020-03-02T00:00:00', origem: 'rh', tipo: 'admissao', titulo: 'Admissão na empresa', referencia_id: null },
  ],
}

function abrir(caminho = '/colaboradores/7?aba=historico') {
  renderWithClient(
    <MemoryRouter initialEntries={[caminho]}>
      <Routes>
        <Route path="/colaboradores/:id" element={<ColaboradorDetailPage />} />
      </Routes>
    </MemoryRouter>
  )
}

beforeEach(() => {
  server.use(
    http.get('/api/colaboradores/7', () => HttpResponse.json(pessoa)),
    http.get('/api/colaboradores/7/historico', () => HttpResponse.json(historico)),
    http.get('/api/chamados', () => HttpResponse.json({ items: [], total: 0 }))
  )
})

it('mostra tudo da pessoa, com link para cada tela e a data do RH sem hora', async () => {
  abrir()
  const lista = within(await screen.findByRole('list', { name: 'Histórico' }))
  expect(lista.getByRole('link', { name: 'Chamado #12 aberto' })).toHaveAttribute('href', '/chamados/12')
  expect(lista.getByRole('link', { name: 'Recebeu Notebook Dell' })).toHaveAttribute('href', '/items/11')
  expect(lista.getByText('02/03/2020')).toBeInTheDocument()
})

it('filtra por assunto', async () => {
  const user = userEvent.setup()
  abrir()
  await user.click(await screen.findByRole('button', { name: 'Equipamentos' }))
  const lista = within(screen.getByRole('list', { name: 'Histórico' }))
  expect(lista.getAllByRole('listitem')).toHaveLength(1)
  expect(lista.getByText('Recebeu Notebook Dell')).toBeInTheDocument()
})

it('avisa quando parte do histórico falhou', async () => {
  server.use(http.get('/api/colaboradores/7/historico', () => HttpResponse.json({ ...historico, fontes_com_erro: ['fonte_termos'] })))
  abrir()
  expect(await screen.findByRole('alert')).toHaveTextContent('Parte do histórico não pôde ser carregada.')
})

it('o resumo do topo abre a aba e os dados mostram admissão e tempo de casa', async () => {
  const user = userEvent.setup()
  abrir('/colaboradores/7')
  expect(await screen.findByText('02/03/2020')).toBeInTheDocument()
  expect(screen.getByText(/^\d+ anos/)).toBeInTheDocument()
  await user.click(await screen.findByRole('button', { name: /Chamados em aberto/ }))
  expect(await screen.findByText('Esta pessoa ainda não pediu nada à TI.')).toBeInTheDocument()
})
