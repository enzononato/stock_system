import { beforeEach, describe, expect, it, vi } from 'vitest'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { http, HttpResponse } from 'msw'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import InfraestruturaPage from '@/pages/InfraestruturaPage'

const papel = vi.hoisted(() => ({ atual: 'Gestor' }))
vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({ user: { role: papel.atual }, hasRole: (...roles: string[]) => roles.includes(papel.atual) }),
}))

const dispositivo = {
  id: 1, tipo: 'camera', nome: 'Entrada', unidade_id: 2, unidade_nome: 'Juazeiro',
  patrimonio: null, ip: null, local_instalacao: null, gravador_id: null,
  ativo: true, status: 'nao_verificado', verificado_em: null,
}

beforeEach(() => {
  papel.atual = 'Gestor'
  server.use(
    http.get('/api/unidades', () => HttpResponse.json([{ id: 2, nome: 'Juazeiro', is_active: true }])),
    http.get('/api/infraestrutura', () => HttpResponse.json({ items: [dispositivo], total: 1 })),
  )
})

describe('InfraestruturaPage', () => {
  it('mostra o estado de verificação manual', async () => {
    renderWithClient(<InfraestruturaPage tipo="camera" />)
    expect(await screen.findByText('Entrada')).toBeInTheDocument()
    expect(screen.getByText('Não verificado')).toBeInTheDocument()
    expect(screen.getByText(/conectividade por si só/)).toBeInTheDocument()
  })

  it('cadastra e atualiza a lista', async () => {
    let corpo: unknown
    let consultas = 0
    server.use(
      http.get('/api/infraestrutura', () => {
        consultas++
        return HttpResponse.json({ items: corpo ? [dispositivo, { ...dispositivo, id: 2, nome: 'Fundos' }] : [dispositivo], total: corpo ? 2 : 1 })
      }),
      http.post('/api/infraestrutura', async ({ request }) => {
        corpo = await request.json()
        return HttpResponse.json({ id: 2 }, { status: 201 })
      }),
    )
    const user = userEvent.setup()
    renderWithClient(<InfraestruturaPage tipo="camera" />)
    await screen.findByText('Entrada')
    await user.click(screen.getByRole('button', { name: 'Cadastrar' }))
    const dialog = screen.getByRole('dialog')
    await user.type(within(dialog).getByLabelText('Nome'), 'Fundos')
    await within(dialog).findByRole('option', { name: 'JUAZEIRO' })
    await user.selectOptions(within(dialog).getByLabelText('Unidade'), '2')
    await user.click(within(dialog).getByRole('button', { name: 'Salvar' }))
    await waitFor(() => expect(corpo).toMatchObject({ tipo: 'camera', nome: 'Fundos', unidade_id: 2 }))
    expect(await screen.findByText('Fundos')).toBeInTheDocument()
    expect(consultas).toBeGreaterThan(1)
  })

  it('permite consulta e histórico ao Jovem Aprendiz', async () => {
    papel.atual = 'Jovem Aprendiz'
    server.use(http.get('/api/infraestrutura/1/verificacoes', () => HttpResponse.json([])))
    const user = userEvent.setup()
    renderWithClient(<InfraestruturaPage tipo="camera" />)
    expect(await screen.findByText('Entrada')).toBeInTheDocument()
    for (const name of ['Cadastrar', 'Editar', 'Verificar']) {
      expect(screen.queryByRole('button', { name })).not.toBeInTheDocument()
    }
    await user.click(screen.getByRole('button', { name: 'Histórico' }))
    expect(await screen.findByText('Nenhuma verificação registrada.')).toBeInTheDocument()
  })

  it('mostra erro e permite tentar novamente', async () => {
    let falha = true
    server.use(http.get('/api/infraestrutura', () => falha
      ? HttpResponse.json({ detail: 'Falha ao consultar' }, { status: 500 })
      : HttpResponse.json({ items: [dispositivo], total: 1 })))
    const user = userEvent.setup()
    renderWithClient(<InfraestruturaPage tipo="catraca" />)
    expect(await screen.findByRole('alert')).toBeInTheDocument()
    falha = false
    await user.click(screen.getByRole('button', { name: 'Tentar novamente' }))
    expect(await screen.findByText('Entrada')).toBeInTheDocument()
  })
})