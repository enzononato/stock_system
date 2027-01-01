import { expect, it, vi } from 'vitest'
import { render, screen } from '@testing-library/react'
import { MemoryRouter } from 'react-router-dom'
import Sidebar from './Sidebar'

const papel = vi.hoisted(() => ({ atual: 'Técnico' }))
vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({ user: { id: 1, username: 'x', role: papel.atual } }),
}))

it('área de uma tela só abre direto, sem submenu', () => {
  papel.atual = 'Técnico'
  render(
    <MemoryRouter initialEntries={['/chamados/12']}>
      <Sidebar />
    </MemoryRouter>
  )
  expect(screen.getByRole('link', { name: 'Painel' })).toHaveAttribute('href', '/')
  const chamados = screen.getByRole('link', { name: 'Chamados' })
  expect(chamados).toHaveAttribute('href', '/chamados')
  expect(chamados).toHaveAttribute('aria-current', 'page')
  expect(screen.queryByRole('button', { name: 'Chamados' })).toBeNull()
  expect(screen.getByRole('button', { name: 'Monitoramento' })).toBeInTheDocument()
  // A área principal da TI fica à vista, sem abrir grupo nenhum.
  expect(screen.getByRole('link', { name: 'Sites e links' })).toHaveAttribute('href', '/sites')
})

it('o Jovem Aprendiz não vê Chamados', () => {
  papel.atual = 'Jovem Aprendiz'
  render(
    <MemoryRouter>
      <Sidebar />
    </MemoryRouter>
  )
  expect(screen.queryByRole('link', { name: 'Chamados' })).toBeNull()
})
