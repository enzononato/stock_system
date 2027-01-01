import { describe, expect, it, vi } from 'vitest'
import { render, screen } from '@testing-library/react'
import { BotaoAnydesk } from './BotaoAnydesk'

const papel = vi.hoisted(() => ({ atual: 'Técnico' }))
vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({ hasRole: (...roles: string[]) => roles.includes(papel.atual) }),
}))

describe('BotaoAnydesk', () => {
  it.each([
    ['123 456 789', 'anydesk:123456789'],
    ['1234567890', 'anydesk:1234567890'],
    ['pc-ti@ad', 'anydesk:pc-ti@ad'],
  ])('%s abre o AnyDesk na máquina', (id, href) => {
    papel.atual = 'Técnico'
    render(<BotaoAnydesk anydesk={id} />)
    expect(screen.getByRole('link', { name: 'Acessar com AnyDesk' })).toHaveAttribute('href', href)
  })

  it.each([null, '', 'não tem', '123', '123456789?x=1'])('sem endereço válido (%s) não aparece', (id) => {
    papel.atual = 'Técnico'
    render(<BotaoAnydesk anydesk={id} />)
    expect(screen.queryByRole('link')).not.toBeInTheDocument()
  })

  it('Jovem Aprendiz não vê', () => {
    papel.atual = 'Jovem Aprendiz'
    render(<BotaoAnydesk anydesk="123456789" />)
    expect(screen.queryByRole('link')).not.toBeInTheDocument()
  })
})
