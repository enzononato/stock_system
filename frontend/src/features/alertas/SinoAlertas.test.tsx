import { expect, it, vi } from 'vitest'
import { screen, waitFor } from '@testing-library/react'
import { http, HttpResponse } from 'msw'
import { MemoryRouter } from 'react-router-dom'
import { renderWithClient } from '@/test/render'
import { server } from '@/test/server'
import { SinoAlertas } from './SinoAlertas'

const papel = vi.hoisted(() => ({ atual: '' }))
vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({ hasRole: (...roles: string[]) => roles.includes(papel.atual) }),
}))

it.each([
  ['Gestor', true],
  ['Técnico', true],
  ['Jovem Aprendiz', false],
])('%s: mostra o sininho = %s', async (quem, mostra) => {
  papel.atual = quem
  let pedidos = 0
  server.use(
    http.get('/api/alertas', () => {
      pedidos += 1
      return HttpResponse.json({ alertas: [{ id: 1, gravidade: 'atencao' }], conferido_em: null })
    })
  )
  renderWithClient(
    <MemoryRouter>
      <SinoAlertas />
    </MemoryRouter>
  )
  if (mostra) expect(await screen.findByRole('link', { name: '1 alerta agora' })).toBeInTheDocument()
  else await waitFor(() => expect(screen.queryByRole('link')).not.toBeInTheDocument())
  expect(pedidos).toBe(mostra ? 1 : 0)
})
