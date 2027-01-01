import { beforeEach, describe, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { act, fireEvent, screen, waitFor, within } from '@testing-library/react'
import { MemoryRouter } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import App from '@/App'
// A tela é baixada na hora: aqui ela já vem pronta, para o primeiro teste não esperar.
import '@/pages/CamerasPage'
import { ThemeProvider } from '@/lib/theme'
import { getVisibleNavItems } from '@/components/layout/navigation'

vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({
    user: { id: 9, username: 'porteiro', role: 'Portaria' },
    isLoading: false,
    login: vi.fn(),
    logout: vi.fn(),
    hasRole: (...roles: string[]) => roles.includes('Portaria'),
  }),
}))

const videos = vi.hoisted(() => ({
  porUrl: new Map<string, { video: HTMLVideoElement; eventos: { aoVivo?: () => void; audio?: (t: boolean) => void } }>(),
}))
vi.mock('@/features/cameras/mse', () => ({
  CODIGO_SEM_SINAL: 4404,
  suportaVideo: () => true,
  iniciarVideo: (video: HTMLVideoElement, url: string, eventos: { aoVivo?: () => void }) => {
    videos.porUrl.set(url, { video, eventos })
    return vi.fn()
  },
}))

function renderEm(rota: string) {
  return renderWithClient(
    <ThemeProvider>
      <MemoryRouter initialEntries={[rota]}>
        <App />
      </MemoryRouter>
    </ThemeProvider>
  )
}

beforeEach(() => {
  localStorage.clear()
  videos.porUrl.clear()
  server.use(
    http.get('/api/cameras', () =>
      HttpResponse.json({ cameras: [{ id: 'cam_10_0_5_9', nome: 'Portaria externo', grupo: 'Juazeiro' }] })
    ),
    http.post('/api/cameras/passe', () => HttpResponse.json({ passe: 'p', validade_segundos: 60 })),
    http.get('/api/cameras/telas', () => HttpResponse.json({ telas: [] }))
  )
})

describe('Agente de portaria', () => {
  it('o menu só tem Câmeras e Meu perfil', () => {
    expect(getVisibleNavItems('Portaria').map((i) => i.to)).toEqual(['/cameras', '/perfil'])
  })

  it.each(['/', '/stock', '/users', '/colaboradores'])('em %s cai nas câmeras', async (rota) => {
    renderEm(rota)
    expect(await screen.findByRole('list', { name: 'Grade de câmeras' })).toBeInTheDocument()
  })

  it('vê a câmera sozinha sem o botão de som', async () => {
    renderEm('/cameras')
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    fireEvent.click(screen.getAllByRole('checkbox')[0])
    fireEvent.click(within(grade).getByTestId('quadro-cam_10_0_5_9'))
    await waitFor(() => expect([...videos.porUrl.keys()].some((u) => u.includes('_hd&'))).toBe(true))
    act(() =>
      videos.porUrl.forEach(({ eventos }) => {
        eventos.audio?.(true)
        eventos.aoVivo?.()
      })
    )
    expect(screen.queryByRole('button', { name: /som/i })).not.toBeInTheDocument()
  })

  it('não renomeia câmeras', async () => {
    renderEm('/cameras')
    await screen.findByRole('list', { name: 'Grade de câmeras' })
    expect(screen.queryByRole('button', { name: /Renomear/ })).not.toBeInTheDocument()
  })
})
