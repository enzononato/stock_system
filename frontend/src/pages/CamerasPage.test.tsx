import { beforeEach, describe, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { MemoryRouter } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import App from '@/App'
import { ThemeProvider } from '@/lib/theme'

let role = 'Técnico'
vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({
    user: { id: 1, username: 'teste', role },
    isLoading: false,
    login: vi.fn(),
    logout: vi.fn(),
    hasRole: (...roles: string[]) => roles.includes(role),
  }),
}))

const videos = vi.hoisted(() => ({ urls: [] as string[], parar: [] as ReturnType<typeof vi.fn>[] }))
vi.mock('@/features/cameras/mse', () => ({
  suportaVideo: () => true,
  iniciarVideo: (_video: HTMLVideoElement, url: string) => {
    videos.urls.push(url)
    const parar = vi.fn()
    videos.parar.push(parar)
    return parar
  },
}))

const cameras = [
  { id: 'cam_10_0_5_9', nome: 'Portaria externo', grupo: 'Portaria' },
  { id: 'cam_10_0_5_210', nome: 'Portaria interno', grupo: 'Portaria' },
  { id: 'cam_10_0_5_133', nome: 'G1C02', grupo: 'G1' },
]

function renderRota() {
  return renderWithClient(
    <ThemeProvider>
      <MemoryRouter initialEntries={['/cameras']}>
        <App />
      </MemoryRouter>
    </ThemeProvider>
  )
}

beforeEach(() => {
  role = 'Técnico'
  videos.urls = []
  videos.parar = []
  server.use(
    http.get('/api/cameras', () => HttpResponse.json({ cameras })),
    http.post('/api/cameras/passe', () => HttpResponse.json({ passe: 'passe-teste', validade_segundos: 60 }))
  )
})

describe('CamerasPage (/cameras)', () => {
  it('mostra as câmeras do primeiro grupo e abre a imagem leve de cada uma', async () => {
    renderRota()
    expect(await screen.findByRole('tab', { name: 'Portaria (2)' })).toHaveAttribute('aria-selected', 'true')
    expect(screen.getByRole('tab', { name: 'G1 (1)' })).toBeInTheDocument()
    const grade = screen.getByRole('list', { name: 'Câmeras do grupo Portaria' })
    expect(within(grade).getByText('Portaria externo')).toBeInTheDocument()
    expect(within(grade).getByText('Portaria interno')).toBeInTheDocument()
    expect(within(grade).queryByText('G1C02')).not.toBeInTheDocument()
    await waitFor(() => expect(videos.urls).toHaveLength(2))
    expect(videos.urls[0]).toMatch(/\/api\/cameras\/ws\?src=cam_10_0_5_9&passe=passe-teste$/)
  })

  it('troca de grupo e para os vídeos do grupo anterior', async () => {
    renderRota()
    await waitFor(() => expect(videos.urls).toHaveLength(2))
    await userEvent.click(screen.getByRole('tab', { name: 'G1 (1)' }))
    expect(await screen.findByText('G1C02')).toBeInTheDocument()
    expect(screen.queryByText('Portaria externo')).not.toBeInTheDocument()
    await waitFor(() => expect(videos.urls).toHaveLength(3))
    expect(videos.parar[0]).toHaveBeenCalled()
    expect(videos.parar[1]).toHaveBeenCalled()
  })

  it('clicar numa câmera abre a imagem principal em tela grande', async () => {
    renderRota()
    await userEvent.click(await screen.findByRole('button', { name: 'Ampliar Portaria externo' }))
    const dialogo = await screen.findByRole('dialog', { name: 'Portaria externo' })
    expect(dialogo).toBeInTheDocument()
    await waitFor(() => expect(videos.urls.some((u) => u.includes('src=cam_10_0_5_9_hd&'))).toBe(true))
  })

  it('explica quando o computador das câmeras não responde', async () => {
    server.use(
      http.get('/api/cameras', () =>
        HttpResponse.json(
          { detail: 'Não foi possível falar com o computador das câmeras. Confira se ele está ligado e conectado e tente de novo.' },
          { status: 503 }
        )
      )
    )
    renderRota()
    expect(await screen.findByText(/computador das câmeras/)).toBeInTheDocument()
  })

  it('Jovem Aprendiz não acessa', async () => {
    role = 'Jovem Aprendiz'
    renderRota()
    expect(await screen.findByText(/acesso restrito/i)).toBeInTheDocument()
    expect(videos.urls).toHaveLength(0)
  })
})
