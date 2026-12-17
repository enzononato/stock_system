import { beforeEach, describe, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { act, screen, waitFor, within } from '@testing-library/react'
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

interface EventosFalsos {
  aoVivo?: () => void
  erro?: (codigo: number) => void
  audio?: (tem: boolean) => void
}
const videos = vi.hoisted(() => ({
  urls: [] as string[],
  parar: [] as ReturnType<typeof vi.fn>[],
  porUrl: new Map<string, { video: HTMLVideoElement; eventos: EventosFalsos }>(),
}))
vi.mock('@/features/cameras/mse', () => ({
  CODIGO_SEM_SINAL: 4404,
  suportaVideo: () => true,
  iniciarVideo: (video: HTMLVideoElement, url: string, eventos: EventosFalsos) => {
    videos.urls.push(url)
    videos.porUrl.set(url, { video, eventos })
    const parar = vi.fn()
    videos.parar.push(parar)
    return parar
  },
}))

interface EventosFalaFalsos {
  falando: () => void
  erro: (motivo: 'microfone' | 'conexao') => void
}
const falas = vi.hoisted(() => ({
  chamadas: [] as { url: string; eventos: EventosFalaFalsos; parar: ReturnType<typeof vi.fn> }[],
}))
vi.mock('@/features/cameras/fala', () => ({
  suportaFala: () => true,
  iniciarFala: (url: string, eventos: EventosFalaFalsos) => {
    const parar = vi.fn()
    falas.chamadas.push({ url, eventos, parar })
    return parar
  },
}))

const cameras = [
  { id: 'cam_10_0_5_9', nome: 'Portaria externo', grupo: 'Portaria', fala: true },
  { id: 'cam_10_0_5_210', nome: 'Portaria interno', grupo: 'Portaria', fala: false },
  { id: 'cam_10_0_5_133', nome: 'G1C02', grupo: 'G1', fala: false },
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
  videos.porUrl.clear()
  falas.chamadas = []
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

  async function abrirAmpliada(nome = 'Portaria externo', id = 'cam_10_0_5_9') {
    renderRota()
    await userEvent.click(await screen.findByRole('button', { name: `Ampliar ${nome}` }))
    const dialogo = await screen.findByRole('dialog', { name: nome })
    let hd!: { video: HTMLVideoElement; eventos: EventosFalsos }
    await waitFor(() => {
      const url = videos.urls.find((u) => u.includes(`src=${id}_hd&`))
      expect(url).toBeDefined()
      hd = videos.porUrl.get(url!)!
    })
    return { dialogo, hd }
  }

  it('na câmera com alto-falante, o botão Falar liga e desliga o microfone', async () => {
    const { dialogo, hd } = await abrirAmpliada()
    act(() => {
      hd.eventos.audio?.(true)
      hd.eventos.aoVivo?.()
    })
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Falar' }))
    await waitFor(() => expect(falas.chamadas).toHaveLength(1))
    expect(falas.chamadas[0].url).toMatch(/\/api\/cameras\/ws\?src=cam_10_0_5_9_hd&passe=passe-teste$/)
    expect(within(dialogo).getByRole('button', { name: 'Conectando microfone…' })).toBeInTheDocument()
    act(() => falas.chamadas[0].eventos.falando())
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Parar de falar' }))
    expect(falas.chamadas[0].parar).toHaveBeenCalled()
    expect(within(dialogo).getByRole('button', { name: 'Falar' })).toBeInTheDocument()
  })

  it('explica quando o microfone não foi liberado', async () => {
    const { dialogo, hd } = await abrirAmpliada()
    act(() => hd.eventos.aoVivo?.())
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Falar' }))
    await waitFor(() => expect(falas.chamadas).toHaveLength(1))
    act(() => falas.chamadas[0].eventos.erro('microfone'))
    expect(within(dialogo).getByText(/Libere o microfone/)).toBeInTheDocument()
    expect(within(dialogo).getByRole('button', { name: 'Falar' })).toBeInTheDocument()
  })

  it('fechar a câmera ampliada para de falar', async () => {
    const { dialogo, hd } = await abrirAmpliada()
    act(() => hd.eventos.aoVivo?.())
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Falar' }))
    await waitFor(() => expect(falas.chamadas).toHaveLength(1))
    await userEvent.keyboard('{Escape}')
    await waitFor(() => expect(falas.chamadas[0].parar).toHaveBeenCalled())
  })

  it('câmera sem alto-falante não tem botão Falar', async () => {
    const { dialogo, hd } = await abrirAmpliada('Portaria interno', 'cam_10_0_5_210')
    act(() => hd.eventos.aoVivo?.())
    expect(within(dialogo).queryByRole('button', { name: 'Falar' })).not.toBeInTheDocument()
  })

  it('na câmera ampliada, o som começa desligado e liga com um clique', async () => {
    const { dialogo, hd } = await abrirAmpliada()
    act(() => {
      hd.eventos.audio?.(true)
      hd.eventos.aoVivo?.()
    })
    expect(hd.video.muted).toBe(true)
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Ativar som' }))
    expect(hd.video.muted).toBe(false)
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Desativar som' }))
    expect(hd.video.muted).toBe(true)
  })

  it('avisa quando a câmera não envia som', async () => {
    const { dialogo, hd } = await abrirAmpliada()
    act(() => {
      hd.eventos.audio?.(false)
      hd.eventos.aoVivo?.()
    })
    expect(within(dialogo).getByRole('button', { name: 'Esta câmera não envia som' })).toBeDisabled()
  })

  it('a grade não tem botão de som', async () => {
    renderRota()
    await waitFor(() => expect(videos.urls).toHaveLength(2))
    act(() => videos.porUrl.forEach(({ eventos }) => {
      eventos.audio?.(true)
      eventos.aoVivo?.()
    }))
    expect(screen.queryByRole('button', { name: /som/i })).not.toBeInTheDocument()
    expect(screen.queryByRole('button', { name: 'Falar' })).not.toBeInTheDocument()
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
