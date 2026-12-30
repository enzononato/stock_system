import { beforeEach, describe, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { act, fireEvent, screen, waitFor, within } from '@testing-library/react'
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

const cameras = [
  { id: 'cam_10_0_5_9', nome: 'Portaria externo', grupo: 'Portaria' },
  { id: 'cam_10_0_5_210', nome: 'Portaria interno', grupo: 'Portaria' },
  { id: 'cam_10_0_5_211', nome: 'Portão de carga', grupo: 'Portaria' },
  { id: 'cam_10_0_5_133', nome: 'G1C02', grupo: 'G1' },
  { id: 'cam_10_0_5_134', nome: 'G1C03', grupo: 'G1' },
  { id: 'cam_10_0_5_135', nome: 'G1C04', grupo: 'G1' },
]

let telas: unknown[] = []
let corpos: { metodo: string; url: string; corpo: unknown }[] = []

function renderRota() {
  return renderWithClient(
    <ThemeProvider>
      <MemoryRouter initialEntries={['/cameras']}>
        <App />
      </MemoryRouter>
    </ThemeProvider>
  )
}

function urlsLeves() {
  return videos.urls.filter((u) => !u.includes('_hd&'))
}

beforeEach(() => {
  role = 'Técnico'
  telas = []
  corpos = []
  localStorage.clear()
  videos.urls = []
  videos.parar = []
  videos.porUrl.clear()
  server.use(
    http.get('/api/cameras', () => HttpResponse.json({ cameras })),
    http.post('/api/cameras/passe', () => HttpResponse.json({ passe: 'passe-teste', validade_segundos: 60 })),
    http.get('/api/cameras/telas', () => HttpResponse.json({ telas })),
    http.post('/api/cameras/telas', async ({ request }) => {
      const corpo = (await request.json()) as Record<string, unknown>
      corpos.push({ metodo: 'POST', url: request.url, corpo })
      return HttpResponse.json({ id: 50, atualizado_em: '2026-12-24T10:00:00', ...corpo }, { status: 201 })
    }),
    http.put('/api/cameras/telas/:id', async ({ request }) => {
      const corpo = (await request.json()) as Record<string, unknown>
      corpos.push({ metodo: 'PUT', url: request.url, corpo })
      return HttpResponse.json({ id: 7, atualizado_em: '2026-12-24T10:00:00', ...corpo })
    })
  )
})

describe('Central de câmeras (/cameras)', () => {
  it('começa com as câmeras da primeira cidade, um quadro para cada, com a imagem leve', async () => {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    expect(within(grade).getAllByRole('listitem')).toHaveLength(3)
    expect(within(grade).getByText('Portaria externo')).toBeInTheDocument()
    expect(within(grade).getByText('Portão de carga')).toBeInTheDocument()
    await waitFor(() => expect(videos.urls).toHaveLength(3))
    expect(videos.urls[0]).toMatch(/\/api\/cameras\/ws\?src=cam_10_0_5_9&passe=passe-teste$/)
  })

  it('a grade tem sempre a quantidade de câmeras marcadas, sem reabrir as que já estavam', async () => {
    renderRota()
    await waitFor(() => expect(videos.urls).toHaveLength(3))
    const quadros = () => within(screen.getByRole('list', { name: 'Grade de câmeras' })).getAllByRole('listitem')
    await userEvent.click(screen.getByRole('checkbox', { name: 'G1C02' }))
    expect(quadros()).toHaveLength(4)
    await userEvent.click(screen.getByRole('checkbox', { name: 'G1C03' }))
    expect(quadros()).toHaveLength(5)
    await waitFor(() => expect(urlsLeves()).toHaveLength(5))
    videos.parar.forEach((parar) => expect(parar).not.toHaveBeenCalled())

    await userEvent.click(screen.getByRole('checkbox', { name: 'Portaria externo' }))
    expect(quadros()).toHaveLength(4)
    expect(videos.parar[0]).toHaveBeenCalled()
    expect(screen.queryByText('Quadro vazio')).not.toBeInTheDocument()
    expect(screen.queryByRole('button', { name: /^Dividir em/ })).not.toBeInTheDocument()
  })

  it('mostra até 32 câmeras de uma vez', async () => {
    const muitas = Array.from({ length: 33 }, (_, i) => ({
      id: `cam_10_0_6_${i + 1}`,
      nome: `Câmera ${i + 1}`,
      grupo: 'Juazeiro',
    }))
    telas = [
      { id: 7, nome: 'Tudo', divisao: 32, cameras: muitas.slice(0, 32).map((c) => c.id), atualizado_em: '' },
    ]
    localStorage.setItem('cameras.ultimaTela.1', '7')
    server.use(http.get('/api/cameras', () => HttpResponse.json({ cameras: muitas })))
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    await waitFor(() => expect(within(grade).getAllByRole('listitem')).toHaveLength(32))
    expect(screen.getByText(/32 de 32 câmeras na tela/)).toBeInTheDocument()
    expect(screen.getByRole('checkbox', { name: 'Câmera 33' })).toBeDisabled()
  })

  it('sem nenhuma câmera marcada, pede para escolher', async () => {
    renderRota()
    await screen.findByRole('list', { name: 'Grade de câmeras' })
    for (const nome of ['Portaria externo', 'Portaria interno', 'Portão de carga']) {
      await userEvent.click(screen.getByRole('checkbox', { name: nome }))
    }
    expect(screen.getByText('Marque as câmeras que quer ver.')).toBeInTheDocument()
    expect(screen.queryByRole('list', { name: 'Grade de câmeras' })).not.toBeInTheDocument()
  })

  it('a busca filtra a lista de câmeras', async () => {
    renderRota()
    await screen.findByRole('list', { name: 'Grade de câmeras' })
    await userEvent.type(screen.getByRole('searchbox', { name: 'Buscar câmera' }), 'portao')
    expect(screen.getByRole('checkbox', { name: 'Portão de carga' })).toBeInTheDocument()
    expect(screen.queryByRole('checkbox', { name: 'G1C02' })).not.toBeInTheDocument()
  })

  it('salva a tela com nome e câmeras', async () => {
    renderRota()
    await screen.findByRole('list', { name: 'Grade de câmeras' })
    await userEvent.click(screen.getByRole('button', { name: 'Salvar tela' }))
    const dialogo = await screen.findByRole('dialog', { name: 'Salvar tela' })
    await userEvent.type(within(dialogo).getByLabelText('Nome da tela'), 'Portaria Juazeiro')
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Salvar' }))
    await waitFor(() => expect(corpos).toHaveLength(1))
    expect(corpos[0]).toMatchObject({
      metodo: 'POST',
      corpo: {
        nome: 'Portaria Juazeiro',
        divisao: 3,
        cameras: ['cam_10_0_5_9', 'cam_10_0_5_210', 'cam_10_0_5_211'],
      },
    })
    expect(localStorage.getItem('cameras.ultimaTela.1')).toBe('50')
  })

  it('abre a última tela usada e ignora câmera que não existe mais', async () => {
    telas = [{ id: 7, nome: 'Galpão', divisao: 4, cameras: ['cam_10_0_5_133', 'cam_10_0_5_250'], atualizado_em: '' }]
    localStorage.setItem('cameras.ultimaTela.1', '7')
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    await waitFor(() => expect(within(grade).getByText('G1C02')).toBeInTheDocument())
    expect(within(grade).getAllByRole('listitem')).toHaveLength(1)
    expect(within(grade).queryByText('Portaria externo')).not.toBeInTheDocument()
    expect(screen.getByRole('button', { name: 'Apagar tela' })).toBeInTheDocument()
  })

  it('salvar com o mesmo nome atualiza a tela aberta', async () => {
    telas = [{ id: 7, nome: 'Galpão', divisao: 4, cameras: ['cam_10_0_5_133'], atualizado_em: '' }]
    localStorage.setItem('cameras.ultimaTela.1', '7')
    renderRota()
    await waitFor(() => expect(screen.getByRole('button', { name: 'Apagar tela' })).toBeInTheDocument())
    await userEvent.click(screen.getByRole('checkbox', { name: 'G1C03' }))
    await userEvent.click(screen.getByRole('button', { name: 'Salvar tela' }))
    const dialogo = await screen.findByRole('dialog', { name: 'Salvar tela' })
    expect(within(dialogo).getByLabelText('Nome da tela')).toHaveValue('Galpão')
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Salvar' }))
    await waitFor(() => expect(corpos).toHaveLength(1))
    expect(corpos[0].metodo).toBe('PUT')
    expect(corpos[0].url).toMatch(/\/api\/cameras\/telas\/7$/)
    expect(corpos[0].corpo).toMatchObject({ cameras: ['cam_10_0_5_133', 'cam_10_0_5_134'] })
  })

  it('dois cliques mostram só a câmera, com a imagem principal, e Esc volta', async () => {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    fireEvent.doubleClick(within(grade).getByTestId('quadro-cam_10_0_5_9'))
    await waitFor(() => expect(videos.urls.some((u) => u.includes('src=cam_10_0_5_9_hd&'))).toBe(true))
    expect(screen.queryByRole('list', { name: 'Grade de câmeras' })).not.toBeInTheDocument()
    fireEvent.keyDown(document, { key: 'Escape' })
    expect(await screen.findByRole('list', { name: 'Grade de câmeras' })).toBeInTheDocument()
  })

  async function abrirSozinha() {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    fireEvent.doubleClick(within(grade).getByTestId('quadro-cam_10_0_5_9'))
    let hd!: { video: HTMLVideoElement; eventos: EventosFalsos }
    await waitFor(() => {
      const url = videos.urls.find((u) => u.includes('src=cam_10_0_5_9_hd&'))
      expect(url).toBeDefined()
      hd = videos.porUrl.get(url!)!
    })
    return hd
  }

  it('com a câmera sozinha, o som começa desligado e liga com um clique', async () => {
    const hd = await abrirSozinha()
    act(() => {
      hd.eventos.audio?.(true)
      hd.eventos.aoVivo?.()
    })
    expect(hd.video.muted).toBe(true)
    await userEvent.click(screen.getByRole('button', { name: 'Ativar som' }))
    expect(hd.video.muted).toBe(false)
    await userEvent.click(screen.getByRole('button', { name: 'Desativar som' }))
    expect(hd.video.muted).toBe(true)
  })

  it('avisa quando a câmera não envia som', async () => {
    const hd = await abrirSozinha()
    act(() => {
      hd.eventos.audio?.(false)
      hd.eventos.aoVivo?.()
    })
    expect(screen.getByRole('button', { name: 'Esta câmera não envia som' })).toBeDisabled()
  })

  it('a grade não tem botão de som', async () => {
    renderRota()
    await waitFor(() => expect(videos.urls).toHaveLength(3))
    act(() =>
      videos.porUrl.forEach(({ eventos }) => {
        eventos.audio?.(true)
        eventos.aoVivo?.()
      })
    )
    expect(screen.queryByRole('button', { name: /som/i })).not.toBeInTheDocument()
  })

  it('a roda do mouse dá zoom e o botão volta ao normal', async () => {
    renderRota()
    const quadro = await screen.findByTestId('quadro-cam_10_0_5_9')
    fireEvent.wheel(quadro, { deltaY: -100 })
    const voltar = await screen.findByRole('button', { name: 'Voltar Portaria externo ao normal' })
    expect(voltar).toHaveTextContent('1,2×')
    await userEvent.click(voltar)
    expect(screen.queryByRole('button', { name: 'Voltar Portaria externo ao normal' })).not.toBeInTheDocument()
  })

  it('câmera não liberada para o porteiro avisa e não fica tentando de novo', async () => {
    renderRota()
    await waitFor(() => expect(videos.urls).toHaveLength(3))
    const primeira = videos.porUrl.get(videos.urls[0])!
    act(() => primeira.eventos.erro?.(4403))
    expect(await screen.findByText('Câmera não liberada para você.')).toBeInTheDocument()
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
