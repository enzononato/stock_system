import { beforeEach, describe, expect, it, vi } from 'vitest'
import { http, HttpResponse } from 'msw'
import { act, fireEvent, screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { MemoryRouter } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import App from '@/App'
// A tela é baixada na hora: aqui ela já vem pronta, para o primeiro teste não esperar.
import '@/pages/CamerasPage'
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

/** Abre a página já com as três câmeras da portaria numa tela salva; `vazia` abre como na primeira visita. */
function renderRota({ vazia = false } = {}) {
  if (!vazia && telas.length === 0) {
    telas = [{ id: 9, nome: 'Portaria', divisao: 4, cameras: cameras.slice(0, 3).map((c) => c.id), atualizado_em: '' }]
    localStorage.setItem('cameras.ultimaTela.1', '9')
  }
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

let rede: unknown[] = []
const naRede = (id: string, ip: string, situacao: string, nome = 'Camera') => ({
  id, nome, tipo: 'Cameras', local: 'JUAZEIRO', ip, situacao, latencia_ms: null, problemas: 0,
})

beforeEach(() => {
  role = 'Técnico'
  rede = []
  telas = []
  corpos = []
  localStorage.clear()
  videos.urls = []
  videos.parar = []
  videos.porUrl.clear()
  server.use(
    http.get('/api/cameras', () => HttpResponse.json({ cameras })),
    http.get('/api/zabbix/resumo', () => HttpResponse.json({ lido_em: '2026-12-25T10:00:00-03:00', problemas: [], equipamentos: rede })),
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
  it('começa sem nenhuma câmera: quem marca é a pessoa', async () => {
    renderRota({ vazia: true })
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    expect(within(grade).getAllByText('Quadro vazio')).toHaveLength(1)
    expect(screen.getByText('Marque na lista as câmeras que quer ver.')).toBeInTheDocument()
    for (const caixa of screen.getAllByRole('checkbox')) expect(caixa).not.toBeChecked()
    expect(screen.queryByRole('button', { name: /^Completar/ })).not.toBeInTheDocument()
    expect(videos.urls).toHaveLength(0)

    await userEvent.click(screen.getByRole('checkbox', { name: 'G1C03' }))
    expect(within(grade).getByText('G1C03')).toBeInTheDocument()
    expect(within(grade).getAllByRole('listitem')).toHaveLength(1)
    expect(screen.queryByText('Marque na lista as câmeras que quer ver.')).not.toBeInTheDocument()
  })

  it('bolinha verde para online e vermelha para offline, na lista e no quadro', async () => {
    rede = [naRede('1', '10.0.5.9', 'no_ar'), naRede('2', '10.0.5.133', 'fora')]
    renderRota()
    const lista = await screen.findByRole('complementary', { name: 'Escolher câmeras' })
    const linha = (nome: string) => within(lista).getByText(nome).closest('div')!
    expect(await within(linha('Portaria externo')).findByText('Online')).toBeInTheDocument()
    expect(within(linha('G1C02')).getByText('Offline')).toBeInTheDocument()
    // Nem o Zabbix nem o vídeo dizem: a tela não inventa.
    expect(within(linha('G1C03')).getByText('Sem informação')).toBeInTheDocument()
    expect(within(lista).getByText('1 online, 1 offline')).toBeInTheDocument()
    expect(within(screen.getByTestId('quadro-cam_10_0_5_9')).getByText('Online')).toBeInTheDocument()
  })

  it('o vídeo manda na bolinha: ao vivo é online, sem sinal é offline', async () => {
    rede = [naRede('1', '10.0.5.9', 'fora')]
    renderRota()
    await waitFor(() => expect(videos.urls).toHaveLength(3))
    const eventos = (id: string) => videos.porUrl.get(videos.urls.find((u) => u.includes(`src=${id}&`))!)!.eventos
    act(() => {
      eventos('cam_10_0_5_9').aoVivo?.()
      eventos('cam_10_0_5_210').erro?.(4404)
      eventos('cam_10_0_5_211').erro?.(4503)
    })
    const quadro = (id: string) => within(screen.getByTestId(`quadro-${id}`))
    expect(quadro('cam_10_0_5_9').getByText('Online')).toBeInTheDocument()
    expect(quadro('cam_10_0_5_210').getByText('Offline')).toBeInTheDocument()
    // A ponte caiu: não é culpa da câmera.
    expect(quadro('cam_10_0_5_211').getByText('Sem informação')).toBeInTheDocument()
  })

  it('abre a tela salva em 4 quadros, com a imagem leve', async () => {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    expect(within(grade).getAllByRole('listitem')).toHaveLength(4)
    expect(within(grade).getByText('Portaria externo')).toBeInTheDocument()
    expect(within(grade).getByText('Portão de carga')).toBeInTheDocument()
    expect(within(grade).getByText('Quadro vazio')).toBeInTheDocument()
    expect(screen.getByRole('button', { name: 'Mostrar 4 câmeras' })).toHaveAttribute('aria-pressed', 'true')
    await waitFor(() => expect(videos.urls).toHaveLength(3))
    expect(videos.urls[0]).toMatch(/\/api\/cameras\/ws\?src=cam_10_0_5_9&passe=passe-teste$/)
  })

  it('"Todas" tem sempre um quadro por câmera marcada, sem reabrir as que já estavam', async () => {
    renderRota()
    await waitFor(() => expect(videos.urls).toHaveLength(3))
    await userEvent.click(screen.getByRole('button', { name: 'Mostrar todas as marcadas' }))
    const quadros = () => within(screen.getByRole('list', { name: 'Grade de câmeras' })).getAllByRole('listitem')
    expect(quadros()).toHaveLength(3)
    await userEvent.click(screen.getByRole('checkbox', { name: 'G1C02' }))
    expect(quadros()).toHaveLength(4)
    await userEvent.click(screen.getByRole('checkbox', { name: 'G1C03' }))
    expect(quadros()).toHaveLength(5)
    expect(screen.queryByText('Quadro vazio')).not.toBeInTheDocument()
    await waitFor(() => expect(urlsLeves()).toHaveLength(5))

    await userEvent.click(screen.getByRole('checkbox', { name: 'Portaria externo' }))
    expect(quadros()).toHaveLength(4)
    expect(videos.parar[0]).toHaveBeenCalled()
  })

  it('a divisão pode ser trocada na mão', async () => {
    renderRota()
    await screen.findByRole('list', { name: 'Grade de câmeras' })
    await userEvent.click(screen.getByRole('button', { name: 'Mostrar 16 câmeras' }))
    expect(within(screen.getByRole('list', { name: 'Grade de câmeras' })).getAllByRole('listitem')).toHaveLength(16)
  })

  it('com menos quadros do que câmeras, mostra uma página por vez', async () => {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    await userEvent.click(screen.getByRole('button', { name: 'Mostrar 1 câmera' }))
    expect(within(grade).getAllByRole('listitem')).toHaveLength(1)
    expect(within(grade).getByText('Portaria externo')).toBeInTheDocument()
    expect(screen.getByText('Página 1 de 3')).toBeInTheDocument()
    await userEvent.click(screen.getByRole('button', { name: 'Próxima página' }))
    expect(within(grade).getByText('Portaria interno')).toBeInTheDocument()
    expect(within(grade).queryByText('Portaria externo')).not.toBeInTheDocument()
  })

  it('marcar uma câmera não diminui a quantidade de quadros escolhida', async () => {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    await userEvent.click(screen.getByRole('button', { name: 'Mostrar 32 câmeras' }))
    await userEvent.click(screen.getByRole('checkbox', { name: 'G1C02' }))
    expect(within(grade).getAllByRole('listitem')).toHaveLength(32)
  })

  function nomesNaGrade() {
    return within(screen.getByRole('list', { name: 'Grade de câmeras' }))
      .getAllByRole('listitem')
      .map((q) => cameras.find((c) => within(q).queryByText(c.nome))?.nome ?? null)
  }

  it('arrastar uma câmera sobre outra troca as duas de lugar', async () => {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    const quadro = within(grade).getByTestId('quadro-cam_10_0_5_9')
    expect(quadro).toHaveAttribute('draggable', 'true')
    const dataTransfer = { setData: vi.fn(), getData: () => 'cam_10_0_5_9', types: ['text/x-camera'], effectAllowed: '' }
    fireEvent.dragStart(quadro, { dataTransfer })
    expect(dataTransfer.setData).toHaveBeenCalledWith('text/x-camera', 'cam_10_0_5_9')
    fireEvent.drop(within(grade).getAllByRole('listitem')[2], { dataTransfer })
    expect(nomesNaGrade()).toEqual(['Portão de carga', 'Portaria interno', 'Portaria externo', null])
  })

  it('com zoom, arrastar move a imagem, e não a câmera', async () => {
    renderRota()
    const quadro = await screen.findByTestId('quadro-cam_10_0_5_9')
    fireEvent.wheel(quadro, { deltaY: -100, ctrlKey: true })
    expect(quadro).toHaveAttribute('draggable', 'false')
  })

  it('sem arrastar: "Mudar de lugar" e um clique no novo quadro', async () => {
    renderRota()
    await screen.findByRole('list', { name: 'Grade de câmeras' })
    await userEvent.click(screen.getByRole('button', { name: 'Mudar Portaria externo de lugar' }))
    expect(screen.getByRole('status')).toHaveTextContent('Clique no novo lugar de Portaria externo')
    await userEvent.click(screen.getByRole('button', { name: 'Colocar no quadro 2' }))
    expect(nomesNaGrade()).toEqual(['Portaria interno', 'Portaria externo', 'Portão de carga', null])
    expect(screen.queryByRole('button', { name: /^Colocar no quadro/ })).not.toBeInTheDocument()
    // Esc desiste sem mudar nada.
    await userEvent.click(screen.getByRole('button', { name: 'Mudar Portaria externo de lugar' }))
    fireEvent.keyDown(document, { key: 'Escape' })
    expect(screen.queryByRole('button', { name: /^Colocar no quadro/ })).not.toBeInTheDocument()
  })

  it('puxar uma câmera da lista para um quadro troca a imagem dele', async () => {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    const dataTransfer = { setData: vi.fn(), getData: () => 'cam_10_0_5_133', types: ['text/x-camera'], effectAllowed: '' }
    fireEvent.dragStart(screen.getByText('G1C02'), { dataTransfer })
    expect(dataTransfer.setData).toHaveBeenCalledWith('text/x-camera', 'cam_10_0_5_133')
    fireEvent.drop(within(grade).getAllByRole('listitem')[0], { dataTransfer })
    expect(within(grade).getByText('G1C02')).toBeInTheDocument()
    expect(within(grade).queryByText('Portaria externo')).not.toBeInTheDocument()
  })

  it('a busca filtra a lista de câmeras', async () => {
    renderRota()
    await screen.findByRole('list', { name: 'Grade de câmeras' })
    await userEvent.type(screen.getByRole('searchbox', { name: 'Buscar câmera' }), 'portao')
    expect(screen.getByRole('checkbox', { name: 'Portão de carga' })).toBeInTheDocument()
    expect(screen.queryByRole('checkbox', { name: 'G1C02' })).not.toBeInTheDocument()
  })

  it('salva a tela com nome, divisão e câmeras', async () => {
    renderRota({ vazia: true })
    await screen.findByRole('list', { name: 'Grade de câmeras' })
    for (const c of cameras.slice(0, 3)) await userEvent.click(screen.getByRole('checkbox', { name: c.nome }))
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
    expect(within(grade).getAllByText('Quadro vazio')).toHaveLength(3)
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

  it('um clique mostra só a câmera, com a imagem principal, e Esc volta', async () => {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    fireEvent.click(within(grade).getByTestId('quadro-cam_10_0_5_9'))
    await waitFor(() => expect(videos.urls.some((u) => u.includes('src=cam_10_0_5_9_hd&'))).toBe(true))
    expect(screen.queryByRole('list', { name: 'Grade de câmeras' })).not.toBeInTheDocument()
    fireEvent.keyDown(document, { key: 'Escape' })
    expect(await screen.findByRole('list', { name: 'Grade de câmeras' })).toBeInTheDocument()
  })

  async function abrirSozinha() {
    renderRota()
    const grade = await screen.findByRole('list', { name: 'Grade de câmeras' })
    fireEvent.click(within(grade).getByTestId('quadro-cam_10_0_5_9'))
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

  it('Ctrl com a roda do mouse dá zoom e o botão volta ao normal', async () => {
    renderRota()
    const quadro = await screen.findByTestId('quadro-cam_10_0_5_9')
    fireEvent.wheel(quadro, { deltaY: -100, ctrlKey: true })
    const voltar = await screen.findByRole('button', { name: 'Voltar Portaria externo ao normal' })
    expect(voltar).toHaveTextContent('1,2×')
    await userEvent.click(voltar)
    expect(screen.queryByRole('button', { name: 'Voltar Portaria externo ao normal' })).not.toBeInTheDocument()
  })

  it('a grade vai até 32 quadros', async () => {
    renderRota()
    const grade = await screen.findByLabelText('Grade de câmeras')
    fireEvent.click(screen.getByLabelText('Mostrar 32 câmeras'))
    expect(grade.children).toHaveLength(32)
  })

  it('a lista da esquerda expande qualquer câmera, mesmo fora da tela', async () => {
    renderRota()
    await userEvent.click(await screen.findByRole('button', { name: 'Abrir G1C02' }))
    expect(screen.getByTestId('quadro-cam_10_0_5_133_hd')).toBeInTheDocument()
    expect(screen.getByRole('checkbox', { name: 'G1C02' })).toBeInTheDocument()
    await userEvent.click(screen.getByRole('button', { name: 'Voltar à grade' }))
    expect(within(screen.getByRole('list', { name: 'Grade de câmeras' })).queryByText('G1C02')).not.toBeInTheDocument()
  })

  it('com a câmera aberta, passa para a próxima e para a anterior', async () => {
    renderRota()
    fireEvent.click(await screen.findByTestId('quadro-cam_10_0_5_9'))
    await userEvent.click(screen.getByRole('button', { name: 'Próxima câmera' }))
    expect(screen.getByTestId('quadro-cam_10_0_5_210_hd')).toBeInTheDocument()
    fireEvent.keyDown(document, { key: 'ArrowLeft' })
    expect(await screen.findByTestId('quadro-cam_10_0_5_9_hd')).toBeInTheDocument()
  })

  it('esconde e mostra a lista de câmeras', async () => {
    renderRota()
    await screen.findByRole('list', { name: 'Grade de câmeras' })
    await userEvent.click(screen.getByRole('button', { name: 'Esconder lista' }))
    expect(screen.queryByRole('searchbox', { name: 'Buscar câmera' })).not.toBeInTheDocument()
    await userEvent.click(screen.getByRole('button', { name: 'Mostrar lista' }))
    expect(screen.getByRole('searchbox', { name: 'Buscar câmera' })).toBeInTheDocument()
  })

  it('renomeia a câmera pela lista e volta ao nome original', async () => {
    let atual: Record<string, unknown> = cameras[0]
    server.use(
      http.get('/api/cameras', () => HttpResponse.json({ cameras: [atual, ...cameras.slice(1)] })),
      http.put('/api/cameras/nomes/:id', async ({ request, params }) => {
        const { nome } = (await request.json()) as { nome: string }
        corpos.push({ metodo: 'PUT', url: request.url, corpo: { nome } })
        atual = nome ? { ...cameras[0], nome, nome_original: cameras[0].nome } : cameras[0]
        return HttpResponse.json({ id: params.id, nome: nome || null })
      })
    )
    renderRota()
    await userEvent.click(await screen.findByRole('button', { name: 'Renomear Portaria externo' }))
    let dialogo = await screen.findByRole('dialog', { name: 'Renomear câmera' })
    const campo = within(dialogo).getByLabelText('Nome da câmera')
    expect(campo).toHaveValue('Portaria externo')
    await userEvent.clear(campo)
    await userEvent.type(campo, 'Rua')
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Salvar' }))
    expect(await screen.findByRole('checkbox', { name: 'Rua' })).toBeInTheDocument()
    expect(corpos[0].url).toMatch(/\/nomes\/cam_10_0_5_9$/)

    await userEvent.click(screen.getByRole('button', { name: 'Renomear Rua' }))
    dialogo = await screen.findByRole('dialog', { name: 'Renomear câmera' })
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Usar o nome original' }))
    expect(await screen.findByRole('checkbox', { name: 'Portaria externo' })).toBeInTheDocument()
    expect(corpos[1].corpo).toEqual({ nome: '' })
  })

  it('câmera não liberada para o porteiro avisa e não fica tentando de novo', async () => {
    renderRota()
    await waitFor(() => expect(videos.urls).toHaveLength(3))
    const primeira = videos.porUrl.get(videos.urls[0])!
    act(() => primeira.eventos.erro?.(4403))
    expect(await screen.findByText('Câmera não liberada para você.')).toBeInTheDocument()
  })

  it('sem o vídeo, ainda dá para marcar e salvar as câmeras que respondem na rede', async () => {
    server.use(
      http.get('/api/cameras', () =>
        HttpResponse.json(
          { detail: 'Não foi possível falar com o computador das câmeras. Confira se ele está ligado e conectado e tente de novo.' },
          { status: 503 }
        )
      )
    )
    server.use(
      http.get('/api/zabbix/resumo', () =>
        HttpResponse.json({
          lido_em: '2026-12-24T10:00:00-03:00',
          problemas: [],
          equipamentos: [
            { id: '1', nome: 'Camera - JUAZEIRO - CAM-DOCA', tipo: 'Cameras', local: 'JUAZEIRO', ip: '10.0.5.9', situacao: 'no_ar', latencia_ms: 1, problemas: 0 },
            { id: '2', nome: 'CAM-PATIO', tipo: 'Cameras', local: 'JUAZEIRO', ip: '10.0.5.10', situacao: 'fora', latencia_ms: null, problemas: 1 },
          ],
        })
      )
    )
    renderRota({ vazia: true })
    expect(await screen.findByText(/Não foi possível falar com o computador das câmeras/)).toBeInTheDocument()
    await userEvent.click(await screen.findByRole('checkbox', { name: 'CAM-DOCA' }))
    await userEvent.click(screen.getByRole('checkbox', { name: 'CAM-PATIO' }))
    const grade = screen.getByRole('list', { name: 'Grade de câmeras' })
    expect(within(grade).getByText('Sem vídeo agora. A câmera responde na rede.')).toBeInTheDocument()
    expect(within(grade).getByText('Sem vídeo agora. A câmera também não responde na rede.')).toBeInTheDocument()
    expect(videos.urls).toHaveLength(0)
    expect(screen.queryByRole('button', { name: /^Renomear/ })).not.toBeInTheDocument()

    await userEvent.click(screen.getByRole('button', { name: 'Salvar tela' }))
    const dialogo = await screen.findByRole('dialog', { name: 'Salvar tela' })
    await userEvent.type(within(dialogo).getByLabelText('Nome da tela'), 'Pátio')
    await userEvent.click(within(dialogo).getByRole('button', { name: 'Salvar' }))
    // O código da câmera é o mesmo da ponte: a tela vale quando o vídeo voltar.
    await waitFor(() => expect(corpos[0]?.corpo).toMatchObject({ cameras: ['cam_10_0_5_9', 'cam_10_0_5_10'] }))
  })

  it('Jovem Aprendiz não acessa', async () => {
    role = 'Jovem Aprendiz'
    renderRota()
    expect(await screen.findByText(/acesso restrito/i)).toBeInTheDocument()
    expect(videos.urls).toHaveLength(0)
  })
})
