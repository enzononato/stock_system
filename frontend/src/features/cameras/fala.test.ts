import { describe, expect, it, vi } from 'vitest'
import { iniciarFala, type DepsFala } from './fala'

class WebSocketFalso {
  static ultimo: WebSocketFalso
  enviados: { type: string; value: string }[] = []
  fechado = false
  readyState = 0
  onopen: (() => void) | null = null
  onmessage: ((e: { data: unknown }) => void) | null = null
  onclose: ((e: { code: number }) => void) | null = null
  constructor(public url: string) {
    WebSocketFalso.ultimo = this
  }
  send(m: string) {
    this.enviados.push(JSON.parse(m))
  }
  close() {
    this.fechado = true
  }
  abrir() {
    this.readyState = 1
    this.onopen?.()
  }
  receber(msg: object) {
    this.onmessage?.({ data: JSON.stringify(msg) })
  }
}

class PeerFalso {
  static ultimo: PeerFalso
  transceivers: { track: unknown; direcao: string }[] = []
  remota: { type: string; sdp: string } | null = null
  candidatos: { candidate: string; sdpMid: string }[] = []
  fechado = false
  connectionState = 'new'
  localDescription: { sdp: string } | null = null
  onicecandidate: ((e: { candidate: { candidate: string } | null }) => void) | null = null
  onconnectionstatechange: (() => void) | null = null
  constructor(public config: unknown) {
    PeerFalso.ultimo = this
  }
  addTransceiver(track: unknown, opcoes: { direction: string }) {
    this.transceivers.push({ track, direcao: opcoes.direction })
  }
  async createOffer() {
    return { type: 'offer', sdp: 'sdp-oferta' }
  }
  async setLocalDescription(d: { sdp: string }) {
    this.localDescription = d
  }
  async setRemoteDescription(d: { type: string; sdp: string }) {
    this.remota = d
  }
  async addIceCandidate(c: { candidate: string; sdpMid: string }) {
    this.candidatos.push(c)
  }
  close() {
    this.fechado = true
  }
  mudarEstado(estado: string) {
    this.connectionState = estado
    this.onconnectionstatechange?.()
  }
}

function montar(microfone: () => Promise<MediaStream>) {
  const trilha = { stop: vi.fn() }
  const deps: DepsFala = {
    WebSocket: WebSocketFalso as unknown as DepsFala['WebSocket'],
    RTCPeerConnection: PeerFalso as unknown as DepsFala['RTCPeerConnection'],
    pedirMicrofone: microfone,
  }
  const eventos = { falando: vi.fn(), erro: vi.fn() }
  return { trilha, deps, eventos }
}

const fluxoComTrilha = (trilha: { stop: () => void }) => () =>
  Promise.resolve({ getAudioTracks: () => [trilha], getTracks: () => [trilha] } as unknown as MediaStream)

const esperar = () => new Promise((r) => setTimeout(r, 0))

describe('iniciarFala', () => {
  it('manda só o microfone (sendonly) e negocia pelo WebSocket da câmera', async () => {
    const { trilha, deps, eventos } = montar(() => Promise.resolve(null as unknown as MediaStream))
    deps.pedirMicrofone = fluxoComTrilha(trilha)
    iniciarFala('wss://site/api/cameras/ws?src=cam_1_2_3_4_hd&passe=p', eventos, deps)
    await esperar()
    const pc = PeerFalso.ultimo
    expect(pc.transceivers).toEqual([{ track: trilha, direcao: 'sendonly' }])
    const ws = WebSocketFalso.ultimo
    expect(ws.url).toContain('src=cam_1_2_3_4_hd')
    ws.abrir()
    await esperar()
    expect(ws.enviados[0]).toEqual({ type: 'webrtc/offer', value: 'sdp-oferta' })

    pc.onicecandidate?.({ candidate: { candidate: 'candidate:1 1 udp 1 10.0.0.2 5000 typ host' } })
    expect(ws.enviados[1]).toEqual({ type: 'webrtc/candidate', value: 'candidate:1 1 udp 1 10.0.0.2 5000 typ host' })

    // Candidato do go2rtc chegando antes da resposta: espera a resposta para aplicar.
    ws.receber({ type: 'webrtc/candidate', value: 'candidate:2 1 tcp 1 72.61.53.20 8555 typ host' })
    await esperar()
    expect(pc.candidatos).toEqual([])
    ws.receber({ type: 'webrtc/answer', value: 'sdp-resposta' })
    await esperar()
    expect(pc.remota).toEqual({ type: 'answer', sdp: 'sdp-resposta' })
    expect(pc.candidatos).toEqual([{ candidate: 'candidate:2 1 tcp 1 72.61.53.20 8555 typ host', sdpMid: '0' }])

    pc.mudarEstado('connected')
    expect(eventos.falando).toHaveBeenCalled()
    expect(eventos.erro).not.toHaveBeenCalled()
  })

  it('avisa quando o microfone não é liberado', async () => {
    const { deps, eventos } = montar(() => Promise.reject(new Error('NotAllowedError')))
    iniciarFala('wss://x', eventos, deps)
    await esperar()
    expect(eventos.erro).toHaveBeenCalledWith('microfone')
  })

  it('avisa quando a câmera recusa a conversa', async () => {
    const { trilha, deps, eventos } = montar(() => Promise.resolve(null as unknown as MediaStream))
    deps.pedirMicrofone = fluxoComTrilha(trilha)
    iniciarFala('wss://x', eventos, deps)
    await esperar()
    WebSocketFalso.ultimo.abrir()
    await esperar()
    WebSocketFalso.ultimo.receber({ type: 'error', value: 'codecs not matched' })
    expect(eventos.erro).toHaveBeenCalledWith('conexao')
  })

  it('avisa quando a voz não consegue chegar (conexão falhou)', async () => {
    const { trilha, deps, eventos } = montar(() => Promise.resolve(null as unknown as MediaStream))
    deps.pedirMicrofone = fluxoComTrilha(trilha)
    iniciarFala('wss://x', eventos, deps)
    await esperar()
    PeerFalso.ultimo.mudarEstado('failed')
    expect(eventos.erro).toHaveBeenCalledWith('conexao')
  })

  it('parar desliga o microfone e fecha tudo', async () => {
    const { trilha, deps, eventos } = montar(() => Promise.resolve(null as unknown as MediaStream))
    deps.pedirMicrofone = fluxoComTrilha(trilha)
    const parar = iniciarFala('wss://x', eventos, deps)
    await esperar()
    parar()
    expect(trilha.stop).toHaveBeenCalled()
    expect(PeerFalso.ultimo.fechado).toBe(true)
    expect(WebSocketFalso.ultimo.fechado).toBe(true)
  })

  it('parar antes do microfone responder não deixa o microfone ligado', async () => {
    let liberar!: (s: MediaStream) => void
    const { trilha, deps, eventos } = montar(() => new Promise((r) => (liberar = r)))
    const parar = iniciarFala('wss://x', eventos, deps)
    parar()
    liberar({ getAudioTracks: () => [trilha], getTracks: () => [trilha] } as unknown as MediaStream)
    await esperar()
    expect(trilha.stop).toHaveBeenCalled()
    expect(eventos.erro).not.toHaveBeenCalled()
  })
})
