import { describe, expect, it, vi } from 'vitest'
import { iniciarVideo } from './mse'

class SourceBufferFalso {
  updating = false
  mode = ''
  buffered = { length: 0, start: () => 0, end: () => 0 }
  anexados: Uint8Array[] = []
  private ouvintes: Record<string, (() => void)[]> = {}
  appendBuffer(dados: ArrayBuffer) {
    this.anexados.push(new Uint8Array(dados))
    this.updating = true
  }
  terminar() {
    this.updating = false
    this.ouvintes.updateend?.forEach((f) => f())
  }
  remove() {}
  addEventListener(tipo: string, f: () => void) {
    ;(this.ouvintes[tipo] ??= []).push(f)
  }
}

class MediaSourceFalso {
  static isTypeSupported = (tipo: string) => tipo.includes('avc1.640029')
  readyState = 'open'
  buffers: SourceBufferFalso[] = []
  tipos: string[] = []
  private ouvintes: Record<string, (() => void)[]> = {}
  addEventListener(tipo: string, f: () => void) {
    ;(this.ouvintes[tipo] ??= []).push(f)
  }
  abrir() {
    this.ouvintes.sourceopen?.forEach((f) => f())
  }
  addSourceBuffer(tipo: string) {
    this.tipos.push(tipo)
    const sb = new SourceBufferFalso()
    this.buffers.push(sb)
    return sb
  }
}

class WebSocketFalso {
  static ultimo: WebSocketFalso
  binaryType = ''
  enviados: string[] = []
  fechado = false
  onopen: (() => void) | null = null
  onmessage: ((e: { data: unknown }) => void) | null = null
  onclose: ((e: { code: number }) => void) | null = null
  constructor(public url: string) {
    WebSocketFalso.ultimo = this
  }
  send(m: string) {
    this.enviados.push(m)
  }
  close() {
    this.fechado = true
  }
}

function preparar() {
  const video = document.createElement('video')
  video.play = vi.fn().mockResolvedValue(undefined)
  let ms!: MediaSourceFalso
  class Capturado extends MediaSourceFalso {
    constructor() {
      super()
      // eslint-disable-next-line @typescript-eslint/no-this-alias
      ms = this
    }
  }
  const MS = Capturado as unknown as typeof MediaSource
  const eventos = { aoVivo: vi.fn(), erro: vi.fn(), audio: vi.fn() }
  const parar = iniciarVideo(video, 'ws://x/api/cameras/ws?src=a&passe=p', eventos, {
    WebSocket: WebSocketFalso as unknown as typeof WebSocket,
    MediaSource: MS,
    criarUrl: () => 'blob:falso',
  })
  return { video, ms: () => ms, ws: () => WebSocketFalso.ultimo, eventos, parar }
}

describe('iniciarVideo (MSE pelo WebSocket do go2rtc)', () => {
  it('pede os codecs suportados, cria o buffer e anexa o vídeo', () => {
    const { ms, ws, eventos } = preparar()
    ws().onopen?.()
    ms().abrir()
    expect(JSON.parse(ws().enviados[0])).toEqual({ type: 'mse', value: 'avc1.640029' })

    ws().onmessage?.({ data: JSON.stringify({ type: 'mse', value: 'video/mp4; codecs="avc1.640029"' }) })
    expect(ms().tipos).toEqual(['video/mp4; codecs="avc1.640029"'])

    ws().onmessage?.({ data: new Uint8Array([1, 2, 3]).buffer })
    expect(ms().buffers[0].anexados[0]).toEqual(new Uint8Array([1, 2, 3]))
    expect(eventos.aoVivo).toHaveBeenCalled()
  })

  it('guarda o que chega enquanto o buffer está ocupado e anexa depois', () => {
    const { ms, ws } = preparar()
    ws().onopen?.()
    ms().abrir()
    ws().onmessage?.({ data: JSON.stringify({ type: 'mse', value: 'video/mp4; codecs="avc1.640029"' }) })
    ws().onmessage?.({ data: new Uint8Array([1]).buffer })
    ws().onmessage?.({ data: new Uint8Array([2]).buffer })
    ws().onmessage?.({ data: new Uint8Array([3]).buffer })
    const sb = ms().buffers[0]
    expect(sb.anexados).toHaveLength(1)
    sb.terminar()
    expect(sb.anexados[1]).toEqual(new Uint8Array([2, 3]))
  })

  it('avisa se o vídeo traz som', () => {
    const comSom = preparar()
    comSom.ws().onmessage?.({ data: JSON.stringify({ type: 'mse', value: 'video/mp4; codecs="avc1.640029,flac"' }) })
    expect(comSom.eventos.audio).toHaveBeenCalledWith(true)

    const semSom = preparar()
    semSom.ws().onmessage?.({ data: JSON.stringify({ type: 'mse', value: 'video/mp4; codecs="avc1.640029"' }) })
    expect(semSom.eventos.audio).toHaveBeenCalledWith(false)
  })

  it('avisa o motivo quando a conexão cai', () => {
    const { ws, eventos } = preparar()
    ws().onclose?.({ code: 4503 })
    expect(eventos.erro).toHaveBeenCalledWith(4503)
  })

  it('parar fecha a conexão sem avisar erro', () => {
    const { ws, eventos, parar } = preparar()
    parar()
    expect(ws().fechado).toBe(true)
    ws().onclose?.({ code: 1000 })
    expect(eventos.erro).not.toHaveBeenCalled()
  })
})
