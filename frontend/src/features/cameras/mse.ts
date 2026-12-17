/**
 * Toca o vídeo ao vivo de uma câmera vindo do go2rtc (repassado pelo backend)
 * com Media Source Extensions: o go2rtc manda pedaços de MP4 fragmentado pelo
 * WebSocket, e eles são anexados a um SourceBuffer do <video>.
 *
 * Protocolo do go2rtc (`/api/ws`):
 *   navegador → {"type":"mse","value":"<codecs suportados, separados por vírgula>"}
 *   go2rtc    → {"type":"mse","value":"video/mp4; codecs=..."}  e depois só binário
 *   go2rtc    → {"type":"error","value":"..."} quando a câmera não responde
 */

const CODECS = [
  'avc1.640029',
  'avc1.64002A',
  'avc1.640033',
  'hvc1.1.6.L153.B0',
  'mp4a.40.2',
  'mp4a.40.5',
  'flac',
  'opus',
]

/** Câmera sem sinal (o go2rtc respondeu, mas não conseguiu abrir a câmera). */
export const CODIGO_SEM_SINAL = 4404

/** Quanto o vídeo pode atrasar em relação ao último pedaço recebido antes de pular para o "ao vivo". */
const ATRASO_MAXIMO_S = 3
/** Quanto de vídeo já assistido fica guardado no navegador. */
const HISTORICO_S = 10

export interface EventosVideo {
  aoVivo?: () => void
  erro?: (codigo: number) => void
  /** Se o fluxo traz som (o go2rtc só manda áudio quando a câmera tem microfone ligado). */
  audio?: (temSom: boolean) => void
}

/** Codecs de áudio que o go2rtc pode mandar no MSE (o G.711 das câmeras chega convertido em FLAC). */
const CODECS_DE_AUDIO = /mp4a|flac|opus/i

export interface DependenciasVideo {
  WebSocket: typeof WebSocket
  MediaSource: typeof MediaSource
  criarUrl: (fonte: MediaSource) => string
  /** iPhone/iPad (ManagedMediaSource): a fonte vai em `srcObject`, não em `src`. */
  gerenciado?: boolean
}

type JanelaComMms = Window & { ManagedMediaSource?: typeof MediaSource }

function mediaSourceDoNavegador(): typeof MediaSource | undefined {
  if (typeof window === 'undefined') return undefined
  return (window as JanelaComMms).ManagedMediaSource ?? window.MediaSource
}

export function suportaVideo(): boolean {
  return mediaSourceDoNavegador() !== undefined && typeof WebSocket !== 'undefined'
}

function dependenciasPadrao(): DependenciasVideo {
  const gerenciado = (window as JanelaComMms).ManagedMediaSource !== undefined
  return {
    WebSocket: window.WebSocket,
    MediaSource: mediaSourceDoNavegador() as typeof MediaSource,
    criarUrl: (fonte) => URL.createObjectURL(fonte),
    gerenciado,
  }
}

/** Liga o vídeo no elemento; devolve a função que para tudo. */
export function iniciarVideo(
  video: HTMLVideoElement,
  url: string,
  eventos: EventosVideo = {},
  deps: DependenciasVideo = dependenciasPadrao()
): () => void {
  let parado = false
  let buffer: SourceBuffer | null = null
  let avisouAoVivo = false
  let socketAberto = false
  let fonteAberta = false
  const fila: Uint8Array[] = []

  const fonte = new deps.MediaSource()
  const socket = new deps.WebSocket(url)
  socket.binaryType = 'arraybuffer'

  if (deps.gerenciado) {
    ;(video as HTMLVideoElement & { disableRemotePlayback: boolean }).disableRemotePlayback = true
    video.srcObject = fonte
  } else {
    video.src = deps.criarUrl(fonte)
  }

  function pedirCodecs() {
    if (!socketAberto || !fonteAberta || parado) return
    const suportados = CODECS.filter((c) => deps.MediaSource.isTypeSupported(`video/mp4; codecs="${c}"`))
    socket.send(JSON.stringify({ type: 'mse', value: suportados.join(',') }))
  }

  function manterAoVivo(): boolean {
    if (!buffer || buffer.buffered.length === 0) return false
    const inicio = buffer.buffered.start(0)
    const fim = buffer.buffered.end(buffer.buffered.length - 1)
    if (fim - video.currentTime > ATRASO_MAXIMO_S) video.currentTime = fim - 0.5
    if (video.currentTime - inicio > HISTORICO_S * 2) {
      buffer.remove(inicio, video.currentTime - HISTORICO_S)
      return true // o remove ocupa o buffer; o resto anexa no próximo updateend
    }
    return false
  }

  function anexar() {
    if (!buffer || buffer.updating || fila.length === 0 || parado) return
    const total = fila.reduce((soma, parte) => soma + parte.byteLength, 0)
    const junto = new Uint8Array(total)
    let posicao = 0
    for (const parte of fila) {
      junto.set(parte, posicao)
      posicao += parte.byteLength
    }
    fila.length = 0
    try {
      buffer.appendBuffer(junto)
    } catch {
      // Buffer cheio ou fonte fechada: descarta este pedaço; o próximo recomeça.
    }
  }

  fonte.addEventListener(
    'sourceopen',
    () => {
      fonteAberta = true
      pedirCodecs()
    },
    { once: true }
  )

  socket.onopen = () => {
    socketAberto = true
    pedirCodecs()
  }

  socket.onmessage = (evento: MessageEvent) => {
    if (parado) return
    if (typeof evento.data === 'string') {
      let msg: { type?: string; value?: string }
      try {
        msg = JSON.parse(evento.data)
      } catch {
        return
      }
      if (msg.type === 'mse' && msg.value && !buffer) {
        buffer = fonte.addSourceBuffer(msg.value)
        buffer.mode = 'segments'
        buffer.addEventListener('updateend', () => {
          if (!manterAoVivo()) anexar()
        })
        eventos.audio?.(CODECS_DE_AUDIO.test(msg.value))
      } else if (msg.type === 'error') {
        eventos.erro?.(CODIGO_SEM_SINAL)
      }
      return
    }
    fila.push(new Uint8Array(evento.data as ArrayBuffer))
    anexar()
    if (!avisouAoVivo) {
      avisouAoVivo = true
      eventos.aoVivo?.()
      video.play?.()?.catch(() => {})
    }
  }

  socket.onclose = (evento: CloseEvent) => {
    if (!parado) eventos.erro?.(evento.code)
  }

  return () => {
    parado = true
    socket.close()
    try {
      if (fonte.readyState === 'open') fonte.endOfStream()
    } catch {
      // fonte já fechada
    }
    video.removeAttribute('src')
    video.srcObject = null
  }
}
