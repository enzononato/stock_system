/**
 * Falar pela câmera (áudio de duas vias) com o go2rtc da ponte.
 *
 * Abre uma conexão WebRTC que só ENVIA o microfone. A negociação (oferta,
 * resposta e candidatos) passa pelo mesmo WebSocket do vídeo, que o backend
 * repassa ao go2rtc; a voz em si vai direto ao go2rtc pela porta WebRTC que a
 * VPS encaminha pelo túnel. O go2rtc entrega a voz ao alto-falante do aparelho.
 */

export type MotivoErroFala = 'microfone' | 'conexao'

export interface EventosFala {
  /** A voz está chegando ao aparelho. */
  falando: () => void
  erro: (motivo: MotivoErroFala) => void
}

export interface DepsFala {
  WebSocket: typeof WebSocket
  RTCPeerConnection: typeof RTCPeerConnection
  pedirMicrofone: () => Promise<MediaStream>
}

/** Tempo máximo para a voz começar a chegar. */
const PRAZO_MS = 15000

function depsPadrao(): DepsFala {
  return {
    WebSocket: window.WebSocket,
    RTCPeerConnection: window.RTCPeerConnection,
    pedirMicrofone: () =>
      navigator.mediaDevices.getUserMedia({
        audio: { echoCancellation: true, noiseSuppression: true, autoGainControl: true },
      }),
  }
}

/** O navegador consegue falar? (precisa de HTTPS, microfone e WebRTC). */
export function suportaFala(): boolean {
  return (
    typeof window !== 'undefined' &&
    typeof window.RTCPeerConnection === 'function' &&
    typeof navigator !== 'undefined' &&
    !!navigator.mediaDevices?.getUserMedia
  )
}

/** Começa a falar. Devolve a função que para (desliga o microfone e fecha tudo). */
export function iniciarFala(url: string, eventos: EventosFala, deps: DepsFala = depsPadrao()): () => void {
  let parado = false
  let avisou = false
  let microfone: MediaStream | null = null
  let pc: RTCPeerConnection | null = null
  let ws: WebSocket | null = null
  let temResposta = false
  const candidatosPendentes: string[] = []

  const prazo = setTimeout(() => falhar('conexao'), PRAZO_MS)

  function parar() {
    parado = true
    clearTimeout(prazo)
    microfone?.getTracks().forEach((t) => t.stop())
    if (pc) pc.close()
    if (ws) ws.close()
  }

  function falhar(motivo: MotivoErroFala) {
    if (parado || avisou) return
    avisou = true
    parar()
    eventos.erro(motivo)
  }

  function enviar(type: string, value: string) {
    if (ws && ws.readyState === 1) ws.send(JSON.stringify({ type, value }))
  }

  function aplicarCandidato(valor: string) {
    // O go2rtc manda só o texto do candidato; o áudio é a única mídia (sdpMid 0).
    pc?.addIceCandidate({ candidate: valor, sdpMid: '0' }).catch(() => {})
  }

  deps
    .pedirMicrofone()
    .then((fluxo) => {
      if (parado) {
        fluxo.getTracks().forEach((t) => t.stop())
        return
      }
      microfone = fluxo
      const conexao = new deps.RTCPeerConnection({ iceServers: [] })
      pc = conexao
      for (const trilha of fluxo.getAudioTracks()) conexao.addTransceiver(trilha, { direction: 'sendonly' })

      conexao.onicecandidate = (e) => {
        if (e.candidate?.candidate) enviar('webrtc/candidate', e.candidate.candidate)
      }
      conexao.onconnectionstatechange = () => {
        if (conexao.connectionState === 'connected' && !parado) {
          clearTimeout(prazo)
          eventos.falando()
        } else if (conexao.connectionState === 'failed') {
          falhar('conexao')
        }
      }

      const socket = new deps.WebSocket(url)
      ws = socket
      socket.onopen = async () => {
        try {
          const oferta = await conexao.createOffer()
          await conexao.setLocalDescription(oferta)
          enviar('webrtc/offer', conexao.localDescription?.sdp ?? oferta.sdp ?? '')
        } catch {
          falhar('conexao')
        }
      }
      socket.onmessage = async (e) => {
        if (typeof e.data !== 'string') return
        let msg: { type?: string; value?: string }
        try {
          msg = JSON.parse(e.data)
        } catch {
          return
        }
        if (msg.type === 'webrtc/answer' && typeof msg.value === 'string') {
          try {
            await conexao.setRemoteDescription({ type: 'answer', sdp: msg.value })
            temResposta = true
            candidatosPendentes.splice(0).forEach(aplicarCandidato)
          } catch {
            falhar('conexao')
          }
        } else if (msg.type === 'webrtc/candidate' && typeof msg.value === 'string') {
          if (temResposta) aplicarCandidato(msg.value)
          else candidatosPendentes.push(msg.value)
        } else if (msg.type === 'error') {
          falhar('conexao')
        }
      }
      socket.onclose = () => {
        // Depois de conectada, a voz segue pelo WebRTC; antes disso, fechar é falha.
        if (conexao.connectionState !== 'connected') falhar('conexao')
      }
    })
    .catch(() => falhar('microfone'))

  return parar
}
