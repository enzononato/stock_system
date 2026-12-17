import { useEffect, useRef, useState } from 'react'
import { Loader2, Mic, MicOff, VideoOff, Volume2, VolumeX } from 'lucide-react'
import { criarPasse, urlVideo } from '@/api/cameras'
import { iniciarFala, suportaFala, type MotivoErroFala } from '@/features/cameras/fala'
import { CODIGO_SEM_SINAL, iniciarVideo, suportaVideo } from '@/features/cameras/mse'
import { cn } from '@/lib/utils'

type EstadoFala = 'parado' | 'conectando' | 'falando'

const MENSAGEM_ERRO_FALA: Record<MotivoErroFala, string> = {
  microfone: 'Libere o microfone para este site no navegador e tente de novo.',
  conexao: 'Não deu para falar com esta câmera agora. Tente de novo.',
}

/** Botão de falar pela câmera (microfone do navegador → alto-falante do aparelho). */
function BotaoFalar({ src }: { src: string }) {
  const [estado, setEstado] = useState<EstadoFala>('parado')
  const [erro, setErro] = useState<MotivoErroFala | null>(null)
  const parar = useRef<(() => void) | null>(null)

  // Fechar a câmera (ou trocar de câmera) desliga o microfone.
  useEffect(
    () => () => {
      parar.current?.()
      parar.current = null
    },
    [src]
  )

  const encerrar = () => {
    parar.current?.()
    parar.current = null
    setEstado('parado')
  }

  const comecar = () => {
    setErro(null)
    setEstado('conectando')
    let cancelado = false
    parar.current = () => {
      cancelado = true
    }
    criarPasse()
      .then((passe) => {
        if (cancelado) return
        parar.current = iniciarFala(urlVideo(src, passe), {
          falando: () => setEstado('falando'),
          erro: (motivo) => {
            parar.current = null
            setEstado('parado')
            setErro(motivo)
          },
        })
      })
      .catch(() => {
        if (cancelado) return
        parar.current = null
        setEstado('parado')
        setErro('conexao')
      })
  }

  if (!suportaFala()) return null

  return (
    <>
      {erro && (
        <span role="status" className="rounded-sm bg-black/80 px-2 py-1 text-xs text-white">
          {MENSAGEM_ERRO_FALA[erro]}
        </span>
      )}
      <button
        type="button"
        onClick={estado === 'parado' ? comecar : encerrar}
        aria-pressed={estado !== 'parado'}
        className={cn(
          'flex items-center gap-1.5 rounded-sm px-2 py-1 text-xs font-medium text-white focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
          estado === 'falando' ? 'bg-red-600 hover:bg-red-700' : 'bg-black/70 hover:bg-black/85'
        )}
      >
        {estado === 'parado' && <Mic className="size-4" aria-hidden="true" />}
        {estado === 'conectando' && <Loader2 className="size-4 animate-spin" aria-hidden="true" />}
        {estado === 'falando' && <MicOff className="size-4" aria-hidden="true" />}
        {estado === 'parado' && 'Falar'}
        {estado === 'conectando' && 'Conectando microfone…'}
        {estado === 'falando' && 'Parar de falar'}
      </button>
    </>
  )
}

type Estado = 'conectando' | 'ao_vivo' | 'erro' | 'sem_suporte'

/** Tempo até tentar de novo depois de uma queda. */
const NOVA_TENTATIVA_MS = 5000
/** Códigos que não adianta repetir (pedido inválido). */
const SEM_NOVA_TENTATIVA = new Set([4400])

function mensagemDeErro(codigo: number | null): string {
  if (codigo === 4503) return 'Computador das câmeras fora do ar. Tentando de novo…'
  if (codigo === CODIGO_SEM_SINAL) return 'Câmera sem sinal. Tentando de novo…'
  if (codigo === 4400) return 'Câmera inválida.'
  return 'Conexão perdida. Tentando de novo…'
}

/** Só transmite enquanto aparece na tela e a aba do navegador está aberta (economiza internet). */
function useVisivel(ref: React.RefObject<HTMLElement>): boolean {
  const [naTela, setNaTela] = useState(typeof IntersectionObserver === 'undefined')
  const [abaAberta, setAbaAberta] = useState(typeof document === 'undefined' || !document.hidden)

  useEffect(() => {
    const el = ref.current
    if (!el || typeof IntersectionObserver === 'undefined') return
    const obs = new IntersectionObserver(([entrada]) => setNaTela(entrada.isIntersecting))
    obs.observe(el)
    return () => obs.disconnect()
  }, [ref])

  useEffect(() => {
    const aoMudar = () => setAbaAberta(!document.hidden)
    document.addEventListener('visibilitychange', aoMudar)
    return () => document.removeEventListener('visibilitychange', aoMudar)
  }, [])

  return naTela && abaAberta
}

interface PlayerCameraProps {
  /** Id do vídeo no go2rtc (`cam_...` ou `cam_..._hd`). */
  src: string
  titulo: string
  className?: string
  /** Mostra o botão de som (só na câmera ampliada: na grade, várias falariam ao mesmo tempo). */
  permiteSom?: boolean
  /** Mostra o botão de falar (aparelho com alto-falante, na câmera ampliada). */
  permiteFala?: boolean
}

export function PlayerCamera({ src, titulo, className, permiteSom = false, permiteFala = false }: PlayerCameraProps) {
  const caixa = useRef<HTMLDivElement>(null)
  const video = useRef<HTMLVideoElement>(null)
  const visivel = useVisivel(caixa)
  const [estado, setEstado] = useState<Estado>('conectando')
  const [codigo, setCodigo] = useState<number | null>(null)
  const [tentativa, setTentativa] = useState(0)
  const [temSom, setTemSom] = useState<boolean | null>(null)
  // O vídeo sempre começa mudo: o navegador só deixa tocar sozinho sem som,
  // e o som só liga com um clique da pessoa.
  const [somLigado, setSomLigado] = useState(false)

  // O atributo `muted` do React só vale na primeira renderização; o som é
  // controlado direto no elemento (também depois de reconectar).
  useEffect(() => {
    if (video.current) video.current.muted = !somLigado
  }, [somLigado, estado])

  useEffect(() => {
    if (!visivel || !video.current) return
    if (!suportaVideo()) {
      setEstado('sem_suporte')
      return
    }
    let cancelado = false
    let parar: (() => void) | null = null
    let espera: ReturnType<typeof setTimeout> | undefined

    const falhar = (cod: number | null) => {
      if (cancelado) return
      setEstado('erro')
      setCodigo(cod)
      if (cod === null || !SEM_NOVA_TENTATIVA.has(cod)) {
        espera = setTimeout(() => setTentativa((t) => t + 1), NOVA_TENTATIVA_MS)
      }
    }

    setEstado('conectando')
    criarPasse()
      .then((passe) => {
        if (cancelado || !video.current) return
        parar = iniciarVideo(video.current, urlVideo(src, passe), {
          aoVivo: () => !cancelado && setEstado('ao_vivo'),
          audio: (tem) => !cancelado && setTemSom(tem),
          erro: falhar,
        })
      })
      .catch(() => falhar(null))

    return () => {
      cancelado = true
      clearTimeout(espera)
      parar?.()
    }
  }, [src, visivel, tentativa])

  return (
    <div ref={caixa} className={cn('relative aspect-video overflow-hidden rounded-sm bg-black', className)}>
      <video
        ref={video}
        className="h-full w-full object-contain"
        muted
        autoPlay
        playsInline
        aria-label={`Vídeo ao vivo: ${titulo}`}
      />
      {estado !== 'ao_vivo' && (
        <div className="absolute inset-0 flex flex-col items-center justify-center gap-2 px-3 text-center text-xs text-white/80">
          {estado === 'conectando' && <Loader2 className="size-5 animate-spin" aria-hidden="true" />}
          {(estado === 'erro' || estado === 'sem_suporte') && <VideoOff className="size-5" aria-hidden="true" />}
          <span>
            {estado === 'conectando' && 'Conectando…'}
            {estado === 'erro' && mensagemDeErro(codigo)}
            {estado === 'sem_suporte' && 'Este navegador não mostra vídeo ao vivo. Use o Chrome, o Edge ou o Safari atualizado.'}
          </span>
        </div>
      )}
      {estado === 'ao_vivo' && (
        <span className="absolute left-2 top-2 rounded-sm bg-red-600 px-1.5 py-0.5 text-[10px] font-semibold uppercase tracking-wide text-white">
          Ao vivo
        </span>
      )}
      {estado === 'ao_vivo' && (permiteFala || (permiteSom && temSom !== null)) && (
        <div className="absolute bottom-2 right-2 flex flex-wrap items-center justify-end gap-2">
          {permiteFala && <BotaoFalar src={src} />}
          {permiteSom && temSom !== null && (
            <button
              type="button"
              disabled={!temSom}
              onClick={() => setSomLigado((ligado) => !ligado)}
              aria-pressed={temSom ? somLigado : undefined}
              className="flex items-center gap-1.5 rounded-sm bg-black/70 px-2 py-1 text-xs font-medium text-white hover:bg-black/85 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring disabled:cursor-not-allowed disabled:opacity-60"
            >
              {temSom && somLigado ? (
                <Volume2 className="size-4" aria-hidden="true" />
              ) : (
                <VolumeX className="size-4" aria-hidden="true" />
              )}
              {!temSom ? 'Esta câmera não envia som' : somLigado ? 'Desativar som' : 'Ativar som'}
            </button>
          )}
        </div>
      )}
    </div>
  )
}
