import { useEffect, useRef, useState } from 'react'
import { ZoomOut } from 'lucide-react'
import { PlayerCamera } from '@/features/cameras/PlayerCamera'
import { SEM_ZOOM, aplicarRoda, arrastar, type Zoom } from '@/features/cameras/zoom'
import { cn } from '@/lib/utils'

interface QuadroCameraProps {
  /** Id do vídeo no go2rtc (`cam_...` na grade, `cam_..._hd` com a câmera sozinha). */
  src: string
  nome: string
  permiteSom?: boolean
  /** Duplo clique no quadro (abrir só esta câmera, ou voltar à grade). */
  aoDuploClique?: () => void
  className?: string
}

function formatarEscala(escala: number): string {
  return `${escala.toFixed(1).replace('.', ',')}×`
}

/** Um quadro da central: vídeo ao vivo com zoom pela roda do mouse e arrasto da imagem ampliada. */
export function QuadroCamera({ src, nome, permiteSom = false, aoDuploClique, className }: QuadroCameraProps) {
  const caixa = useRef<HTMLDivElement>(null)
  const [zoom, setZoom] = useState<Zoom>(SEM_ZOOM)
  const arrasto = useRef<{ id: number; x: number; y: number } | null>(null)

  const tamanho = () => {
    const r = caixa.current?.getBoundingClientRect()
    return { largura: r?.width ?? 0, altura: r?.height ?? 0 }
  }

  // Escala atual para o ouvinte da roda (registrado uma vez só).
  const escalaAtual = useRef(1)
  escalaAtual.current = zoom.escala

  // A roda precisa de `passive: false` para o preventDefault segurar a rolagem da página.
  // Sem zoom, girar para baixo não faz nada aqui: deixa a página rolar (grade com várias linhas).
  useEffect(() => {
    const el = caixa.current
    if (!el) return
    const aoGirar = (evento: WheelEvent) => {
      if (evento.deltaY === 0 || (evento.deltaY > 0 && escalaAtual.current <= 1)) return
      evento.preventDefault()
      const r = el.getBoundingClientRect()
      const ponto = { x: evento.clientX - r.left, y: evento.clientY - r.top }
      setZoom((z) => aplicarRoda(z, evento.deltaY, ponto, { largura: r.width, altura: r.height }))
    }
    el.addEventListener('wheel', aoGirar, { passive: false })
    return () => el.removeEventListener('wheel', aoGirar)
  }, [])

  // Quadro mudou de tamanho (tela cheia, mais ou menos câmeras): a imagem ampliada volta para dentro dele.
  useEffect(() => {
    const el = caixa.current
    if (!el || typeof ResizeObserver === 'undefined') return
    const observador = new ResizeObserver(() => {
      const r = el.getBoundingClientRect()
      setZoom((z) => (z.escala > 1 ? arrastar(z, 0, 0, { largura: r.width, altura: r.height }) : z))
    })
    observador.observe(el)
    return () => observador.disconnect()
  }, [])

  // Outra câmera no mesmo quadro começa sem zoom.
  useEffect(() => setZoom(SEM_ZOOM), [src])

  const ampliado = zoom.escala > 1

  return (
    <div
      ref={caixa}
      data-testid={`quadro-${src}`}
      className={cn('group relative overflow-hidden rounded-sm bg-black', ampliado && 'cursor-grab touch-none', className)}
      onDoubleClick={aoDuploClique}
      onPointerDown={(e) => {
        if (!ampliado || e.button !== 0) return
        arrasto.current = { id: e.pointerId, x: e.clientX, y: e.clientY }
        e.currentTarget.setPointerCapture?.(e.pointerId)
      }}
      onPointerMove={(e) => {
        const a = arrasto.current
        if (!a || a.id !== e.pointerId) return
        const dx = e.clientX - a.x
        const dy = e.clientY - a.y
        arrasto.current = { id: a.id, x: e.clientX, y: e.clientY }
        setZoom((z) => arrastar(z, dx, dy, tamanho()))
      }}
      onPointerUp={() => (arrasto.current = null)}
      onPointerCancel={() => (arrasto.current = null)}
    >
      <PlayerCamera
        src={src}
        titulo={nome}
        permiteSom={permiteSom}
        className="aspect-auto h-full w-full rounded-none"
        estiloVideo={{
          transform: `translate(${zoom.x}px, ${zoom.y}px) scale(${zoom.escala})`,
          transformOrigin: '0 0',
        }}
      />
      <span className="pointer-events-none absolute bottom-1.5 left-1.5 max-w-[70%] truncate rounded-sm bg-black/60 px-1.5 py-0.5 text-xs font-medium text-white">
        {nome}
      </span>
      {ampliado && (
        <button
          type="button"
          onClick={() => setZoom(SEM_ZOOM)}
          onDoubleClick={(e) => e.stopPropagation()}
          onPointerDown={(e) => e.stopPropagation()}
          aria-label={`Voltar ${nome} ao normal`}
          title="Voltar ao normal"
          className="absolute right-1.5 top-1.5 flex items-center gap-1 rounded-sm bg-black/70 px-1.5 py-0.5 text-xs font-medium text-white hover:bg-black/85 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
        >
          <ZoomOut className="size-3.5" aria-hidden="true" />
          {formatarEscala(zoom.escala)}
        </button>
      )}
    </div>
  )
}
