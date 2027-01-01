import { useEffect, useRef, useState } from 'react'
import { Maximize2, Move, VideoOff, ZoomIn, ZoomOut } from 'lucide-react'
import { BolinhaOnline } from '@/features/cameras/BolinhaOnline'
import { PlayerCamera } from '@/features/cameras/PlayerCamera'
import { SEM_ZOOM, ZOOM_MAXIMO, aplicarRoda, aplicarZoom, arrastar, type Zoom } from '@/features/cameras/zoom'
import { cn } from '@/lib/utils'

interface QuadroCameraProps {
  /** Id do vídeo no go2rtc (`cam_...` na grade, `cam_..._hd` com a câmera sozinha). */
  src: string
  nome: string
  permiteSom?: boolean
  /** O vídeo está fora: mostra este aviso no lugar da imagem, sem tentar conectar. */
  semVideo?: string
  /** Bolinha ao lado do nome: true = online, false = offline, undefined = ninguém informou. */
  online?: boolean
  aoMudarSinal?: (online: boolean | undefined) => void
  /** Clique no quadro (na grade, abre só esta câmera). Sem ela, o clique aproxima e o seguinte volta ao normal. */
  aoClicar?: () => void
  /** Começo do arrasto do quadro para outro lugar da grade. Com zoom, arrastar move a imagem. */
  aoArrastar?: (e: React.DragEvent) => void
  /** Botão para mudar de lugar sem arrastar (toque e teclado). */
  aoMover?: () => void
  className?: string
}

/** Zoom de um clique na imagem e de cada toque nos botões. */
const ZOOM_CLIQUE = 2.5
const ZOOM_BOTAO = 1.5
/** Movimento (px) a partir do qual o gesto é arrasto, e não clique. */
const TOLERANCIA_CLIQUE = 5

const classeBotao =
  'grid size-7 place-items-center rounded-sm bg-black/70 text-white hover:bg-black/90 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring disabled:cursor-not-allowed disabled:opacity-40'

function formatarEscala(escala: number): string {
  return `${escala.toFixed(1).replace('.', ',')}×`
}

/** Um quadro da central: vídeo ao vivo com zoom (clique, botões ou roda do mouse) e arrasto da imagem ampliada. */
export function QuadroCamera({ src, nome, permiteSom = false, semVideo, online, aoMudarSinal, aoClicar, aoArrastar, aoMover, className }: QuadroCameraProps) {
  const caixa = useRef<HTMLDivElement>(null)
  const [zoom, setZoom] = useState<Zoom>(SEM_ZOOM)
  const arrasto = useRef<{ id: number; x: number; y: number } | null>(null)
  const percorrido = useRef(0)

  const tamanho = () => {
    const r = caixa.current?.getBoundingClientRect()
    return { largura: r?.width ?? 0, altura: r?.height ?? 0 }
  }

  // Escala atual para o ouvinte da roda (registrado uma vez só).
  const escalaAtual = useRef(1)
  escalaAtual.current = zoom.escala
  const naGrade = useRef(false)
  naGrade.current = !!aoClicar

  // A roda precisa de `passive: false` para o preventDefault segurar a rolagem da página.
  // Na grade, sem zoom, a roda é da página (com Ctrl ela amplia); na câmera aberta, girar para cima amplia.
  useEffect(() => {
    const el = caixa.current
    if (!el) return
    const aoGirar = (evento: WheelEvent) => {
      const semZoom = escalaAtual.current <= 1
      if (evento.deltaY === 0 || (semZoom && (evento.deltaY > 0 || (naGrade.current && !evento.ctrlKey)))) return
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

  const aoClicarNoQuadro = (e: React.MouseEvent<HTMLDivElement>) => {
    // Botões do quadro, fim de um arrasto e o segundo clique de um clique duplo não contam.
    if ((e.target as HTMLElement).closest('button') || e.detail > 1) return
    if (percorrido.current > TOLERANCIA_CLIQUE) return
    if (aoClicar) {
      aoClicar()
      return
    }
    const r = e.currentTarget.getBoundingClientRect()
    const ponto = { x: e.clientX - r.left, y: e.clientY - r.top }
    setZoom((z) => (z.escala > 1 ? SEM_ZOOM : aplicarZoom(z, ZOOM_CLIQUE, ponto, { largura: r.width, altura: r.height })))
  }

  const zoomNoCentro = (fator: number) => {
    const t = tamanho()
    setZoom((z) => aplicarZoom(z, fator, { x: t.largura / 2, y: t.altura / 2 }, t))
  }

  return (
    <div
      ref={caixa}
      data-testid={`quadro-${src}`}
      className={cn('group relative overflow-hidden rounded-sm bg-black', ampliado ? 'cursor-grab touch-none' : aoClicar ? 'cursor-pointer' : 'cursor-zoom-in', className)}
      draggable={!!aoArrastar && !ampliado}
      onDragStart={aoArrastar}
      onClick={aoClicarNoQuadro}
      onPointerDown={(e) => {
        percorrido.current = 0
        if (!ampliado || e.button !== 0) return
        arrasto.current = { id: e.pointerId, x: e.clientX, y: e.clientY }
        e.currentTarget.setPointerCapture?.(e.pointerId)
      }}
      onPointerMove={(e) => {
        const a = arrasto.current
        if (!a || a.id !== e.pointerId) return
        const dx = e.clientX - a.x
        const dy = e.clientY - a.y
        percorrido.current += Math.abs(dx) + Math.abs(dy)
        arrasto.current = { id: a.id, x: e.clientX, y: e.clientY }
        setZoom((z) => arrastar(z, dx, dy, tamanho()))
      }}
      onPointerUp={() => (arrasto.current = null)}
      onPointerCancel={() => (arrasto.current = null)}
    >
      {semVideo ? (
        <div className="flex h-full flex-col items-center justify-center gap-2 px-3 text-center text-xs text-white/80">
          <VideoOff className="size-5" aria-hidden="true" />
          {semVideo}
        </div>
      ) : (
        <PlayerCamera
          src={src}
          titulo={nome}
          permiteSom={permiteSom}
          aoMudarSinal={aoMudarSinal}
          className="aspect-auto h-full w-full rounded-none"
          estiloVideo={{
            transform: `translate(${zoom.x}px, ${zoom.y}px) scale(${zoom.escala})`,
            transformOrigin: '0 0',
          }}
        />
      )}
      <span className="pointer-events-none absolute bottom-1.5 left-1.5 flex max-w-[70%] items-center gap-1.5 rounded-sm bg-black/60 px-1.5 py-0.5 text-xs font-medium text-white">
        <BolinhaOnline online={online} />
        <span className="truncate">{nome}</span>
      </span>
      {/* `onPointerDown` parado aqui: apertar um botão não começa um arrasto da imagem. */}
      <div
        className="absolute right-1.5 top-1.5 flex items-center gap-1"
        onPointerDown={(e) => {
          e.stopPropagation()
          percorrido.current = 0
        }}
      >
        {ampliado && (
          <button
            type="button"
            onClick={() => setZoom(SEM_ZOOM)}
            aria-label={`Voltar ${nome} ao normal`}
            title="Voltar ao normal"
            className="h-7 rounded-sm bg-black/70 px-1.5 text-xs font-medium text-white hover:bg-black/90 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
          >
            {formatarEscala(zoom.escala)}
          </button>
        )}
        {/* Na grade os controles aparecem ao passar o mouse, para não cobrir as imagens. */}
        <div
          className={cn(
            'flex items-center gap-1',
            aoClicar && 'transition-opacity [@media(hover:hover)]:opacity-0 group-focus-within:!opacity-100 group-hover:!opacity-100'
          )}
        >
          <button
            type="button"
            onClick={() => zoomNoCentro(1 / ZOOM_BOTAO)}
            disabled={!ampliado}
            aria-label={`Afastar ${nome}`}
            title="Afastar"
            className={classeBotao}
          >
            <ZoomOut className="size-4" aria-hidden="true" />
          </button>
          <button
            type="button"
            onClick={() => zoomNoCentro(ZOOM_BOTAO)}
            disabled={zoom.escala >= ZOOM_MAXIMO}
            aria-label={`Aproximar ${nome}`}
            title="Aproximar"
            className={classeBotao}
          >
            <ZoomIn className="size-4" aria-hidden="true" />
          </button>
          {aoMover && (
            <button type="button" onClick={aoMover} aria-label={`Mudar ${nome} de lugar`} title="Mudar de lugar" className={classeBotao}>
              <Move className="size-4" aria-hidden="true" />
            </button>
          )}
          {aoClicar && (
            <button type="button" onClick={aoClicar} aria-label={`Expandir ${nome}`} title="Expandir" className={classeBotao}>
              <Maximize2 className="size-4" aria-hidden="true" />
            </button>
          )}
        </div>
      </div>
    </div>
  )
}
