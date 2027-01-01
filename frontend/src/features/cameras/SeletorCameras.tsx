import { useMemo, useState } from 'react'
import { Maximize2, Pencil, Search } from 'lucide-react'
import type { Camera } from '@/api/cameras'
import { Checkbox } from '@/components/ui/checkbox'
import { Input } from '@/components/ui/input'
import { BolinhaOnline } from '@/features/cameras/BolinhaOnline'
import { MAX_CAMERAS } from '@/features/cameras/layout'

/** Tipo do que se arrasta da lista para um quadro. */
export const TIPO_ARRASTO = 'text/x-camera'

interface SeletorCamerasProps {
  cameras: Camera[]
  selecionadas: string[]
  aoMudar: (ids: string[]) => void
  /** Abre a câmera sozinha, grande, mesmo que ela não esteja na tela. */
  aoExpandir: (camera: Camera) => void
  /** true = online, false = offline, undefined = ninguém informou. */
  onlineDe?: (id: string) => boolean | undefined
  /** Sem ela, a pessoa não renomeia câmeras (Agente de portaria). */
  aoRenomear?: (camera: Camera) => void
}

/** Arrasto de uma câmera, da lista ou de um quadro da grade. */
export function iniciarArrasto(e: React.DragEvent, id: string) {
  e.dataTransfer.setData(TIPO_ARRASTO, id)
  e.dataTransfer.effectAllowed = 'move'
}

// Com mouse, os botões da linha só aparecem ao passar por ela.
const classeBotao =
  '[@media(hover:hover)]:opacity-0 group-focus-within:!opacity-100 group-hover:!opacity-100 shrink-0 rounded-sm p-1 text-muted-foreground hover:bg-surface hover:text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring'

function normalizar(texto: string): string {
  return texto.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
}

/** Lista das câmeras por cidade, com busca, para marcar as que entram na tela (até MAX_CAMERAS). */
export function SeletorCameras({ cameras, selecionadas, aoMudar, aoExpandir, onlineDe, aoRenomear }: SeletorCamerasProps) {
  const [busca, setBusca] = useState('')
  const marcadas = useMemo(() => new Set(selecionadas), [selecionadas])
  const cheia = selecionadas.length >= MAX_CAMERAS

  const online = cameras.filter((c) => onlineDe?.(c.id) === true).length
  const offline = cameras.filter((c) => onlineDe?.(c.id) === false).length

  const grupos = useMemo(() => {
    const termo = normalizar(busca.trim())
    const mapa = new Map<string, Camera[]>()
    for (const camera of cameras) {
      if (termo && !normalizar(`${camera.nome} ${camera.grupo}`).includes(termo)) continue
      mapa.set(camera.grupo, [...(mapa.get(camera.grupo) ?? []), camera])
    }
    return [...mapa.entries()]
  }, [cameras, busca])

  const alternar = (id: string, marcar: boolean) => {
    if (marcar) aoMudar(marcadas.has(id) || cheia ? selecionadas : [...selecionadas, id])
    else aoMudar(selecionadas.filter((s) => s !== id))
  }

  /** Marca as câmeras da cidade até completar a tela, ou desmarca todas as que estão marcadas. */
  const alternarGrupo = (lista: Camera[]) => {
    const ids = lista.map((c) => c.id)
    if (ids.some((id) => !marcadas.has(id)) && !cheia) {
      aoMudar([...selecionadas, ...ids.filter((id) => !marcadas.has(id))].slice(0, MAX_CAMERAS))
    } else {
      aoMudar(selecionadas.filter((s) => !ids.includes(s)))
    }
  }

  return (
    <div className="flex min-h-0 flex-col gap-3">
      <div className="relative">
        <Search className="pointer-events-none absolute left-2.5 top-1/2 size-4 -translate-y-1/2 text-muted-foreground" aria-hidden="true" />
        <Input
          type="search"
          value={busca}
          onChange={(e) => setBusca(e.target.value)}
          placeholder="Buscar câmera"
          aria-label="Buscar câmera"
          className="pl-8"
        />
      </div>
      <p className="text-xs text-muted-foreground" aria-live="polite">
        {selecionadas.length} de {MAX_CAMERAS} câmeras na tela
        {cheia && ' (máximo atingido)'}
      </p>
      {online + offline > 0 && <p className="-mt-2 text-xs text-muted-foreground">{`${online} online, ${offline} offline`}</p>}
      <div className="min-h-0 flex-1 space-y-3 overflow-y-auto pr-1">
        {grupos.length === 0 && <p className="text-sm text-muted-foreground">Nenhuma câmera encontrada.</p>}
        {grupos.map(([grupo, lista]) => {
          const marca = !cheia && lista.some((c) => !marcadas.has(c.id))
          const alguma = lista.some((c) => marcadas.has(c.id))
          return (
            <fieldset key={grupo} className="min-w-0 space-y-0.5">
              <legend className="sr-only">{grupo}</legend>
              <div className="mb-1 flex items-baseline justify-between gap-2">
                <span className="min-w-0 truncate text-xs font-semibold uppercase tracking-wide text-muted-foreground" aria-hidden="true">
                  {grupo}
                </span>
                {(marca || alguma) && (
                  <button
                    type="button"
                    onClick={() => alternarGrupo(lista)}
                    aria-label={`${marca ? 'Marcar' : 'Desmarcar'} todas de ${grupo}`}
                    className="shrink-0 rounded-sm text-xs font-medium text-brand-text hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                  >
                    {marca ? 'Marcar todas' : 'Desmarcar todas'}
                  </button>
                )}
              </div>
              {lista.map((camera) => {
                const marcada = marcadas.has(camera.id)
                const id = `selecionar-${camera.id}`
                return (
                  <div
                    key={camera.id}
                    draggable
                    onDragStart={(e) => iniciarArrasto(e, camera.id)}
                    className="group flex items-center gap-2 rounded-sm py-0.5"
                  >
                    <Checkbox
                      id={id}
                      checked={marcada}
                      disabled={!marcada && cheia}
                      onCheckedChange={(v) => alternar(camera.id, v)}
                    />
                    {onlineDe && <BolinhaOnline online={onlineDe(camera.id)} />}
                    <label htmlFor={id} title={camera.nome} className="min-w-0 flex-1 cursor-pointer truncate text-sm text-foreground">
                      {camera.nome}
                    </label>
                    <button
                      type="button"
                      onClick={() => aoExpandir(camera)}
                      aria-label={`Abrir ${camera.nome}`}
                      title="Expandir"
                      className={classeBotao}
                    >
                      <Maximize2 className="size-3.5" aria-hidden="true" />
                    </button>
                    {aoRenomear && (
                      <button
                        type="button"
                        onClick={() => aoRenomear(camera)}
                        aria-label={`Renomear ${camera.nome}`}
                        title="Renomear"
                        className={classeBotao}
                      >
                        <Pencil className="size-3.5" aria-hidden="true" />
                      </button>
                    )}
                  </div>
                )
              })}
            </fieldset>
          )
        })}
      </div>
    </div>
  )
}
