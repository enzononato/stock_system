import { useMemo, useState } from 'react'
import { Maximize2, Pencil, Search } from 'lucide-react'
import type { Camera } from '@/api/cameras'
import { Checkbox } from '@/components/ui/checkbox'
import { Input } from '@/components/ui/input'
import { MAX_CAMERAS } from '@/features/cameras/layout'
import { cn } from '@/lib/utils'

/** Tipo do que se arrasta da lista para um quadro. */
export const TIPO_ARRASTO = 'text/x-camera'

interface SeletorCamerasProps {
  cameras: Camera[]
  selecionadas: string[]
  aoMudar: (ids: string[]) => void
  /** Abre a câmera sozinha, grande, mesmo que ela não esteja na tela. */
  aoExpandir: (camera: Camera) => void
  /** Sem ela, a pessoa não renomeia câmeras (Agente de portaria). */
  aoRenomear?: (camera: Camera) => void
}

const classeBotao =
  'shrink-0 rounded-sm p-1 text-muted-foreground hover:bg-surface hover:text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring'

function normalizar(texto: string): string {
  return texto.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
}

/** Lista das câmeras por cidade, com busca, para marcar as que entram na tela (até 32). */
export function SeletorCameras({ cameras, selecionadas, aoMudar, aoExpandir, aoRenomear }: SeletorCamerasProps) {
  const [busca, setBusca] = useState('')
  const marcadas = useMemo(() => new Set(selecionadas), [selecionadas])
  const cheia = selecionadas.length >= MAX_CAMERAS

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
        {cheia ? ' (máximo atingido)' : '. Marque ou puxe para um quadro.'}
      </p>
      <div className="min-h-0 flex-1 space-y-3 overflow-y-auto pr-1">
        {grupos.length === 0 && <p className="text-sm text-muted-foreground">Nenhuma câmera encontrada.</p>}
        {grupos.map(([grupo, lista]) => {
          const marca = !cheia && lista.some((c) => !marcadas.has(c.id))
          const alguma = lista.some((c) => marcadas.has(c.id))
          return (
            <fieldset key={grupo} className="min-w-0 space-y-0.5">
              <legend className="mb-1 px-1.5 text-xs font-semibold text-muted-foreground">{grupo}</legend>
              {(marca || alguma) && (
                <button
                  type="button"
                  onClick={() => alternarGrupo(lista)}
                  aria-label={`${marca ? 'Marcar' : 'Desmarcar'} todas de ${grupo}`}
                  className="mb-1 rounded-sm px-1.5 text-xs font-medium text-brand-text hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                >
                  {marca ? 'Marcar todas' : 'Desmarcar todas'}
                </button>
              )}
              {lista.map((camera) => {
                const marcada = marcadas.has(camera.id)
                const id = `selecionar-${camera.id}`
                return (
                  <div
                    key={camera.id}
                    draggable
                    onDragStart={(e) => {
                      e.dataTransfer.setData(TIPO_ARRASTO, camera.id)
                      e.dataTransfer.effectAllowed = 'move'
                    }}
                    className={cn(
                      'flex cursor-grab items-center gap-2 rounded-sm px-1.5 py-1 transition-colors hover:bg-surface-alt active:cursor-grabbing',
                      marcada && 'bg-brand-soft'
                    )}
                  >
                    <Checkbox
                      id={id}
                      checked={marcada}
                      disabled={!marcada && cheia}
                      onCheckedChange={(v) => alternar(camera.id, v)}
                    />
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
