import { useMemo, useState } from 'react'
import { Search } from 'lucide-react'
import type { Camera } from '@/api/cameras'
import { Checkbox } from '@/components/ui/checkbox'
import { Input } from '@/components/ui/input'
import { MAX_CAMERAS } from '@/features/cameras/layout'

interface SeletorCamerasProps {
  cameras: Camera[]
  selecionadas: string[]
  aoMudar: (ids: string[]) => void
}

function normalizar(texto: string): string {
  return texto.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
}

/** Lista das câmeras por cidade, com busca, para marcar as que entram na tela (até MAX_CAMERAS). */
export function SeletorCameras({ cameras, selecionadas, aoMudar }: SeletorCamerasProps) {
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
      <div className="min-h-0 flex-1 space-y-3 overflow-y-auto pr-1">
        {grupos.length === 0 && <p className="text-sm text-muted-foreground">Nenhuma câmera encontrada.</p>}
        {grupos.map(([grupo, lista]) => (
          <fieldset key={grupo} className="space-y-1.5">
            <legend className="mb-1 text-xs font-semibold uppercase tracking-wide text-muted-foreground">{grupo}</legend>
            {lista.map((camera) => {
              const marcada = marcadas.has(camera.id)
              const id = `selecionar-${camera.id}`
              return (
                <div key={camera.id} className="flex items-center gap-2">
                  <Checkbox
                    id={id}
                    checked={marcada}
                    disabled={!marcada && cheia}
                    onCheckedChange={(v) => alternar(camera.id, v)}
                  />
                  <label htmlFor={id} className="cursor-pointer truncate text-sm text-foreground">
                    {camera.nome}
                  </label>
                </div>
              )
            })}
          </fieldset>
        ))}
      </div>
    </div>
  )
}
