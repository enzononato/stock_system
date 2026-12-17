import { useMemo, useState } from 'react'
import { useQuery } from '@tanstack/react-query'
import { Maximize2 } from 'lucide-react'
import { listarCameras, type Camera } from '@/api/cameras'
import { PageHeader } from '@/components/layout/PageHeader'
import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { PlayerCamera } from '@/features/cameras/PlayerCamera'
import { cn } from '@/lib/utils'

interface Grupo {
  nome: string
  cameras: Camera[]
}

/** Agrupa mantendo a ordem em que os grupos aparecem na lista da ponte. */
function agrupar(cameras: Camera[]): Grupo[] {
  const grupos: Grupo[] = []
  for (const camera of cameras) {
    let grupo = grupos.find((g) => g.nome === camera.grupo)
    if (!grupo) {
      grupo = { nome: camera.grupo, cameras: [] }
      grupos.push(grupo)
    }
    grupo.cameras.push(camera)
  }
  return grupos
}

export default function CamerasPage() {
  const consulta = useQuery({ queryKey: ['cameras'], queryFn: listarCameras, staleTime: 5 * 60_000 })
  const grupos = useMemo(() => agrupar(consulta.data ?? []), [consulta.data])
  const [grupoEscolhido, setGrupoEscolhido] = useState<string | null>(null)
  const [ampliada, setAmpliada] = useState<Camera | null>(null)
  const atual = grupos.find((g) => g.nome === grupoEscolhido) ?? grupos[0]

  return (
    <div className="space-y-5">
      <PageHeader
        eyebrow="Segurança"
        eyebrowDetail="Ao vivo"
        title="Câmeras"
        description="Imagens ao vivo das câmeras da empresa. Só as câmeras do grupo aberto transmitem, para não pesar na internet."
      />

      {consulta.isLoading && <LoadingState />}
      {consulta.isError && <ErrorState error={consulta.error} onRetry={() => consulta.refetch()} />}
      {consulta.isSuccess && grupos.length === 0 && (
        <EmptyState title="Nenhuma câmera cadastrada" description="A lista vem do computador das câmeras, no CPD." />
      )}

      {atual && (
        <>
          <div role="tablist" aria-label="Grupos de câmeras" className="flex flex-wrap gap-2">
            {grupos.map((g) => {
              const selecionado = g.nome === atual.nome
              return (
                <button
                  key={g.nome}
                  type="button"
                  role="tab"
                  aria-selected={selecionado}
                  onClick={() => setGrupoEscolhido(g.nome)}
                  className={cn(
                    'h-8 rounded-sm border px-3 text-sm font-medium transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
                    selecionado
                      ? 'border-primary bg-primary text-primary-foreground'
                      : 'border-border bg-surface-alt text-foreground hover:bg-muted'
                  )}
                >
                  {g.nome} ({g.cameras.length})
                </button>
              )
            })}
          </div>

          <ul
            role="list"
            aria-label={`Câmeras do grupo ${atual.nome}`}
            className="grid gap-3 sm:grid-cols-2 xl:grid-cols-3"
          >
            {atual.cameras.map((camera) => (
              <li key={camera.id} className="surface-panel overflow-hidden p-0">
                <PlayerCamera src={camera.id} titulo={camera.nome} />
                <div className="flex items-center justify-between gap-2 px-3 py-2">
                  <span className="truncate text-sm font-medium text-foreground">{camera.nome}</span>
                  <button
                    type="button"
                    onClick={() => setAmpliada(camera)}
                    aria-label={`Ampliar ${camera.nome}`}
                    title="Ampliar"
                    className="grid size-8 place-items-center rounded-sm text-muted-foreground hover:bg-muted hover:text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                  >
                    <Maximize2 className="size-4" aria-hidden="true" />
                  </button>
                </div>
              </li>
            ))}
          </ul>
        </>
      )}

      <Dialog open={ampliada !== null} onOpenChange={(aberto) => !aberto && setAmpliada(null)}>
        <DialogContent className="max-w-5xl">
          <DialogHeader>
            <DialogTitle>{ampliada?.nome}</DialogTitle>
            <DialogDescription>Imagem principal, ao vivo.</DialogDescription>
          </DialogHeader>
          {ampliada && (
            <PlayerCamera
              src={`${ampliada.id}_hd`}
              titulo={ampliada.nome}
              permiteSom
              permiteFala={ampliada.fala === true}
            />
          )}
        </DialogContent>
      </Dialog>
    </div>
  )
}
