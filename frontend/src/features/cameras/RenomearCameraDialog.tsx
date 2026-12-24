import { useEffect, useState } from 'react'
import { useMutation, useQueryClient } from '@tanstack/react-query'
import { renomearCamera, type Camera } from '@/api/cameras'
import { Button } from '@/components/ui/button'
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'

/** Troca o nome de uma câmera para todo mundo. `camera` nula = fechado. */
export function RenomearCameraDialog({ camera, aoFechar }: { camera: Camera | null; aoFechar: () => void }) {
  const queryClient = useQueryClient()
  const [nome, setNome] = useState('')

  useEffect(() => {
    if (camera) setNome(camera.nome)
  }, [camera])

  const salvar = useMutation({
    mutationFn: ({ id, novo }: { id: string; novo: string }) => renomearCamera(id, novo),
    onSuccess: async (_, { novo }) => {
      await queryClient.invalidateQueries({ queryKey: ['cameras'], exact: true })
      toast(novo ? `Câmera renomeada para "${novo}".` : 'A câmera voltou ao nome original.')
      aoFechar()
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível renomear a câmera.'), 'error'),
  })

  return (
    <Dialog open={camera !== null} onOpenChange={(aberto) => !aberto && aoFechar()}>
      <DialogContent>
        <DialogHeader>
          <DialogTitle>Renomear câmera</DialogTitle>
          <DialogDescription>
            O nome muda para todos que veem as câmeras.
            {camera?.nome_original && ` Nome original: ${camera.nome_original}.`}
          </DialogDescription>
        </DialogHeader>
        <form
          id="form-renomear-camera"
          onSubmit={(e) => {
            e.preventDefault()
            if (camera && nome.trim()) salvar.mutate({ id: camera.id, novo: nome.trim() })
          }}
          className="space-y-2"
        >
          <Label htmlFor="nome-camera">Nome da câmera</Label>
          <Input id="nome-camera" value={nome} maxLength={80} onChange={(e) => setNome(e.target.value)} autoFocus />
        </form>
        <DialogFooter>
          {camera?.nome_original && (
            <Button
              type="button"
              variant="ghost"
              disabled={salvar.isPending}
              onClick={() => salvar.mutate({ id: camera.id, novo: '' })}
            >
              Usar o nome original
            </Button>
          )}
          <Button type="button" variant="outline" onClick={aoFechar}>
            Cancelar
          </Button>
          <Button type="submit" form="form-renomear-camera" disabled={!nome.trim()} loading={salvar.isPending}>
            Salvar
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  )
}
