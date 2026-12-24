import { useState } from 'react'
import { useMutation, useQueryClient } from '@tanstack/react-query'
import { salvarNivel, type NivelFalha } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { StatusPill } from '@/components/ui/StatusPill'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import type { StatusTone } from '@/lib/status'
import { selectClass } from './FiltroSelect'
import { CORES, GRAVIDADES } from './monitoramento'

interface NivelFormDialogProps {
  open: boolean
  onOpenChange: (open: boolean) => void
  /** `null` = nível novo; senão, edição. */
  nivel: NivelFalha | null
}

export function NivelFormDialog({ open, onOpenChange, nivel }: NivelFormDialogProps) {
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-md">
        <Formulario key={nivel?.id ?? 'novo'} nivel={nivel} onClose={() => onOpenChange(false)} />
      </DialogContent>
    </Dialog>
  )
}

function Formulario({ nivel, onClose }: { nivel: NivelFalha | null; onClose: () => void }) {
  const queryClient = useQueryClient()
  const [nome, setNome] = useState(nivel?.nome ?? '')
  const [descricao, setDescricao] = useState(nivel?.descricao ?? '')
  const [tom, setTom] = useState<StatusTone>(nivel?.tom ?? 'danger')
  const [severidade, setSeveridade] = useState(nivel?.severidade_min ?? 5)

  const mutation = useMutation({
    mutationFn: () =>
      salvarNivel(nivel?.id ?? null, {
        nome: nome.trim(),
        descricao: descricao.trim() || null,
        tom,
        severidade_min: severidade,
      }),
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ['zabbix'] })
      toast(nivel ? 'Nível atualizado.' : 'Nível cadastrado.')
      onClose()
    },
    onError: (err: unknown) => toast(getErrorMessage(err, 'Erro ao salvar o nível.'), 'error'),
  })

  function enviar(e: React.FormEvent) {
    e.preventDefault()
    if (!nome.trim()) {
      toast('Informe o nome do nível.', 'error')
      return
    }
    mutation.mutate()
  }

  return (
    <form onSubmit={enviar} noValidate className="space-y-4">
      <DialogHeader>
        <DialogTitle>{nivel ? `Editar ${nivel.nome}` : 'Novo nível'}</DialogTitle>
        <DialogDescription>
          O nível vale para os problemas do Zabbix a partir da gravidade escolhida, até a do nível seguinte.
        </DialogDescription>
      </DialogHeader>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="nivel-nome">Nome *</Label>
        <Input id="nivel-nome" value={nome} onChange={(e) => setNome(e.target.value)} maxLength={40} />
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="nivel-gravidade">A partir da gravidade</Label>
        <select
          id="nivel-gravidade"
          className={selectClass}
          value={severidade}
          onChange={(e) => setSeveridade(Number(e.target.value))}
        >
          {GRAVIDADES.map((g, i) => (
            <option key={g} value={i}>
              {`${i} – ${g}`}
            </option>
          )).reverse()}
        </select>
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="nivel-cor">Cor</Label>
        <div className="flex items-center gap-3">
          <select
            id="nivel-cor"
            className={selectClass}
            value={tom}
            onChange={(e) => setTom(e.target.value as StatusTone)}
          >
            {CORES.map((c) => (
              <option key={c.tom} value={c.tom}>
                {c.nome}
              </option>
            ))}
          </select>
          <StatusPill status={nome.trim() || 'Exemplo'} tone={tom} />
        </div>
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="nivel-descricao">O que fazer</Label>
        <Input
          id="nivel-descricao"
          value={descricao}
          onChange={(e) => setDescricao(e.target.value)}
          maxLength={200}
          placeholder="Ex.: atender no mesmo dia"
        />
      </div>
      <DialogFooter>
        <Button type="button" variant="outline" onClick={onClose}>
          Cancelar
        </Button>
        <Button type="submit" loading={mutation.isPending}>
          Salvar
        </Button>
      </DialogFooter>
    </form>
  )
}
