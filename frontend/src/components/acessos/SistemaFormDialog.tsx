import { useState } from 'react'
import { useMutation, useQueryClient } from '@tanstack/react-query'
import { createSistema, updateSistema, type Sistema, type TipoSistema } from '@/api/acessos'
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
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import { TIPOS_SISTEMA } from './rotulos'

interface SistemaFormDialogProps {
  open: boolean
  onOpenChange: (open: boolean) => void
  /** `null` = novo sistema; senão, edição. */
  sistema: Sistema | null
}

export function SistemaFormDialog({ open, onOpenChange, sistema }: SistemaFormDialogProps) {
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-md">
        <FormBody key={sistema?.id ?? 'novo'} sistema={sistema} onClose={() => onOpenChange(false)} />
      </DialogContent>
    </Dialog>
  )
}

function FormBody({ sistema, onClose }: { sistema: Sistema | null; onClose: () => void }) {
  const queryClient = useQueryClient()
  const [nome, setNome] = useState(sistema?.nome ?? '')
  const [descricao, setDescricao] = useState(sistema?.descricao ?? '')
  const [tipo, setTipo] = useState<TipoSistema | null>(sistema?.tipo ?? null)
  const [endereco, setEndereco] = useState(sistema?.endereco ?? '')
  const [suporte, setSuporte] = useState(sistema?.suporte ?? '')
  const dados = {
    nome: nome.trim(),
    descricao: descricao.trim() || null,
    tipo,
    endereco: endereco.trim() || null,
    suporte: suporte.trim() || null,
  }

  const mutation = useMutation({
    mutationFn: () => (sistema ? updateSistema(sistema.id, dados) : createSistema(dados)),
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ['acessos'] })
      toast(sistema ? 'Sistema atualizado.' : 'Sistema cadastrado.')
      onClose()
    },
    onError: (err: unknown) =>
      toast(getErrorMessage(err, sistema ? 'Erro ao atualizar sistema.' : 'Erro ao cadastrar sistema.'), 'error'),
  })

  function handleSubmit(e: React.FormEvent) {
    e.preventDefault()
    if (!nome.trim()) {
      toast('Informe o nome do sistema.', 'error')
      return
    }
    mutation.mutate()
  }

  return (
    <form onSubmit={handleSubmit} noValidate className="space-y-4">
      <DialogHeader>
        <DialogTitle>{sistema ? `Editar ${sistema.nome}` : 'Novo sistema'}</DialogTitle>
        <DialogDescription>
          Sistemas do catálogo entram nos pacotes por função e na ficha de acessos dos colaboradores.
        </DialogDescription>
      </DialogHeader>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="sistema-nome">Nome *</Label>
        <Input id="sistema-nome" value={nome} onChange={(e) => setNome(e.target.value)} maxLength={100} />
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="sistema-descricao">Descrição</Label>
        <Input
          id="sistema-descricao"
          value={descricao}
          onChange={(e) => setDescricao(e.target.value)}
          maxLength={255}
        />
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="sistema-tipo">Como se usa</Label>
        <Select value={tipo ?? undefined} onValueChange={(v) => setTipo(v as TipoSistema)}>
          <SelectTrigger id="sistema-tipo">
            <SelectValue placeholder="Escolha" />
          </SelectTrigger>
          <SelectContent>
            {Object.entries(TIPOS_SISTEMA).map(([valor, t]) => (
              <SelectItem key={valor} value={valor}>
                {t.opcao}
              </SelectItem>
            ))}
          </SelectContent>
        </Select>
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="sistema-endereco">{tipo === 'site' ? 'Link do site' : 'Onde encontrar'}</Label>
        <Input
          id="sistema-endereco"
          value={endereco}
          onChange={(e) => setEndereco(e.target.value)}
          maxLength={500}
          placeholder={tipo === 'site' ? 'https://sistema.revalle.com.br' : 'Caminho do programa ou do instalador'}
        />
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="sistema-suporte">Suporte</Label>
        <Input
          id="sistema-suporte"
          value={suporte}
          onChange={(e) => setSuporte(e.target.value)}
          maxLength={150}
          placeholder="Quem chamar quando der problema"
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
