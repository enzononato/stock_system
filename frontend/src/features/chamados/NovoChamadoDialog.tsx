import { useRef, useState, type FormEvent } from 'react'
import { useMutation, useQueryClient } from '@tanstack/react-query'
import { abrirChamado, type CategoriaChamado, type Chamado, type PrioridadeChamado } from '@/api/chamados'
import { EquipamentoDoColaboradorSelect } from '@/components/acessos/EquipamentoDoColaboradorSelect'
import { ColaboradorSelect } from '@/components/colaboradores/ColaboradorSelect'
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
import { toast } from '@/components/ui/toast'
import { selectClass } from '@/features/monitoramento/FiltroSelect'
import { getErrorMessage } from '@/lib/api-error'
import { CATEGORIAS, CHAVE_CHAMADOS, PRIORIDADES } from './rotulos'

export const textareaClass =
  'w-full rounded border border-input bg-surface-alt px-3 py-2 text-sm text-foreground placeholder:text-muted-foreground focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-ring'

interface Props {
  open: boolean
  onOpenChange: (open: boolean) => void
  /** Já escolhidos quando o chamado nasce da ficha da pessoa ou do equipamento. */
  colaboradorId?: number | null
  item?: { id: number; descricao: string } | null
  onCreated?: (chamado: Chamado) => void
}

export function NovoChamadoDialog(props: Props) {
  return (
    <Dialog open={props.open} onOpenChange={props.onOpenChange}>
      <DialogContent className="max-h-[90vh] max-w-lg overflow-y-auto">
        <Formulario {...props} />
      </DialogContent>
    </Dialog>
  )
}

function Formulario({ onOpenChange, colaboradorId = null, item = null, onCreated }: Props) {
  const queryClient = useQueryClient()
  const [titulo, setTitulo] = useState('')
  const [categoria, setCategoria] = useState<CategoriaChamado | ''>('')
  const [prioridade, setPrioridade] = useState<PrioridadeChamado>('normal')
  const [descricao, setDescricao] = useState('')
  const [pessoaId, setPessoaId] = useState<number | null>(colaboradorId)
  const [itemId, setItemId] = useState<number | null>(item?.id ?? null)
  const enviando = useRef(false)

  const abrir = useMutation({
    mutationFn: () =>
      abrirChamado({
        titulo: titulo.trim(),
        categoria: categoria as CategoriaChamado,
        prioridade,
        descricao: descricao.trim() || null,
        colaborador_id: pessoaId,
        item_id: itemId,
      }),
    onSuccess: (chamado) => {
      void queryClient.invalidateQueries({ queryKey: CHAVE_CHAMADOS })
      void queryClient.invalidateQueries({ queryKey: ['colaborador-historico'] })
      toast(`Chamado #${chamado.id} aberto.`)
      onOpenChange(false)
      onCreated?.(chamado)
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível abrir o chamado.'), 'error'),
    onSettled: () => {
      enviando.current = false
    },
  })

  const incompleto = !titulo.trim() || !categoria

  function enviar(e: FormEvent) {
    e.preventDefault()
    if (incompleto || enviando.current) return
    enviando.current = true
    abrir.mutate()
  }

  return (
    <form onSubmit={enviar} noValidate className="space-y-4">
      <DialogHeader>
        <DialogTitle>Abrir chamado</DialogTitle>
        <DialogDescription>Registre o pedido ou o problema. Só o título e o assunto são obrigatórios.</DialogDescription>
      </DialogHeader>

      <div className="flex flex-col gap-1.5">
        <Label htmlFor="chamado-titulo">O que aconteceu</Label>
        <Input
          id="chamado-titulo"
          value={titulo}
          onChange={(e) => setTitulo(e.target.value)}
          maxLength={150}
          placeholder="Ex.: Impressora do faturamento não puxa papel"
          autoFocus
        />
      </div>

      <div className="grid gap-4 sm:grid-cols-2">
        <div className="flex flex-col gap-1.5">
          <Label htmlFor="chamado-categoria">Assunto</Label>
          <select
            id="chamado-categoria"
            className={selectClass}
            value={categoria}
            onChange={(e) => setCategoria(e.target.value as CategoriaChamado)}
          >
            <option value="" disabled>
              Selecione...
            </option>
            {Object.entries(CATEGORIAS).map(([valor, rotulo]) => (
              <option key={valor} value={valor}>
                {rotulo}
              </option>
            ))}
          </select>
        </div>
        <div className="flex flex-col gap-1.5">
          <Label htmlFor="chamado-prioridade">Prioridade</Label>
          <select
            id="chamado-prioridade"
            className={selectClass}
            value={prioridade}
            onChange={(e) => setPrioridade(e.target.value as PrioridadeChamado)}
          >
            {Object.entries(PRIORIDADES).map(([valor, { rotulo }]) => (
              <option key={valor} value={valor}>
                {rotulo}
              </option>
            ))}
          </select>
        </div>
      </div>

      <div className="flex flex-col gap-1.5" role="group" aria-labelledby="chamado-pessoa">
        <Label id="chamado-pessoa">Quem pediu</Label>
        <ColaboradorSelect
          value={pessoaId}
          onChange={(c) => {
            setPessoaId(c?.id ?? null)
            // O equipamento escolhido era da pessoa anterior; o que veio da ficha dele continua.
            setItemId(item?.id ?? null)
          }}
        />
      </div>

      {item ? (
        <p className="text-sm">
          Equipamento: <span className="font-semibold">{item.descricao}</span>
        </p>
      ) : (
        pessoaId !== null && (
          <div className="flex flex-col gap-1.5">
            <Label htmlFor="chamado-item">Equipamento com a pessoa</Label>
            <EquipamentoDoColaboradorSelect id="chamado-item" colaboradorId={pessoaId} value={itemId} onChange={setItemId} />
          </div>
        )
      )}

      <div className="flex flex-col gap-1.5">
        <Label htmlFor="chamado-descricao">Detalhes</Label>
        <textarea
          id="chamado-descricao"
          rows={4}
          maxLength={2000}
          className={textareaClass}
          value={descricao}
          onChange={(e) => setDescricao(e.target.value)}
          placeholder="Mensagem de erro, desde quando, o que já foi tentado. Nunca escreva senhas aqui."
        />
      </div>

      <DialogFooter>
        <Button type="button" variant="outline" onClick={() => onOpenChange(false)}>
          Cancelar
        </Button>
        <Button type="submit" loading={abrir.isPending} disabled={incompleto}>
          Abrir chamado
        </Button>
      </DialogFooter>
    </form>
  )
}
