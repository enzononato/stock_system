import { useEffect, useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { getColaborador, getColaboradorPorCpf } from '@/api/colaboradores'
import { solicitarTermo } from '@/api/termos'
import { ColaboradorEmailField } from '@/components/termos/ColaboradorEmailField'
import { garantirEmailDoColaborador } from '@/components/termos/colaboradorEmail'
import { Button } from '@/components/ui/button'
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import { formatDateTime } from '@/lib/utils'

interface SolicitarAssinaturaDialogProps {
  itemId: number
  open: boolean
  onOpenChange: (open: boolean) => void
  revsignAtivo: boolean
  /** Há uma solicitação pendente que a nova vai cancelar. */
  temPendente: boolean
  /** Colaborador com o equipamento (vínculo do item); sem ele, o diálogo procura pelo CPF. */
  colaboradorId?: number | null
  cpf?: string | null
}

/** Pede a assinatura do termo do equipamento agora ou em data agendada (só com o RevSign ligado). */
export function SolicitarAssinaturaDialog({
  itemId,
  open,
  onOpenChange,
  revsignAtivo,
  temPendente,
  colaboradorId,
  cpf,
}: SolicitarAssinaturaDialogProps) {
  const queryClient = useQueryClient()
  const [modo, setModo] = useState<'agora' | 'agendar'>('agora')
  const [quando, setQuando] = useState('')
  const [email, setEmail] = useState('')

  // O e-mail que recebe o termo: o do cadastro do colaborador, que o técnico pode trocar aqui
  // (pode ser pessoal). Trocado, vai para o cadastro antes da solicitação, como no empréstimo.
  const cpfDigitos = (cpf ?? '').replace(/\D/g, '')
  const colaboradorQuery = useQuery({
    queryKey: ['colaborador', 'solicitar-termo', colaboradorId ?? null, cpfDigitos],
    queryFn: () => (colaboradorId ? getColaborador(colaboradorId) : getColaboradorPorCpf(cpfDigitos)),
    enabled: open && (!!colaboradorId || cpfDigitos.length === 11),
    retry: false,
  })
  // A consulta por CPF pode devolver alguém só da base de RH (sem cadastro local): sem id, não há onde gravar.
  const colaborador = colaboradorQuery.data?.id ? colaboradorQuery.data : null
  const carregandoColaborador = colaboradorQuery.isFetching && !colaboradorQuery.data

  useEffect(() => {
    if (open) setEmail(colaborador?.email ?? '')
  }, [open, colaborador?.id, colaborador?.email])

  const mutation = useMutation({
    mutationFn: async () => {
      if (colaborador) {
        await garantirEmailDoColaborador(colaborador, email)
        void queryClient.invalidateQueries({ queryKey: ['colaborador'] })
        void queryClient.invalidateQueries({ queryKey: ['colaboradores'] })
      }
      return solicitarTermo(itemId, modo === 'agendar' ? { agendado_para: quando } : {})
    },
    onSuccess: (termo) => {
      if (termo.status === 'agendado') {
        toast.success(`Envio agendado para ${formatDateTime(termo.agendado_para)}.`)
      } else if (termo.status === 'enviado') {
        toast.success(`Termo enviado para assinatura em ${termo.destinatario_email}.`)
      } else {
        toast.success(`Solicitação registrada para assinatura manual: ${termo.motivo ?? ''}`)
      }
      void queryClient.invalidateQueries({ queryKey: ['item-termos', itemId] })
      void queryClient.invalidateQueries({ queryKey: ['items'] })
      setModo('agora')
      setQuando('')
      onOpenChange(false)
    },
    onError: (error) => toast.error(getErrorMessage(error)),
  })

  const agendarSemData = modo === 'agendar' && !quando

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent>
        <DialogHeader>
          <DialogTitle>Solicitar assinatura do termo</DialogTitle>
          <DialogDescription>O colaborador recebe o termo do equipamento para assinar.</DialogDescription>
        </DialogHeader>

        <div className="space-y-3">
          <ColaboradorEmailField
            colaborador={colaborador}
            value={email}
            onChange={setEmail}
            disabled={mutation.isPending}
          />
          <label className="flex items-center gap-2 text-sm text-foreground">
            <input type="radio" name="modo-envio" checked={modo === 'agora'} onChange={() => setModo('agora')} />
            Enviar agora
          </label>
          <label className="flex items-center gap-2 text-sm text-foreground">
            <input
              type="radio"
              name="modo-envio"
              checked={modo === 'agendar'}
              disabled={!revsignAtivo}
              onChange={() => setModo('agendar')}
            />
            Agendar envio
          </label>
          {!revsignAtivo && (
            <p className="text-xs text-muted-foreground">Agendamento exige a integração com o RevSign ligada.</p>
          )}
          {modo === 'agendar' && (
            <Input
              type="datetime-local"
              aria-label="Data e hora do envio"
              value={quando}
              onChange={(e) => setQuando(e.target.value)}
            />
          )}
          {temPendente && (
            <p className="text-xs text-muted-foreground">A solicitação pendente deste equipamento será cancelada.</p>
          )}
        </div>

        <DialogFooter className="gap-2">
          <Button variant="outline" onClick={() => onOpenChange(false)}>
            Fechar
          </Button>
          <Button
            onClick={() => mutation.mutate()}
            disabled={agendarSemData || carregandoColaborador}
            loading={mutation.isPending}
          >
            Solicitar
          </Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  )
}
