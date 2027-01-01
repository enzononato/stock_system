import { useState, type FormEvent } from 'react'
import { useParams } from 'react-router-dom'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { isAxiosError } from 'axios'
import { responderChamado, verMeuChamado, type ChamadoPortal } from '@/api/portal'
import { Button } from '@/components/ui/button'
import { Label } from '@/components/ui/label'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { toast } from '@/components/ui/toast'
import { CATEGORIAS, STATUS } from '@/features/chamados/rotulos'
import { textareaClass } from '@/features/monitoramento/FiltroSelect'
import { getErrorMessage } from '@/lib/api-error'
import { cn, formatDateTime } from '@/lib/utils'
import { CHAVE_PORTAL } from './chave'
import { VoltarAosMeus } from './VoltarAosMeus'

export function Conversa() {
  const id = Number(useParams().id)
  const chave = [...CHAVE_PORTAL, 'chamado', id]
  const { data: chamado, error, refetch } = useQuery({
    queryKey: chave,
    queryFn: () => verMeuChamado(id),
    enabled: Number.isInteger(id),
    retry: false,
    refetchInterval: 30_000,
  })

  if (!Number.isInteger(id) || (isAxiosError(error) && error.response?.status === 404)) {
    return (
      <div className="space-y-4">
        <VoltarAosMeus />
        <EmptyState title="Chamado não encontrado" description="Confira se ele aparece na sua lista." />
      </div>
    )
  }
  if (!chamado) return error ? <ErrorState error={error} onRetry={() => void refetch()} /> : <LoadingState label="Carregando chamado..." />

  return (
    <div className="space-y-6">
      <VoltarAosMeus />
      <header className="space-y-2">
        <StatusPill status={STATUS[chamado.status].rotulo} tone={STATUS[chamado.status].tom} />
        <h1 className="break-words text-heading-lg font-semibold tracking-tight">{chamado.titulo}</h1>
        <p className="text-sm text-muted-foreground">
          Chamado {chamado.id}, {CATEGORIAS[chamado.categoria].toLowerCase()}, aberto em {formatDateTime(chamado.aberto_em)}
          {chamado.item_descricao && `. ${chamado.item_descricao}`}
        </p>
        {chamado.descricao && <p className="whitespace-pre-wrap break-words pt-1">{chamado.descricao}</p>}
      </header>
      <Passos passos={chamado.passos} />
      <Resposta key={chamado.status} chamado={chamado} chave={chave} />
    </div>
  )
}

function Passos({ passos }: { passos: ChamadoPortal['passos'] }) {
  if (passos.length === 0) return <p className="text-sm text-muted-foreground">A TI já recebeu. A resposta aparece aqui e chega no seu e-mail.</p>
  return (
    <ol aria-label="Conversa" className="space-y-3">
      {passos.map((p, i) => (
        <li key={i} className={cn('surface-panel w-fit min-w-[60%] max-w-[90%] px-4 py-3', p.meu && 'ml-auto bg-muted')}>
          <div className="flex flex-wrap items-center gap-x-2 gap-y-1 text-sm">
            <span className="font-semibold">{p.meu ? 'Você' : 'TI'}</span>
            {p.para_status && !p.meu && <StatusPill status={STATUS[p.para_status].rotulo} tone={STATUS[p.para_status].tom} />}
            <time dateTime={p.ocorrido_em} className="ml-auto text-muted-foreground">
              {formatDateTime(p.ocorrido_em)}
            </time>
          </div>
          {p.texto && <p className="mt-1.5 whitespace-pre-wrap break-words">{p.texto}</p>}
        </li>
      ))}
    </ol>
  )
}

function Resposta({ chamado, chave }: { chamado: ChamadoPortal; chave: readonly unknown[] }) {
  const queryClient = useQueryClient()
  const [texto, setTexto] = useState('')
  const resolvido = chamado.status === 'resolvido'
  const enviar = useMutation({
    mutationFn: () => responderChamado(chamado.id, texto.trim(), resolvido),
    onSuccess: (novo) => {
      setTexto('')
      queryClient.setQueryData(chave, novo)
      void queryClient.invalidateQueries({ queryKey: [...CHAVE_PORTAL, 'chamados'] })
    },
    // O texto continua no campo para tentar de novo.
    onError: (erro) => toast(getErrorMessage(erro, 'A resposta não foi enviada. Tente de novo.'), 'error'),
  })

  if (chamado.status === 'cancelado') {
    return <p className="text-sm text-muted-foreground">Este chamado foi cancelado. Se ainda precisar, abra outro chamado.</p>
  }

  function aoEnviar(e: FormEvent) {
    e.preventDefault()
    if (!enviar.isPending) enviar.mutate()
  }

  return (
    <form className="space-y-2" onSubmit={aoEnviar}>
      <Label htmlFor="portal-resposta">{resolvido ? 'Não resolveu? Conte o que continua acontecendo' : 'Sua resposta'}</Label>
      <textarea
        id="portal-resposta"
        rows={3}
        maxLength={2000}
        required
        className={cn(textareaClass, 'text-base')}
        value={texto}
        onChange={(e) => setTexto(e.target.value)}
      />
      <Button type="submit" size="lg" variant={resolvido ? 'outline' : 'default'} className="w-full sm:w-auto" loading={enviar.isPending} disabled={!texto.trim()}>
        {resolvido ? 'Não resolveu' : 'Responder'}
      </Button>
    </form>
  )
}
