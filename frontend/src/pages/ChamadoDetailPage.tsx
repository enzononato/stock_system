import { useRef, useState, type ReactNode } from 'react'
import { Link, useParams } from 'react-router-dom'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { isAxiosError } from 'axios'
import { ArrowLeft } from 'lucide-react'
import {
  editarChamado,
  getChamado,
  registrarAndamento,
  type Andamento,
  type CategoriaChamado,
  type Chamado,
  type NovoAndamento,
  type PrioridadeChamado,
} from '@/api/chamados'
import { Button } from '@/components/ui/button'
import { Checkbox } from '@/components/ui/checkbox'
import { Label } from '@/components/ui/label'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { toast } from '@/components/ui/toast'
import { useAuth } from '@/contexts/AuthContext'
import { textoPrazo } from '@/features/chamados/prazo'
import { CATEGORIAS, CHAVE_CHAMADOS, PRIORIDADES, STATUS, estaAberto } from '@/features/chamados/rotulos'
import { selectClass, textareaClass } from '@/features/monitoramento/FiltroSelect'
import { haQuanto } from '@/features/monitoramento/monitoramento'
import { getErrorMessage } from '@/lib/api-error'
import { upper } from '@/lib/format'
import { formatDateTime } from '@/lib/utils'

const linkClass =
  'rounded-sm font-semibold text-brand-text hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring focus-visible:ring-offset-2'

/** O que falta escrever quando a pessoa encerra o chamado sem texto. */
const FALTA_TEXTO: Partial<Record<string, string>> = {
  resolvido: 'Conte como o chamado foi resolvido.',
  cancelado: 'Diga por que o chamado foi cancelado.',
}

export default function ChamadoDetailPage() {
  const id = Number(useParams().id)
  const queryClient = useQueryClient()
  const { user } = useAuth()
  const chave = [...CHAVE_CHAMADOS, 'detalhe', id]

  const { data: chamado, isLoading, error, refetch } = useQuery({
    queryKey: chave,
    queryFn: () => getChamado(id),
    enabled: Number.isInteger(id),
    retry: false,
  })

  function aplicar(novo: Chamado) {
    queryClient.setQueryData(chave, novo)
    // O detalhe já veio na resposta: só as listas e os números precisam ser relidos.
    for (const parte of ['lista', 'resumo']) void queryClient.invalidateQueries({ queryKey: [...CHAVE_CHAMADOS, parte] })
    void queryClient.invalidateQueries({ queryKey: ['colaborador-historico'] })
  }
  const aoFalhar = (erro: unknown) => toast(getErrorMessage(erro, 'Não foi possível salvar.'), 'error')
  const andar = useMutation({ mutationFn: (d: NovoAndamento) => registrarAndamento(id, d), onSuccess: aplicar, onError: aoFalhar })
  const editar = useMutation({
    mutationFn: (d: { categoria?: CategoriaChamado; prioridade?: PrioridadeChamado }) => editarChamado(id, d),
    onSuccess: aplicar,
    onError: aoFalhar,
  })

  const voltar = (
    <Link to="/chamados" className={`inline-flex items-center gap-1.5 text-sm ${linkClass}`}>
      <ArrowLeft className="size-4" aria-hidden="true" />
      Voltar aos chamados
    </Link>
  )

  if (isLoading) return <LoadingState label="Carregando chamado..." />
  if (!Number.isInteger(id) || (isAxiosError(error) && error.response?.status === 404)) {
    return (
      <div className="space-y-4">
        {voltar}
        <EmptyState title="Chamado não encontrado" description="Confira o número ou procure na lista." />
      </div>
    )
  }
  if (error || !chamado) return <ErrorState error={error} onRetry={() => void refetch()} />

  const aberto = estaAberto(chamado.status)
  const prazo = textoPrazo(chamado)
  const comigo = chamado.responsavel === user?.username

  return (
    <div className="space-y-6">
      {voltar}
      <header className="flex flex-wrap items-start justify-between gap-4 border-b border-border pb-5">
        <div className="min-w-0 space-y-2">
          <div className="flex flex-wrap items-center gap-2">
            <StatusPill status={STATUS[chamado.status].rotulo} tone={STATUS[chamado.status].tom} />
            {PRIORIDADES[chamado.prioridade].tom !== 'neutral' && (
              <StatusPill status={PRIORIDADES[chamado.prioridade].rotulo} tone={PRIORIDADES[chamado.prioridade].tom} />
            )}
            {prazo && <StatusPill status={prazo.texto} tone={prazo.tom} />}
          </div>
          <h1 className="text-heading-lg font-semibold tracking-tight">
            <span className="num font-normal text-muted-foreground">#{chamado.id}</span> {chamado.titulo}
          </h1>
          <p className="text-sm text-muted-foreground">
            Aberto por {chamado.aberto_por} {chamado.origem === 'portal' && 'pelo portal '}
            {haQuanto(chamado.aberto_em)}, em {formatDateTime(chamado.aberto_em)}
          </p>
        </div>
        {aberto && !comigo && (
          <Button loading={andar.isPending && !!andar.variables?.assumir} onClick={() => andar.mutate({ assumir: true })}>
            {chamado.responsavel ? 'Passar para mim' : 'Assumir'}
          </Button>
        )}
      </header>

      <div className="grid items-start gap-6 lg:grid-cols-[minmax(0,1fr)_18rem]">
        <div className="min-w-0 space-y-5">
          {chamado.descricao && <p className="max-w-[75ch] whitespace-pre-wrap text-sm">{chamado.descricao}</p>}
          <Andamentos andamentos={chamado.andamentos} />
          <Responder key={chamado.status} chamado={chamado} enviando={andar.isPending} onEnviar={andar.mutateAsync} />
        </div>

        <aside aria-label="Dados do chamado" className="surface-panel space-y-4 p-4 lg:order-none">
          <div className="flex flex-col gap-1.5">
            <Label htmlFor="detalhe-categoria">Assunto</Label>
            <select
              id="detalhe-categoria"
              className={selectClass}
              value={chamado.categoria}
              disabled={editar.isPending}
              onChange={(e) => editar.mutate({ categoria: e.target.value as CategoriaChamado })}
            >
              {Object.entries(CATEGORIAS).map(([valor, rotulo]) => (
                <option key={valor} value={valor}>
                  {rotulo}
                </option>
              ))}
            </select>
          </div>
          <div className="flex flex-col gap-1.5">
            <Label htmlFor="detalhe-prioridade">Prioridade</Label>
            <select
              id="detalhe-prioridade"
              className={selectClass}
              value={chamado.prioridade}
              disabled={editar.isPending}
              onChange={(e) => editar.mutate({ prioridade: e.target.value as PrioridadeChamado })}
            >
              {Object.entries(PRIORIDADES).map(([valor, { rotulo }]) => (
                <option key={valor} value={valor}>
                  {rotulo}
                </option>
              ))}
            </select>
          </div>
          <dl className="space-y-3">
            {chamado.prazo_em && chamado.status !== 'aguardando' && <Dado rotulo="Prazo">{formatDateTime(chamado.prazo_em)}</Dado>}
            <Dado rotulo="Responsável">{chamado.responsavel ?? 'Ninguém ainda'}</Dado>
            <Dado rotulo="Quem pediu">
              {chamado.colaborador_id !== null ? (
                <Link to={`/colaboradores/${chamado.colaborador_id}`} className={linkClass}>
                  {upper(chamado.colaborador_nome)}
                </Link>
              ) : (
                'Não informado'
              )}
            </Dado>
            {chamado.unidade_nome && <Dado rotulo="Unidade">{upper(chamado.unidade_nome)}</Dado>}
            {chamado.item_id !== null && (
              <Dado rotulo="Equipamento">
                <Link to={`/items/${chamado.item_id}`} className={linkClass}>
                  {chamado.item_descricao ?? `Equipamento #${chamado.item_id}`}
                </Link>
              </Dado>
            )}
            {chamado.encerrado_em && (
              <Dado rotulo="Encerrado">
                {`${formatDateTime(chamado.encerrado_em)}, por ${chamado.encerrado_por ?? '—'}`}
              </Dado>
            )}
          </dl>
        </aside>
      </div>
    </div>
  )
}

function Dado({ rotulo, children }: { rotulo: string; children: ReactNode }) {
  return (
    <div>
      <dt className="text-xs font-medium text-muted-foreground">{rotulo}</dt>
      <dd className="mt-0.5 break-words text-sm font-medium">{children}</dd>
    </div>
  )
}

function Andamentos({ andamentos }: { andamentos: Andamento[] }) {
  if (andamentos.length === 0) return <p className="text-sm text-muted-foreground">Ninguém respondeu este chamado ainda.</p>
  return (
    <ol aria-label="Andamento" className="space-y-3">
      {andamentos.map((a) => (
        <li key={a.id} className="surface-panel px-4 py-3">
          <div className="flex flex-wrap items-center gap-x-2 gap-y-1 text-body-sm">
            <span className="font-semibold">{a.por_usuario}</span>
            {a.pelo_colaborador && <span className="text-muted-foreground">quem pediu</span>}
            {a.interno && <span className="text-muted-foreground">só para a TI</span>}
            {a.para_status && <StatusPill status={STATUS[a.para_status].rotulo} tone={STATUS[a.para_status].tom} />}
            <time dateTime={a.ocorrido_em} className="ml-auto text-muted-foreground">
              {formatDateTime(a.ocorrido_em)}
            </time>
          </div>
          {a.texto && <p className="mt-1.5 max-w-[75ch] whitespace-pre-wrap text-sm">{a.texto}</p>}
        </li>
      ))}
    </ol>
  )
}

interface ResponderProps {
  chamado: Chamado
  enviando: boolean
  onEnviar: (dados: NovoAndamento) => Promise<unknown>
}

function Responder({ chamado, enviando, onEnviar }: ResponderProps) {
  const [texto, setTexto] = useState('')
  const [aviso, setAviso] = useState<string | null>(null)
  const [interno, setInterno] = useState(false)
  const campo = useRef<HTMLTextAreaElement>(null)
  const aberto = estaAberto(chamado.status)

  async function enviar(para_status?: Chamado['status']) {
    const escrito = texto.trim()
    const falta = !escrito && (para_status ? FALTA_TEXTO[para_status] : 'Escreva o comentário.')
    if (falta) {
      setAviso(falta)
      campo.current?.focus()
      return
    }
    try {
      await onEnviar({ texto: escrito || undefined, para_status, interno: interno || undefined })
      setTexto('')
      setInterno(false)
      setAviso(null)
    } catch {
      // O aviso de erro já apareceu; o texto continua no campo para tentar de novo.
    }
  }

  return (
    <div className="space-y-2">
      <Label htmlFor="chamado-resposta">{aberto ? 'Comentário ou solução' : 'Comentário'}</Label>
      <textarea
        id="chamado-resposta"
        ref={campo}
        rows={3}
        maxLength={2000}
        className={textareaClass}
        value={texto}
        aria-invalid={aviso !== null}
        aria-describedby={aviso ? 'chamado-resposta-aviso' : undefined}
        onChange={(e) => {
          setTexto(e.target.value)
          setAviso(null)
        }}
      />
      {aviso && (
        <p id="chamado-resposta-aviso" role="alert" className="text-sm text-destructive">
          {aviso}
        </p>
      )}
      {chamado.origem === 'portal' && (
        <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 pb-1">
          <Checkbox id="chamado-interno" checked={interno} onCheckedChange={setInterno} />
          <Label htmlFor="chamado-interno">Só para a TI</Label>
          <span className="text-sm text-muted-foreground">
            {interno ? 'Quem pediu não vê este texto.' : 'Quem pediu lê este texto no portal e recebe por e-mail.'}
          </span>
        </div>
      )}
      <div className="flex flex-wrap gap-2">
        {aberto ? (
          <>
            <Button disabled={enviando} onClick={() => void enviar('resolvido')}>
              Resolver
            </Button>
            <Button variant="outline" disabled={enviando} onClick={() => void enviar()}>
              Comentar
            </Button>
            {chamado.status === 'aguardando' ? (
              <Button variant="outline" disabled={enviando} onClick={() => void enviar('em_atendimento')}>
                Voltar a atender
              </Button>
            ) : (
              <Button variant="outline" disabled={enviando} onClick={() => void enviar('aguardando')}>
                Deixar aguardando
              </Button>
            )}
            <Button variant="ghost" className="sm:ml-auto" disabled={enviando} onClick={() => void enviar('cancelado')}>
              Cancelar chamado
            </Button>
          </>
        ) : (
          <>
            <Button variant="outline" disabled={enviando} onClick={() => void enviar()}>
              Comentar
            </Button>
            <Button variant="outline" disabled={enviando} onClick={() => void enviar('aberto')}>
              Reabrir
            </Button>
          </>
        )}
      </div>
    </div>
  )
}
