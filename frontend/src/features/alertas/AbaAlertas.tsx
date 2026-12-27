import { useState } from 'react'
import { keepPreviousData, useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { CircleCheck, Pencil, Plus, Trash2, TriangleAlert } from 'lucide-react'
import { Link } from 'react-router-dom'
import { apagarLimite, listarHistoricoAlertas, type AlertaRede, type Limite } from '@/api/alertas'
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from '@/components/ui/alert-dialog'
import { Button } from '@/components/ui/button'
import { Pagination } from '@/components/ui/Pagination'
import { Quadro } from '@/components/ui/Quadro'
import { ErrorState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { toast } from '@/components/ui/toast'
import { haQuanto } from '@/features/monitoramento/monitoramento'
import { getErrorMessage } from '@/lib/api-error'
import { cn } from '@/lib/utils'
import { DestinatariosAlertas } from './DestinatariosAlertas'
import { LimiteFormDialog } from './LimiteFormDialog'
import {
  GRAVIDADES_ALERTA,
  MEDIDAS,
  ORDEM_MEDIDAS,
  conferenciaParada,
  duracao,
  fraseLimite,
  useAlertas,
  useLimites,
} from './alertas'

const POR_PAGINA = 10

function quando(iso: string): string {
  return new Date(iso).toLocaleString('pt-BR', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }).replace(',', ' às')
}

/** O que passou do limite agora, os limites cadastrados, quem é avisado e o que já se resolveu. */
export function AbaAlertas({ podeEditar }: { podeEditar: boolean }) {
  const ativos = useAlertas()
  return (
    <div className="grid items-start gap-4 xl:grid-cols-12">
      <Quadro
        titulo="Acontecendo agora"
        descricao={
          ativos.data?.conferido_em
            ? `Conferido às ${new Date(ativos.data.conferido_em).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })}.`
            : undefined
        }
        className="xl:col-span-12"
      >
        {ativos.data && conferenciaParada(ativos.data.conferido_em) && (
          <p role="status" className="mb-3 flex items-start gap-2 rounded-md bg-surface-alt px-3 py-2.5 text-sm">
            <TriangleAlert className="mt-0.5 size-4 shrink-0" style={{ color: 'var(--status-maintenance)' }} aria-hidden="true" />
            Os limites não estão sendo conferidos agora. Se acabou de ligar o sistema, espere um minuto; se continuar, avise quem cuida do servidor.
          </p>
        )}
        {ativos.data ? (
          <Ativos alertas={ativos.data.alertas} />
        ) : ativos.isError ? (
          <ErrorState error={ativos.error} onRetry={() => ativos.refetch()} className="py-6" />
        ) : (
          <p className="py-2 text-body-sm text-muted-foreground">Carregando...</p>
        )}
      </Quadro>
      <Limites podeEditar={podeEditar} />
      <div className="min-w-0 space-y-4 xl:col-span-5">
        <Quadro titulo="E-mails avisados" descricao="Recebem quando um alerta começa e quando volta ao normal.">
          <DestinatariosAlertas podeEditar={podeEditar} />
        </Quadro>
        <Historico />
      </div>
    </div>
  )
}

function Ativos({ alertas }: { alertas: AlertaRede[] }) {
  if (alertas.length === 0)
    return (
      <p className="flex items-center gap-2 py-1 text-sm">
        <CircleCheck className="size-5" style={{ color: 'var(--status-available)' }} aria-hidden="true" />
        Nada passou do limite.
      </p>
    )
  return (
    <ul className="divide-y divide-border">
      {alertas.map((a) => {
        const { texto, tom } = GRAVIDADES_ALERTA[a.gravidade]
        return (
          <li key={a.id} className="flex flex-wrap items-start gap-x-4 gap-y-1.5 py-3 first:pt-0 last:pb-0">
            <TriangleAlert className="mt-0.5 size-5 shrink-0" style={{ color: `var(--status-${tom})` }} aria-hidden="true" />
            <div className="min-w-0 flex-1 basis-60">
              <p className="flex flex-wrap items-center gap-x-2 gap-y-1">
                <span className="text-sm font-semibold">{a.alvo_nome}</span>
                <StatusPill status={texto} tone={tom} />
              </p>
              <p className="mt-0.5 text-sm">{a.texto}</p>
              <p className="mt-0.5 text-body-sm text-muted-foreground">
                Desde {quando(a.desde)}, {haQuanto(a.desde)}
                {a.local && a.local !== a.alvo_nome && `, em ${a.local}`}
              </p>
            </div>
            {a.chamado_id && (
              <Link to={`/chamados/${a.chamado_id}`} className="text-body-sm font-medium text-brand-text hover:underline">
                Chamado #{a.chamado_id}
              </Link>
            )}
          </li>
        )
      })}
    </ul>
  )
}

function paraQuem(l: Limite): string {
  return l.alvo_nome ?? MEDIDAS[l.medida].todos
}

function Limites({ podeEditar }: { podeEditar: boolean }) {
  const queryClient = useQueryClient()
  const [formAberto, setFormAberto] = useState(false)
  const [editando, setEditando] = useState<Limite | null>(null)
  const [apagando, setApagando] = useState<Limite | null>(null)
  const { data: limites, isError, error, refetch } = useLimites()
  const apagar = useMutation({
    mutationFn: apagarLimite,
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ['alertas'] })
      toast('Limite apagado.')
    },
    onError: (err: unknown) => toast(getErrorMessage(err, 'Erro ao apagar o limite.'), 'error'),
  })

  function abrir(limite: Limite | null) {
    setEditando(limite)
    setFormAberto(true)
  }

  // Na ordem das medidas; dentro de cada uma, o geral antes dos específicos.
  const ordenados = [...(limites ?? [])].sort(
    (a, b) => ORDEM_MEDIDAS.indexOf(a.medida) - ORDEM_MEDIDAS.indexOf(b.medida) || Number(a.alvo_id !== null) - Number(b.alvo_id !== null)
  )
  return (
    <Quadro
      titulo="Limites"
      descricao="Quando avisar. Um limite só para um equipamento vale no lugar do geral."
      className="xl:col-span-7"
      acao={
        podeEditar && (
          <Button size="sm" onClick={() => abrir(null)}>
            <Plus aria-hidden="true" />
            Novo limite
          </Button>
        )
      }
    >
      {isError ? (
        <ErrorState error={error} onRetry={() => refetch()} className="py-6" />
      ) : !limites ? (
        <p className="py-2 text-body-sm text-muted-foreground">Carregando...</p>
      ) : limites.length === 0 ? (
        <p className="py-2 text-body-sm text-muted-foreground">Nenhum limite cadastrado: nada gera alerta.</p>
      ) : (
        <ul className="divide-y divide-border">
          {ordenados.map((l) => {
            const { texto, tom } = GRAVIDADES_ALERTA[l.gravidade]
            const nome = `limite de ${MEDIDAS[l.medida].nome}, ${l.alvo_nome ?? MEDIDAS[l.medida].todos.toLowerCase()}`
            const avisos = [l.avisar_email && 'e-mail', l.abrir_chamado && 'chamado'].filter(Boolean)
            return (
              <li key={l.id} className="flex flex-wrap items-center gap-x-4 gap-y-2 py-3 first:pt-0 last:pb-0">
                <div className={cn('min-w-0 flex-1 basis-56', !l.ativo && 'text-muted-foreground')}>
                  <p className="flex flex-wrap items-center gap-x-2 gap-y-1">
                    <span className="text-sm font-semibold">{MEDIDAS[l.medida].nome}</span>
                    {l.ativo ? <StatusPill status={texto} tone={tom} /> : <StatusPill status="Desligado" tone="neutral" />}
                  </p>
                  <p className="mt-0.5 text-sm">{fraseLimite(l)}</p>
                  <p className="mt-0.5 text-body-sm text-muted-foreground">
                    <span>{paraQuem(l)}</span>
                    {avisos.length > 0 && <span>{`. Avisa por ${avisos.join(' e ')}`}</span>}
                  </p>
                </div>
                {podeEditar && (
                  <div className="-ml-3 flex sm:ml-0">
                    <Button size="sm" variant="ghost" aria-label={`Editar ${nome}`} onClick={() => abrir(l)}>
                      <Pencil size={14} />
                      Editar
                    </Button>
                    <Button size="sm" variant="ghost" aria-label={`Apagar ${nome}`} onClick={() => setApagando(l)}>
                      <Trash2 size={14} />
                      Apagar
                    </Button>
                  </div>
                )}
              </li>
            )
          })}
        </ul>
      )}
      <LimiteFormDialog open={formAberto} onOpenChange={setFormAberto} limite={editando} />
      <AlertDialog open={apagando !== null} onOpenChange={(aberto) => !aberto && setApagando(null)}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Apagar este limite?</AlertDialogTitle>
            <AlertDialogDescription>
              O sistema deixa de avisar por ele. Para parar só por um tempo, edite e desmarque “Limite ligado”.
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Cancelar</AlertDialogCancel>
            <AlertDialogAction onClick={() => apagando && apagar.mutate(apagando.id)}>Apagar</AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </Quadro>
  )
}

function Historico() {
  const [pagina, setPagina] = useState(1)
  const { data, isFetching } = useQuery({
    queryKey: ['alertas', 'historico', pagina],
    queryFn: () => listarHistoricoAlertas(POR_PAGINA, (pagina - 1) * POR_PAGINA),
    placeholderData: keepPreviousData,
    refetchInterval: 60_000,
    meta: { avisarFalha: true },
  })
  return (
    <Quadro titulo="Já resolvidos" descricao="Do mais recente ao mais antigo.">
      {!data ? (
        <p className="py-2 text-body-sm text-muted-foreground">Carregando...</p>
      ) : data.total === 0 ? (
        <p className="py-2 text-body-sm text-muted-foreground">Nenhum alerta até hoje.</p>
      ) : (
        <div className="space-y-4">
          <ul className="divide-y divide-border">
            {data.items.map((a) => (
              <li key={a.id} className="py-2.5 first:pt-0 last:pb-0">
                <p className="text-sm font-semibold">{a.alvo_nome}</p>
                <p className="text-body-sm text-muted-foreground">
                  {MEDIDAS[a.medida].nome}
                  {a.pior_valor !== null && MEDIDAS[a.medida].unidade && ` chegou a ${a.pior_valor}${MEDIDAS[a.medida].unidade === '%' ? '%' : ' ms'}`}
                  {`. ${quando(a.desde)}`}
                  {a.encerrado_em && `, durou ${duracao(a.desde, a.encerrado_em)}`}
                </p>
              </li>
            ))}
          </ul>
          {data.total > POR_PAGINA && (
            <Pagination page={pagina} pageSize={POR_PAGINA} total={data.total} onPageChange={setPagina} isFetching={isFetching} />
          )}
        </div>
      )}
    </Quadro>
  )
}
