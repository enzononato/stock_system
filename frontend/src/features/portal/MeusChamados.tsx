import { Link } from 'react-router-dom'
import { useQuery } from '@tanstack/react-query'
import { ChevronRight, Plus } from 'lucide-react'
import { meusChamados, type ChamadoPortalResumo, type PessoaPortal } from '@/api/portal'
import { buttonVariants } from '@/components/ui/button'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { CATEGORIAS, STATUS, estaAberto } from '@/features/chamados/rotulos'
import { haQuanto } from '@/features/monitoramento/monitoramento'
import { CHAVE_PORTAL } from './chave'

/** "MARIA SOUZA" (como vem do RH) → "Maria". */
function primeiroNome(nome: string): string {
  const [primeiro] = nome.trim().toLocaleLowerCase('pt-BR').split(/\s+/)
  return primeiro.charAt(0).toLocaleUpperCase('pt-BR') + primeiro.slice(1)
}

export function MeusChamados({ pessoa }: { pessoa: PessoaPortal }) {
  const { data, error, refetch } = useQuery({
    queryKey: [...CHAVE_PORTAL, 'chamados'],
    queryFn: meusChamados,
    refetchInterval: 60_000,
  })
  const abertos = data?.filter((c) => estaAberto(c.status)) ?? []
  const encerrados = data?.filter((c) => !estaAberto(c.status)) ?? []

  return (
    <div className="space-y-6">
      <div className="flex flex-wrap items-center justify-between gap-4">
        <h1 className="text-heading-lg font-semibold tracking-tight">Olá, {primeiroNome(pessoa.nome)}</h1>
        <Link to="/ajuda/novo" className={buttonVariants({ size: 'lg', className: 'w-full sm:w-auto' })}>
          <Plus aria-hidden="true" />
          Abrir chamado
        </Link>
      </div>
      {error ? (
        <ErrorState error={error} onRetry={() => void refetch()} />
      ) : !data ? (
        <LoadingState label="Carregando seus chamados..." />
      ) : data.length === 0 ? (
        <EmptyState title="Nenhum chamado ainda" description="Algo parou de funcionar ou está faltando? Abra um chamado e a TI responde aqui." />
      ) : (
        <>
          <Lista titulo="Em aberto" chamados={abertos} />
          <Lista titulo="Encerrados" chamados={encerrados} />
        </>
      )}
    </div>
  )
}

function Lista({ titulo, chamados }: { titulo: string; chamados: ChamadoPortalResumo[] }) {
  if (chamados.length === 0) return null
  return (
    <section aria-label={titulo} className="space-y-2">
      <h2 className="text-sm font-semibold text-muted-foreground">{titulo}</h2>
      <ul className="surface-panel divide-y divide-border">
        {chamados.map((c) => (
          <li key={c.id}>
            <Link
              to={`/ajuda/${c.id}`}
              className="flex min-h-16 items-center gap-3 px-4 py-3 hover:bg-muted/60 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-inset focus-visible:ring-ring"
            >
              <span className="min-w-0 flex-1">
                <span className="block break-words font-medium">{c.titulo}</span>
                <span className="block text-sm text-muted-foreground">
                  {CATEGORIAS[c.categoria]}, atualizado {haQuanto(c.atualizado_em)}
                </span>
              </span>
              <StatusPill status={STATUS[c.status].rotulo} tone={STATUS[c.status].tom} />
              <ChevronRight className="size-4 shrink-0 text-muted-foreground" aria-hidden="true" />
            </Link>
          </li>
        ))}
      </ul>
    </section>
  )
}
