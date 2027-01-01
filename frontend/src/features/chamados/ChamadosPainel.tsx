import { useQuery } from '@tanstack/react-query'
import { Link } from 'react-router-dom'
import { listarChamados } from '@/api/chamados'
import { StatusPill } from '@/components/ui/StatusPill'
import { haQuanto } from '@/features/monitoramento/monitoramento'
import { upper } from '@/lib/format'
import { textoPrazo } from './prazo'
import { CHAVE_CHAMADOS, PRIORIDADES, STATUS } from './rotulos'

const FILTROS = { situacao: 'abertos', limit: 5 } as const

/** Os cinco chamados que vêm primeiro na fila. */
export function ChamadosPainel() {
  const { data, isError } = useQuery({
    queryKey: [...CHAVE_CHAMADOS, 'lista', FILTROS],
    queryFn: () => listarChamados(FILTROS),
    refetchInterval: 60_000,
    retry: false,
  })
  if (!data) {
    return (
      <p className="py-2 text-body-sm text-muted-foreground">
        {isError ? 'Não foi possível carregar os chamados.' : 'Carregando...'}
      </p>
    )
  }
  if (data.total === 0) {
    return (
      <p className="py-2 text-body-sm text-muted-foreground">
        Nenhum chamado em aberto.{' '}
        <Link to="/chamados?novo=1" className="font-medium text-brand-text hover:underline">
          Abrir chamado
        </Link>
      </p>
    )
  }
  return (
    <>
      <ul className="divide-y divide-border">
        {data.items.map((c) => {
          const prazo = textoPrazo(c)
          const pill =
            prazo && prazo.tom !== 'neutral' ? { rotulo: prazo.texto, tom: prazo.tom }
            : PRIORIDADES[c.prioridade].tom === 'neutral' ? STATUS[c.status] : PRIORIDADES[c.prioridade]
          return (
            <li key={c.id} className="flex items-center justify-between gap-3 py-2.5 first:pt-0 last:pb-0">
              <div className="min-w-0">
                <Link
                  to={`/chamados/${c.id}`}
                  className="block truncate rounded-sm text-sm font-semibold hover:text-brand-text hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                >
                  {c.titulo}
                </Link>
                <p className="truncate text-body-sm text-muted-foreground">
                  {[c.colaborador_nome && upper(c.colaborador_nome), haQuanto(c.aberto_em)].filter(Boolean).join(', ')}
                </p>
              </div>
              <StatusPill status={pill.rotulo} tone={pill.tom} />
            </li>
          )
        })}
      </ul>
      {data.total > data.items.length && (
        <p className="mt-2 text-body-sm text-muted-foreground">E mais {data.total - data.items.length} na fila.</p>
      )}
    </>
  )
}
