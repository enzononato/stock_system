import { useQuery } from '@tanstack/react-query'
import { listarLinks } from '@/api/zabbix'
import { FaixaHistorico } from '@/components/ui/FaixaHistorico'
import { StatusPill } from '@/components/ui/StatusPill'
import { formatarPct } from '@/features/sites/sites'
import { getErrorMessage } from '@/lib/api-error'
import { formatarResposta, rotuloSituacao } from './monitoramento'

/** Links de internet nas últimas 24 horas: quedas, resposta e tempo no ar. */
export function LinksUltimoDia() {
  const { data, isLoading, error } = useQuery({
    queryKey: ['zabbix', 'links'],
    queryFn: listarLinks,
    refetchInterval: 5 * 60_000,
    retry: false,
  })
  if (!data) return <p className="py-4 text-body-sm text-muted-foreground">{isLoading ? 'Lendo as últimas 24 horas...' : getErrorMessage(error)}</p>
  if (data.length === 0) return <p className="py-4 text-body-sm text-muted-foreground">Nenhum link monitorado.</p>
  // O link com mais queda aparece primeiro.
  const links = [...data].sort((a, b) => (a.disponibilidade_pct ?? 101) - (b.disponibilidade_pct ?? 101))
  return (
    <ul className="divide-y divide-border">
      {links.map(({ equipamento, disponibilidade_pct, serie }) => {
        const { texto, tom } = rotuloSituacao(equipamento)
        return (
          <li key={equipamento.id} className="space-y-2 py-3 first:pt-0 last:pb-0">
            <div className="flex flex-wrap items-center justify-between gap-x-3 gap-y-1">
              <span className="flex min-w-0 items-center gap-2">
                <span className="truncate text-sm font-semibold">{equipamento.nome}</span>
                <StatusPill status={texto} tone={tom} />
              </span>
              <span className="num text-body-sm text-muted-foreground">
                <strong className="font-semibold text-foreground">{formatarPct(disponibilidade_pct)}</strong> no ar, {formatarResposta(equipamento.latencia_ms)}
              </span>
            </div>
            <FaixaHistorico serie={serie} nome={equipamento.nome} className="h-7" />
          </li>
        )
      })}
    </ul>
  )
}
