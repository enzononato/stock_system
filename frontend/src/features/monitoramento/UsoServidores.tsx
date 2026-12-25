import { useQuery } from '@tanstack/react-query'
import { listarServidores, type Servidor } from '@/api/zabbix'
import { StatusPill } from '@/components/ui/StatusPill'
import { getErrorMessage } from '@/lib/api-error'
import { rotuloSituacao } from './monitoramento'

function maiorUso(s: Servidor): number {
  return Math.max(s.cpu_pct ?? 0, s.memoria_pct ?? 0, s.discos[0]?.usado_pct ?? 0)
}

/** Processador, memória e disco mais cheio de cada servidor. O mais apertado vem primeiro. */
export function UsoServidores() {
  const { data, isLoading, error } = useQuery({
    queryKey: ['zabbix', 'servidores'],
    queryFn: listarServidores,
    refetchInterval: 60_000,
    retry: false,
  })
  if (!data) return <p className="py-4 text-body-sm text-muted-foreground">{isLoading ? 'Lendo os servidores...' : getErrorMessage(error)}</p>
  if (data.length === 0) return <p className="py-4 text-body-sm text-muted-foreground">Nenhum servidor monitorado.</p>
  return (
    <ul className="divide-y divide-border">
      {[...data].sort((a, b) => maiorUso(b) - maiorUso(a)).map((s) => {
        const { texto, tom } = rotuloSituacao(s.equipamento)
        const disco = s.discos[0]
        return (
          <li key={s.equipamento.id} className="grid items-center gap-x-4 gap-y-2 py-2.5 first:pt-0 last:pb-0 sm:grid-cols-[minmax(0,1fr)_minmax(0,1.6fr)]">
            <span className="flex min-w-0 items-center gap-2">
              <span className="truncate text-sm font-semibold">{s.equipamento.nome}</span>
              {s.equipamento.situacao !== 'no_ar' && <StatusPill status={texto} tone={tom} />}
            </span>
            <span className="grid grid-cols-3 gap-3">
              <Medidor rotulo="Processador" pct={s.cpu_pct} />
              <Medidor rotulo="Memória" pct={s.memoria_pct} />
              <Medidor
                rotulo={disco ? `Disco ${disco.nome}` : 'Disco'}
                pct={disco?.usado_pct ?? null}
                detalhe={s.discos.map((d) => `${d.nome} ${d.usado_pct}%`).join(', ')}
              />
            </span>
          </li>
        )
      })}
    </ul>
  )
}

export function Medidor({ rotulo, pct, detalhe }: { rotulo: string; pct: number | null; detalhe?: string }) {
  const cor = pct === null || pct < 80 ? 'var(--serie-1)' : pct < 90 ? 'var(--status-maintenance)' : 'var(--status-danger)'
  return (
    <span className="min-w-0" title={detalhe || undefined}>
      <span className="flex items-baseline justify-between gap-1">
        <span className="truncate text-xs text-muted-foreground">{rotulo}</span>
        <span className="num text-xs font-semibold">{pct === null ? '—' : `${pct}%`}</span>
      </span>
      <span className="mt-1 block h-1.5 overflow-hidden rounded-full bg-surface-alt" aria-hidden="true">
        <span className="block h-full rounded-full" style={{ width: `${pct ?? 0}%`, backgroundColor: cor }} />
      </span>
    </span>
  )
}
