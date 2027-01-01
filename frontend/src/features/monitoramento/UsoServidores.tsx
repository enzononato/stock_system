import { useQuery } from '@tanstack/react-query'
import { listarServidores, type Servidor } from '@/api/zabbix'
import { limiteDe, useLimites } from '@/features/alertas/alertas'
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
  const { data: limites } = useLimites()
  if (!data) return <p className="py-4 text-body-sm text-muted-foreground">{isLoading ? 'Lendo os servidores...' : getErrorMessage(error)}</p>
  if (data.length === 0) return <p className="py-4 text-body-sm text-muted-foreground">Nenhum servidor monitorado.</p>
  return (
    <ul className="grid gap-x-10 xl:grid-cols-2">
      {[...data].sort((a, b) => maiorUso(b) - maiorUso(a)).map((s) => {
        const { texto, tom } = rotuloSituacao(s.equipamento)
        const disco = s.discos[0]
        return (
          <li key={s.equipamento.id} className="grid items-center gap-x-4 gap-y-2 border-b border-border py-3 sm:grid-cols-[minmax(0,1fr)_minmax(0,1.6fr)]">
            <span className="flex min-w-0 items-center gap-2">
              <span className="truncate text-sm font-semibold">{s.equipamento.nome}</span>
              {s.equipamento.situacao !== 'no_ar' && <StatusPill status={texto} tone={tom} />}
            </span>
            <span className="grid grid-cols-3 gap-3">
              <Medidor rotulo="Processador" pct={s.cpu_pct} limite={limiteDe(limites, 'processador', s.equipamento.id)} />
              <Medidor rotulo="Memória" pct={s.memoria_pct} limite={limiteDe(limites, 'memoria', s.equipamento.id)} />
              <Medidor
                rotulo={disco ? `Disco ${disco.nome}` : 'Disco'}
                pct={disco?.usado_pct ?? null}
                limite={limiteDe(limites, 'disco', s.equipamento.id)}
                detalhe={s.discos.map((d) => `${d.nome} ${d.usado_pct}%`).join(', ')}
              />
            </span>
          </li>
        )
      })}
    </ul>
  )
}

/** Sem limite cadastrado, o medidor avisa a partir daqui. */
const LIMITE_PADRAO = 90
/** Faltando isto para o limite, a cor já muda. */
const FOLGA = 10

interface MedidorProps {
  rotulo: string
  pct: number | null
  /** Limite cadastrado: marcado na barra e usado nas cores. */
  limite?: number | null
  detalhe?: string
}

function Medidor({ rotulo, pct, limite, detalhe }: MedidorProps) {
  const teto = limite ?? LIMITE_PADRAO
  const cor = pct === null || pct < teto - FOLGA ? 'var(--serie-1)' : pct < teto ? 'var(--status-maintenance)' : 'var(--status-danger)'
  const passou = pct !== null && limite != null && pct >= limite
  const titulo = [
    `${rotulo}: ${pct === null ? 'sem leitura' : `${pct}%`}${passou ? `, acima do limite de ${limite}%` : limite != null ? `, limite de ${limite}%` : ''}`,
    detalhe,
  ].filter(Boolean).join('. ')
  return (
    <span className="min-w-0" title={titulo}>
      <span className="flex items-baseline justify-between gap-1">
        <span className="truncate text-xs text-muted-foreground">{rotulo}</span>
        <span className="num text-xs font-semibold">{pct === null ? '—' : `${pct}%`}</span>
      </span>
      <span className="relative mt-1 block" aria-hidden="true">
        <span className="block h-1.5 overflow-hidden rounded-full bg-surface-alt">
          <span className="block h-full rounded-full" style={{ width: `${pct ?? 0}%`, backgroundColor: cor }} />
        </span>
        {limite != null && <span className="absolute -inset-y-0.5 w-0.5 bg-foreground" style={{ left: `calc(${limite}% - 1px)` }} />}
      </span>
    </span>
  )
}
