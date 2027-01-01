import { useQuery } from '@tanstack/react-query'
import { Link } from 'react-router-dom'
import { getQuedas } from '@/api/zabbix'
import { getErrorMessage } from '@/lib/api-error'
import { formatarDuracao } from '@/lib/format'
import { nomeTipo } from './monitoramento'

const consulta = (dias: number) => ({
  queryKey: ['zabbix', 'quedas', dias],
  queryFn: () => getQuedas(dias),
  refetchInterval: 5 * 60_000,
  retry: false,
})

function Aviso({ carregando, erro }: { carregando: boolean; erro: unknown }) {
  return (
    <p className="py-2 text-body-sm text-muted-foreground">
      {carregando ? 'Contando as quedas...' : getErrorMessage(erro, 'Não foi possível contar as quedas.')}
    </p>
  )
}

/** Quem mais parou de responder no período, com o tempo somado fora do ar. */
export function MaisQuedas({ dias, limite = 10 }: { dias: number; limite?: number }) {
  const { data, isLoading, error } = useQuery(consulta(dias))
  if (!data) return <Aviso carregando={isLoading} erro={error} />
  if (data.equipamentos.length === 0) return <p className="py-2 text-body-sm text-muted-foreground">Nenhuma queda neste período.</p>
  const maior = data.equipamentos[0].quedas
  return (
    <ol aria-label="Quem mais caiu" className="space-y-2.5">
      {data.equipamentos.slice(0, limite).map(({ equipamento: e, quedas, minutos_fora }) => (
        <li key={e.id}>
          <div className="flex items-baseline justify-between gap-3 text-sm">
            <Link
              to={`/monitoramento?aba=equipamentos&tipo=${encodeURIComponent(e.tipo)}`}
              title={[nomeTipo(e.tipo), e.local].filter(Boolean).join(', ')}
              className="min-w-0 truncate rounded-sm font-medium hover:text-brand-text hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
            >
              {e.nome}
            </Link>
            <span className="num shrink-0 text-muted-foreground">
              <strong className="font-semibold text-foreground">{quedas === 1 ? '1 queda' : `${quedas} quedas`}</strong>,{' '}
              {minutos_fora < 1 ? 'menos de 1 min' : formatarDuracao(minutos_fora / 60)} fora
            </span>
          </div>
          <div aria-hidden="true" className="mt-1 h-1.5 rounded-full bg-surface-alt">
            <div className="h-full rounded-full" style={{ width: `${(quedas / maior) * 100}%`, backgroundColor: 'var(--serie-1)' }} />
          </div>
        </li>
      ))}
    </ol>
  )
}

/** Quedas somadas por dia: mostra se a rede está melhorando ou piorando. */
export function QuedasPorDia({ dias }: { dias: number }) {
  const { data, isLoading, error } = useQuery(consulta(dias))
  if (!data) return <Aviso carregando={isLoading} erro={error} />
  const maior = Math.max(1, ...data.por_dia.map((d) => d.quedas))
  const curto = (dia: string) => dia.slice(5).split('-').reverse().join('/')
  // Com 30 dias não cabe um rótulo por barra.
  const cadaRotulo = Math.ceil(data.por_dia.length / 10)
  return (
    <ul aria-label="Quedas por dia" className="flex h-44 items-stretch gap-0.5">
      {data.por_dia.map(({ dia, quedas }, i) => (
        <li key={dia} title={`${curto(dia)}: ${quedas === 1 ? '1 queda' : `${quedas} quedas`}`} className="group flex min-w-0 flex-1 flex-col items-center gap-1">
          <span className="flex w-full min-h-0 flex-1 flex-col items-center justify-end">
            {quedas > 0 && dias <= 10 && <span className="num text-xs font-semibold">{quedas}</span>}
            <span
              className="w-full max-w-8 rounded-t group-hover:opacity-80"
              style={{ height: `${(quedas / maior) * 85}%`, backgroundColor: 'var(--serie-1)' }}
            />
          </span>
          <span className="num h-4 w-full border-t border-border pt-0.5 text-center text-xs text-muted-foreground">
            <span className={i % cadaRotulo === 0 ? 'whitespace-nowrap' : 'sr-only'}>{curto(dia)}</span>
          </span>
          <span className="sr-only">{quedas} quedas</span>
        </li>
      ))}
    </ul>
  )
}
