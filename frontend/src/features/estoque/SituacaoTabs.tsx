import { statusTone } from '@/lib/status'
import { cn } from '@/lib/utils'

/** Valor do banco → nome na tela. "Em estoque" é o que está livre para entregar. */
const SITUACOES = [
  { status: 'Disponível', rotulo: 'Em estoque' },
  { status: 'Indisponível', rotulo: 'Em uso' },
  { status: 'Pendente', rotulo: 'Aguardando termo' },
  { status: 'Pendente Devolução', rotulo: 'Aguardando devolução' },
  { status: 'Em Manutenção', rotulo: 'Em manutenção' },
]

interface SituacaoTabsProps {
  /** `null` = todos. */
  valor: string | null
  onMudar: (status: string | null) => void
  /** Total por situação; `undefined` enquanto carrega ou se a contagem falhar. */
  totais: Record<string, number> | undefined
}

/** Separa o que está em estoque do que está em uso, com a quantidade de cada um. */
export function SituacaoTabs({ valor, onMudar, totais }: SituacaoTabsProps) {
  const todos = totais && Object.values(totais).reduce((soma, n) => soma + n, 0)
  const opcoes = [
    { status: null, rotulo: 'Todos', total: todos },
    ...SITUACOES.map((s) => ({ ...s, total: totais && (totais[s.status] ?? 0) })),
  ]
  return (
    <div role="group" aria-label="Situação" className="grid grid-cols-2 gap-2 sm:grid-cols-3 xl:grid-cols-6">
      {opcoes.map(({ status, rotulo, total }) => {
        const ativo = valor === status
        return (
          <button
            key={rotulo}
            type="button"
            aria-pressed={ativo}
            onClick={() => onMudar(status)}
            className={cn(
              'flex flex-col items-start rounded-md border px-3 py-2.5 text-left transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
              ativo ? 'border-brand-text bg-brand-soft' : 'border-border bg-surface hover:bg-surface-alt'
            )}
          >
            <span className="num text-heading-sm font-semibold text-foreground">{total ?? '—'}</span>
            <span className="flex items-center gap-1.5 text-xs text-muted-foreground">
              {status && (
                <span
                  aria-hidden="true"
                  className="size-2 shrink-0 rounded-full"
                  style={{ backgroundColor: `var(--status-${statusTone(status)})` }}
                />
              )}
              {rotulo}
            </span>
          </button>
        )
      })}
    </div>
  )
}
