import { cn } from '@/lib/utils'

interface SeletorPeriodoProps<T extends string> {
  opcoes: { valor: T; rotulo: string }[]
  valor: T
  onChange: (periodo: T) => void
}

export function SeletorPeriodo<T extends string>({ opcoes, valor, onChange }: SeletorPeriodoProps<T>) {
  return (
    <div role="group" aria-label="Período" className="inline-flex flex-wrap gap-1 rounded-md border border-border bg-surface p-1">
      {opcoes.map((p) => (
        <button
          key={p.valor}
          type="button"
          aria-pressed={valor === p.valor}
          onClick={() => onChange(p.valor)}
          className={cn(
            'rounded px-3 py-1 text-sm focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
            valor === p.valor ? 'bg-brand-soft font-semibold text-foreground' : 'text-muted-foreground hover:bg-surface-alt'
          )}
        >
          {p.rotulo}
        </button>
      ))}
    </div>
  )
}
