import { cn } from '@/lib/utils'

interface QuadroFiltroProps {
  texto: string
  total: number
  ativo: boolean
  onClick: () => void
}

/** Número com rótulo que filtra a lista abaixo. */
export function QuadroFiltro({ texto, total, ativo, onClick }: QuadroFiltroProps) {
  return (
    <button
      type="button"
      aria-pressed={ativo}
      onClick={onClick}
      className={cn(
        'flex h-full w-full flex-col gap-0.5 rounded-md border bg-surface px-4 py-3 text-left transition-colors hover:bg-surface-alt focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
        ativo ? 'border-foreground' : 'border-border'
      )}
    >
      <span className="text-caption text-muted-foreground">{texto}</span>
      <span className="num font-mono text-heading-lg font-semibold tracking-tight text-foreground">{total}</span>
    </button>
  )
}
