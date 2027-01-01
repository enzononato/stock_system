import type { ReactNode } from 'react'
import { cn } from '@/lib/utils'

interface StatBlockProps {
  /** Rótulo curto (ex.: "Disponíveis"). */
  label: ReactNode
  /** Valor numérico (ou já formatado) em destaque, tipografia mono. */
  value: ReactNode
  /** Texto curto opcional abaixo do valor (ex.: unidade, variação). */
  hint?: ReactNode
  /** Caractere mono opcional (ex.: "#", "↑", "↓", "◯") no lugar de um ícone. */
  symbol?: ReactNode
  className?: string
}

/**
 * Um número com rótulo em cima e explicação curta embaixo.
 */
export function StatBlock({ label, value, hint, symbol, className }: StatBlockProps) {
  return (
    <div className={cn('flex flex-col gap-0.5', className)}>
      <span className="text-caption text-muted-foreground">{label}</span>
      <div className="flex flex-col gap-0.5">
        <span className="text-heading-lg font-semibold tracking-tight text-foreground num">{value}</span>
        {hint && <span className="text-body-sm text-muted-foreground">{hint}</span>}
        {symbol && <span className="text-body-lg text-muted-foreground font-mono">{symbol}</span>}
      </div>
    </div>
  )
}
