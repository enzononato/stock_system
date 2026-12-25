import type { ReactNode } from 'react'
import { cn } from '@/lib/utils'

interface QuadroProps {
  titulo: string
  descricao?: string
  acao?: ReactNode
  className?: string
  children: ReactNode
}

/** Bloco com título de uma tela de acompanhamento. */
export function Quadro({ titulo, descricao, acao, className, children }: QuadroProps) {
  return (
    <section aria-label={titulo} className={cn('surface-panel min-w-0 p-4 sm:p-5', className)}>
      <div className="mb-4 flex flex-wrap items-start justify-between gap-3">
        <div className="min-w-0">
          <h2 className="text-heading-sm font-semibold">{titulo}</h2>
          {descricao && <p className="mt-0.5 text-body-sm text-muted-foreground">{descricao}</p>}
        </div>
        {acao}
      </div>
      {children}
    </section>
  )
}
