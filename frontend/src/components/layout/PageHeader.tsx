import type { ReactNode } from 'react'
import { cn } from '@/lib/utils'

interface PageHeaderProps {
  /** Título principal da página, renderizado como <h1>. */
  title: ReactNode
  /** Frase curta: o que a tela mostra agora ou o que se faz nela. */
  description?: ReactNode
  /** Slot opcional para botões de ação (ex.: "Nova linha", "Exportar"). */
  actions?: ReactNode
  className?: string
}

/** Cabeçalho de página. A área (Equipamentos, Relatórios...) já aparece no caminho do topo. */
export function PageHeader({ title, description, actions, className }: PageHeaderProps) {
  return (
    <div className={cn('flex flex-col gap-4 sm:flex-row sm:items-start sm:justify-between', className)}>
      <div className="min-w-0">
        <h1 className="text-heading-lg text-foreground">{title}</h1>
        {description && <p className="mt-1 max-w-[75ch] text-body text-muted-foreground">{description}</p>}
      </div>
      {actions && <div className="flex flex-wrap items-center gap-2">{actions}</div>}
    </div>
  )
}

interface PanelHeaderProps {
  /** Rótulo da faixa de legenda do painel (ex.: "Filtros de Consulta"). */
  title: ReactNode
  description?: ReactNode
  /** Slot opcional para ações alinhadas à direita da faixa (ex.: um botão de atualizar). */
  actions?: ReactNode
  className?: string
}

/**
 * Faixa de legenda usada no topo de painéis (filtros, formulários, listas)
 * para dar a cada bloco uma identidade nomeada, no mesmo padrão tipográfico
 * do `PageHeader`, em escala menor.
 */
export function PanelHeader({ title, description, actions, className }: PanelHeaderProps) {
  return (
    <div className={cn('border-b border-border pb-2.5 flex items-center justify-between gap-3', className)}>
      <div>
        <span className="text-body font-semibold text-foreground">{title}</span>
        {description && <p className="text-body-sm text-muted-foreground mt-1">{description}</p>}
      </div>
      {actions && <div className="flex items-center gap-2 shrink-0">{actions}</div>}
    </div>
  )
}
