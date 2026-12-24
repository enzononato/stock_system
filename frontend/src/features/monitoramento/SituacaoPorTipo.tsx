import type { EquipamentoMonitorado } from '@/api/zabbix'
import { cn } from '@/lib/utils'
import { resumirTipos } from './monitoramento'

interface SituacaoPorTipoProps {
  equipamentos: EquipamentoMonitorado[]
  /** Tipo em destaque (o filtro atual). */
  selecionado?: string
  onSelect: (tipo: string) => void
}

/** Um quadro por tipo de equipamento: quantos estão no ar. O clique abre a lista do tipo. */
export function SituacaoPorTipo({ equipamentos, selecionado, onSelect }: SituacaoPorTipoProps) {
  return (
    <ul aria-label="Situação por tipo" className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-6">
      {resumirTipos(equipamentos).map(({ tipo, total, noAr, fora, alerta }) => (
        <li key={tipo}>
          <button
            type="button"
            aria-pressed={selecionado === tipo}
            onClick={() => onSelect(tipo)}
            className={cn(
              'flex h-full w-full flex-col gap-0.5 rounded-md border bg-surface px-4 py-3 text-left transition-colors hover:bg-surface-alt focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
              selecionado === tipo ? 'border-foreground' : 'border-border'
            )}
          >
            <span className="text-caption text-muted-foreground">{tipo}</span>
            <span className="flex items-baseline gap-1.5">
              <span className="num font-mono text-heading-lg font-semibold tracking-tight text-foreground">{noAr}</span>
              <span className="text-body-sm text-muted-foreground">de {total} no ar</span>
            </span>
            {alerta && (
              <span className="text-body-sm font-semibold" style={{ color: 'var(--status-danger)' }}>
                {fora} fora do ar
              </span>
            )}
          </button>
        </li>
      ))}
    </ul>
  )
}
