import {
  Cctv, DoorOpen, Laptop, Monitor, Network, Printer, Server, ShieldHalf, Wifi, Globe, BatteryCharging, Layers,
  type LucideIcon,
} from 'lucide-react'
import type { EquipamentoMonitorado } from '@/api/zabbix'
import { cn } from '@/lib/utils'
import { COMPUTADORES, nomeTipo, resumirTipos } from './monitoramento'

const ICONES: Record<string, LucideIcon> = {
  Links: Globe, Firewalls: ShieldHalf, Servidores: Server, 'Maquinas virtuais': Layers, Switches: Network, APs: Wifi,
  Nobreaks: BatteryCharging, Cameras: Cctv, Catracas: DoorOpen, Impressoras: Printer, PCs: Laptop,
}

interface SituacaoPorTipoProps {
  equipamentos: EquipamentoMonitorado[]
  /** Tipo em destaque (o filtro atual). */
  selecionado?: string
  onSelect: (tipo: string) => void
}

/** Um quadro por tipo de equipamento: quantos estão no ar. O clique abre a lista do tipo. */
export function SituacaoPorTipo({ equipamentos, selecionado, onSelect }: SituacaoPorTipoProps) {
  return (
    <ul aria-label="Situação por tipo" className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-4 xl:grid-cols-6">
      {resumirTipos(equipamentos).map(({ tipo, total, noAr, fora, alerta }) => {
        const Icone = ICONES[tipo] ?? Monitor
        return (
          <li key={tipo}>
            <button
              type="button"
              aria-pressed={selecionado === tipo}
              onClick={() => onSelect(tipo)}
              className={cn(
                'surface-panel flex h-full w-full flex-col gap-1 px-4 py-3 text-left transition-colors hover:bg-surface-alt focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
                selecionado === tipo && 'bg-surface-alt'
              )}
            >
              <span className="flex items-center gap-2 text-body-sm font-medium text-muted-foreground">
                <Icone className="size-4 shrink-0" aria-hidden="true" />
                <span className="truncate">{nomeTipo(tipo)}</span>
              </span>
              <span className="flex items-baseline gap-1.5">
                <span className="num text-heading-lg font-semibold tracking-tight text-foreground">{noAr}</span>
                <span className="text-body-sm text-muted-foreground">de {total} {tipo === COMPUTADORES ? 'ligados' : 'no ar'}</span>
              </span>
              <span className="mt-auto flex h-1.5 gap-px overflow-hidden rounded-full bg-surface-alt" aria-hidden="true">
                <span style={{ width: `${(100 * noAr) / total}%`, backgroundColor: 'var(--serie-1)' }} />
                {alerta && <span style={{ width: `${(100 * fora) / total}%`, backgroundColor: 'var(--status-danger)' }} />}
              </span>
              {alerta && (
                <span className="text-body-sm font-semibold" style={{ color: 'var(--status-danger)' }}>
                  {fora} fora do ar
                </span>
              )}
            </button>
          </li>
        )
      })}
    </ul>
  )
}
