import type { EquipamentoMonitorado } from '@/api/zabbix'
import { cn } from '@/lib/utils'
import { COMPUTADORES, montarMapa, nomeTipo } from './monitoramento'

interface MapaRedeProps {
  equipamentos: EquipamentoMonitorado[]
  onSelect: (tipo: string, local: string | null) => void
}

/** Cada unidade numa linha, cada tipo numa coluna: onde falta alguém aparece sem procurar. */
export function MapaRede({ equipamentos, onSelect }: MapaRedeProps) {
  const { tipos, linhas } = montarMapa(equipamentos)
  if (linhas.length === 0) return <p className="text-body-sm text-muted-foreground">Nenhum equipamento monitorado.</p>
  return (
    <div className="relative overflow-x-auto">
      <table className="w-full border-separate border-spacing-0.5 text-sm">
        <thead>
          <tr>
            <th scope="col" className="sr-only">Unidade</th>
            {tipos.map((t) => (
              <th key={t} scope="col" className="px-1 pb-1 text-center text-xs font-medium text-muted-foreground">
                {t === COMPUTADORES ? 'PCs' : nomeTipo(t)}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {linhas.map(({ local, celulas }) => (
            <tr key={local ?? '-'}>
              <th scope="row" className="whitespace-nowrap pr-3 text-left text-body-sm font-semibold">
                {local?.replace(/-/g, ' ') ?? 'SEM UNIDADE'}
              </th>
              {tipos.map((t) => {
                const c = celulas.get(t)
                if (!c) return <td key={t} aria-label="nenhum" className="rounded-sm bg-surface-alt opacity-40" />
                const alarme = c.fora > 0 && t !== COMPUTADORES
                // Verde só quando todos responderam: sem leitura não é o mesmo que no ar.
                const certo = c.noAr === c.total && t !== COMPUTADORES
                return (
                  <td key={t} className="p-0">
                    <button
                      type="button"
                      onClick={() => onSelect(t, local)}
                      aria-label={`${nomeTipo(t)} em ${local ?? 'sem unidade'}: ${c.noAr} de ${c.total} no ar`}
                      title={`${c.noAr} de ${c.total} no ar`}
                      style={{
                        backgroundColor: alarme ? 'var(--status-danger)' : certo ? 'var(--status-available-bg)' : 'var(--surface-alt)',
                        color: alarme ? 'var(--surface)' : certo ? 'var(--status-available)' : 'var(--text-primary)',
                      }}
                      className={cn(
                        'num h-9 w-full min-w-11 rounded-sm px-1 font-semibold transition-opacity hover:opacity-80',
                        'focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring'
                      )}
                    >
                      {c.noAr === c.total ? c.total : `${c.noAr}/${c.total}`}
                    </button>
                  </td>
                )
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}
