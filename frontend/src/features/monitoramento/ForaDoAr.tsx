import { CircleCheck } from 'lucide-react'
import type { ResumoZabbix } from '@/api/zabbix'
import { foraDoAr, haQuanto, nomeTipo } from './monitoramento'

/** O que deveria estar ligado e não responde agora. Computador desligado é rotina e não entra. */
export function ForaDoAr({ dados }: { dados: ResumoZabbix }) {
  const lista = foraDoAr(dados)
  if (lista.length === 0) {
    return (
      <p className="flex items-center gap-2 py-4 text-sm">
        <CircleCheck className="size-5" style={{ color: 'var(--status-available)' }} aria-hidden="true" />
        Tudo respondendo.
      </p>
    )
  }
  return (
    <ul className="max-h-80 divide-y divide-border overflow-y-auto">
      {lista.map(({ equipamento: e, desde }) => (
        <li key={e.id} className="flex items-baseline justify-between gap-3 py-2.5 first:pt-0">
          <span className="min-w-0">
            <span className="block truncate text-sm font-semibold">{e.nome}</span>
            <span className="block text-xs text-muted-foreground">{[nomeTipo(e.tipo), e.local, e.ip].filter(Boolean).join(', ')}</span>
          </span>
          <span className="shrink-0 text-body-sm" style={{ color: 'var(--status-danger)' }}>
            {desde ? haQuanto(desde) : 'fora agora'}
          </span>
        </li>
      ))}
    </ul>
  )
}
