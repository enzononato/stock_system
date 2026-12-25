import { Link } from 'react-router-dom'
import type { Site } from '@/api/sites'
import { FaixaHistorico } from '@/components/ui/FaixaHistorico'
import { StatusPill } from '@/components/ui/StatusPill'
import { SITUACOES_SITE, formatarPct, ordenarSites } from './sites'

const VISIVEIS = 5

/** Sites no painel: só os primeiros, os que precisam de atenção antes. */
export function SitesResumo({ sites }: { sites: Site[] }) {
  if (sites.length === 0) {
    return (
      <p className="py-2 text-body-sm text-muted-foreground">
        Nenhum site acompanhado ainda.{' '}
        <Link to="/sites" className="font-medium text-brand-text hover:underline">
          Escolher os sites
        </Link>
      </p>
    )
  }
  return (
    <ul className="divide-y divide-border">
      {ordenarSites(sites).slice(0, VISIVEIS).map((s) => (
        <li key={s.id} className="grid grid-cols-[minmax(0,1fr)_minmax(0,1fr)_auto] items-center gap-3 py-2">
          <span className="truncate text-sm font-semibold">{s.nome}</span>
          <FaixaHistorico serie={s.serie} nome={s.nome} className="h-6" />
          <span className="flex items-center gap-2">
            <span className="num hidden text-body-sm text-muted-foreground sm:inline">{formatarPct(s.disponibilidade_pct)}</span>
            <StatusPill status={SITUACOES_SITE[s.situacao].texto} tone={SITUACOES_SITE[s.situacao].tom} />
          </span>
        </li>
      ))}
    </ul>
  )
}
