import { useQuery } from '@tanstack/react-query'
import { Cable, Globe } from 'lucide-react'
import { listarQuedasSites } from '@/api/sites'
import { listarQuedasLinks } from '@/api/zabbix'
import { CHAVE_SITES } from '@/features/sites/sites'
import { getErrorMessage } from '@/lib/api-error'
import { formatarDuracao } from '@/lib/format'
import { CHAVE_LINKS, nomeDoLink } from './links'
import { agruparQuedas, quandoCaiu, type QuedasDeUm } from './quedas'

/** Sites e links que caíram nos últimos dias, uma linha para cada. */
export function QuedasRecentes({ dias }: { dias: number }) {
  const comum = { refetchInterval: 60_000, retry: false } as const
  const sites = useQuery({ queryKey: [...CHAVE_SITES, 'quedas', dias], queryFn: () => listarQuedasSites(dias), ...comum })
  const links = useQuery({ queryKey: [...CHAVE_LINKS, 'quedas', dias], queryFn: () => listarQuedasLinks(dias), ...comum })
  const lendo = sites.isLoading || links.isLoading
  const grupos = agruparQuedas({ site: sites.data ?? [], link: links.data ?? [] })
  const falhas = [
    sites.isError && `Sem as quedas dos sites. ${getErrorMessage(sites.error)}`,
    links.isError && `Sem as quedas dos links. ${getErrorMessage(links.error)}`,
  ].filter(Boolean)
  return (
    <div className="space-y-3">
      {grupos.length > 0 && (
        <ul className="divide-y divide-border">
          {grupos.map((g) => (
            <Linha key={g.chave} grupo={g} />
          ))}
        </ul>
      )}
      {lendo ? (
        <p className="text-body-sm text-muted-foreground">Procurando as quedas...</p>
      ) : (
        grupos.length === 0 && falhas.length === 0 && <p className="text-body-sm text-muted-foreground">Nenhuma queda registrada.</p>
      )}
      {falhas.map((texto) => (
        <p key={String(texto)} className="text-body-sm text-muted-foreground">{texto}</p>
      ))}
    </div>
  )
}

function Linha({ grupo: { tipo, nome, total, minutos, ultima } }: { grupo: QuedasDeUm }) {
  const { lugar, detalhe } = tipo === 'link' ? nomeDoLink(nome) : { lugar: nome, detalhe: null }
  const Icone = tipo === 'link' ? Cable : Globe
  return (
    <li className="flex gap-2.5 py-2.5 first:pt-0 last:pb-0">
      <Icone className="mt-0.5 size-4 shrink-0 text-muted-foreground" aria-hidden="true" />
      <div className="min-w-0 flex-1 text-body-sm">
        <p className="flex items-baseline justify-between gap-3">
          <span className="min-w-0 break-words font-semibold" title={nome}>
            {lugar}
            {detalhe && <span className="num font-normal text-muted-foreground"> {detalhe}</span>}
          </span>
          <span className="num shrink-0 font-semibold">{total === 1 ? '1 queda' : `${total} quedas`}</span>
        </p>
        {ultima.fim ? (
          <p className="num text-muted-foreground">
            {total === 1 ? 'Caiu' : 'Última'} {quandoCaiu(ultima.inicio)}, por {formatarDuracao(ultima.minutos / 60)}
          </p>
        ) : (
          <p className="num font-medium" style={{ color: 'var(--status-danger)' }}>
            Fora do ar há {formatarDuracao(ultima.minutos / 60)}
          </p>
        )}
        {ultima.motivo && <p className="text-muted-foreground">{ultima.motivo}</p>}
        {total > 1 && <p className="num text-muted-foreground">{formatarDuracao(minutos / 60)} fora do ar, somando todas</p>}
      </div>
    </li>
  )
}
