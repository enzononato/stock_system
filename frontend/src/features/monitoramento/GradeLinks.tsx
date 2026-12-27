import { useQuery } from '@tanstack/react-query'
import { listarLinks } from '@/api/zabbix'
import { StatusPill } from '@/components/ui/StatusPill'
import { limiteDe, useLimites } from '@/features/alertas/alertas'
import { formatarPct } from '@/features/sites/sites'
import { getErrorMessage } from '@/lib/api-error'
import { cn } from '@/lib/utils'
import { GraficoSeries, Legenda } from './GraficoSeries'
import { RESPOSTA } from './graficos'
import { doDia, limiteAparece, nomeDoLink, ordenarLinks, resumoLink, type DadosLink } from './links'
import { formatarResposta, rotuloSituacao } from './monitoramento'

/** Links de internet nas últimas 24 horas. */
export function LinksDoDia() {
  const { data, isLoading, error } = useQuery({
    queryKey: ['zabbix', 'links'],
    queryFn: listarLinks,
    refetchInterval: 5 * 60_000,
    retry: false,
  })
  if (!data) return <p className="py-4 text-body-sm text-muted-foreground">{isLoading ? 'Lendo as últimas 24 horas...' : getErrorMessage(error)}</p>
  return <GradeLinks links={data.map(doDia)} />
}

function minutosPorExtenso(minutos: number): string {
  return minutos < 60 ? `${minutos} min` : `${(minutos / 60).toLocaleString('pt-BR', { maximumFractionDigits: 1 })} h`
}

interface GradeLinksProps {
  links: DadosLink[]
  /** Duas colunas e gráficos mais altos, para a tela de gráficos. */
  grande?: boolean
}

/** Um quadro por link: como está agora, a resposta ao longo do tempo e quanto ficou sem responder. */
export function GradeLinks({ links, grande }: GradeLinksProps) {
  const { data: limites } = useLimites()
  if (links.length === 0) return <p className="py-4 text-body-sm text-muted-foreground">Nenhum link monitorado.</p>
  const comLimite = ordenarLinks(links).map((link) => {
    const limite = limiteDe(limites, 'link_lento', link.equipamento.id)
    return { link, limite: limiteAparece(limite, link.resposta) ? limite : null }
  })
  return (
    <div className="space-y-4">
      <Legenda series={RESPOSTA} comFalha comLimite={comLimite.some((l) => l.limite !== null)} />
      <ul className={cn('grid gap-x-8 gap-y-6 md:grid-cols-2', !grande && 'xl:grid-cols-3')}>
        {comLimite.map(({ link, limite }) => (
          <li key={link.equipamento.id} className="min-w-0">
            <QuadroLink link={link} limite={limite} altura={grande ? 'h-52' : 'h-32'} />
          </li>
        ))}
      </ul>
    </div>
  )
}

function QuadroLink({ link, limite, altura }: { link: DadosLink; limite: number | null; altura: string }) {
  const { equipamento: e, momentos, passoMinutos, resposta, falha, noArPct } = link
  const { lugar, detalhe } = nomeDoLink(e.nome)
  const { texto, tom } = rotuloSituacao(e)
  const { media, minutosFora } = resumoLink(link)
  return (
    <>
      <div className="mb-2 flex items-start justify-between gap-3">
        <div className="min-w-0" title={e.nome}>
          <h3 className="flex flex-wrap items-center gap-x-2 gap-y-1">
            <span className="text-sm font-semibold">{lugar}</span>
            <StatusPill status={texto} tone={tom} />
          </h3>
          {detalhe && <p className="truncate text-body-sm text-muted-foreground">{detalhe}</p>}
        </div>
        <p className="num shrink-0 text-heading-sm font-semibold" title="Tempo de resposta agora">
          {formatarResposta(e.latencia_ms)}
        </p>
      </div>
      {resposta.length === 0 ? (
        <p className={cn('grid place-items-center text-body-sm text-muted-foreground', altura)}>Sem leitura ainda.</p>
      ) : (
        <GraficoSeries
          nome={e.nome}
          momentos={momentos}
          passoMinutos={passoMinutos}
          medidas={{ resposta_ms: resposta, sem_resposta_pct: falha }}
          series={RESPOSTA}
          sincronia="links"
          altura={altura}
          limites={limite === null ? [] : [limite]}
          preenchido
        />
      )}
      <p className="num mt-1.5 flex flex-wrap gap-x-4 text-body-sm text-muted-foreground">
        <span>
          <strong className="font-semibold text-foreground">{formatarPct(noArPct)}</strong> no ar
        </span>
        <span>
          <strong className="font-semibold text-foreground">{formatarResposta(media)}</strong> em média
        </span>
        {minutosFora > 0 && (
          <span>
            <strong className="font-semibold text-foreground">{minutosPorExtenso(minutosFora)}</strong> sem resposta
          </span>
        )}
      </p>
    </>
  )
}
