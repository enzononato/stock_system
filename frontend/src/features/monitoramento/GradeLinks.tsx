import { limiteDe, useLimites } from '@/features/alertas/alertas'
import { formatarPct } from '@/features/sites/sites'
import { StatusPill } from '@/components/ui/StatusPill'
import { GraficoSeries, Legenda } from './GraficoSeries'
import { BotaoHistoricoLink } from './BotaoHistoricoLink'
import { RESPOSTA } from './graficos'
import { limiteAparece, nomeDoLink, ordenarLinks, resumoLink, type DadosLink } from './links'
import { formatarResposta, rotuloSituacao } from './monitoramento'

function minutosPorExtenso(minutos: number): string {
  return minutos < 60 ? `${minutos} min` : `${(minutos / 60).toLocaleString('pt-BR', { maximumFractionDigits: 1 })} h`
}

/** Um gráfico por link: como está agora, a latência ao longo do tempo e quanto ficou sem responder. */
export function GradeLinks({ links }: { links: DadosLink[] }) {
  const { data: limites } = useLimites()
  if (links.length === 0) return <p className="py-4 text-body-sm text-muted-foreground">Nenhum link monitorado.</p>
  const comLimite = ordenarLinks(links, (l) => l.noArPct).map((link) => {
    const limite = limiteDe(limites, 'link_lento', link.equipamento.id)
    return { link, limite: limiteAparece(limite, link.resposta) ? limite : null }
  })
  return (
    <div className="space-y-4">
      <Legenda series={RESPOSTA} comFalha comLimite={comLimite.some((l) => l.limite !== null)} />
      <ul className="grid gap-x-8 gap-y-6 md:grid-cols-2">
        {comLimite.map(({ link, limite }) => (
          <li key={link.equipamento.id} className="min-w-0">
            <QuadroLink link={link} limite={limite} />
          </li>
        ))}
      </ul>
    </div>
  )
}

function QuadroLink({ link, limite }: { link: DadosLink; limite: number | null }) {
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
        <p className="num shrink-0 text-heading-sm font-semibold" title="Latência agora">
          {formatarResposta(e.latencia_ms)}
        </p>
      </div>
      <GraficoSeries
        nome={e.nome}
        momentos={momentos}
        passoMinutos={passoMinutos}
        medidas={{ resposta_ms: resposta, sem_resposta_pct: falha }}
        series={RESPOSTA}
        sincronia="links"
        altura="h-52"
        limites={limite === null ? [] : [limite]}
        preenchido
      />
      <div className="mt-1.5 flex flex-wrap items-center justify-between gap-x-4 gap-y-2">
        <p className="num flex flex-wrap gap-x-4 text-body-sm text-muted-foreground">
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
        <BotaoHistoricoLink equipamento={e} />
      </div>
    </>
  )
}
