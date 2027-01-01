import { Link } from 'react-router-dom'
import type { ChamadoResumo } from '@/api/chamados'
import { StatusPill } from '@/components/ui/StatusPill'
import { haQuanto } from '@/features/monitoramento/monitoramento'
import { upper } from '@/lib/format'
import { formatDateTime } from '@/lib/utils'
import { textoPrazo } from './prazo'
import { CATEGORIAS, PRIORIDADES, STATUS, estaAberto } from './rotulos'

/** Um chamado por linha. A prioridade só aparece quando foge do normal. */
export function ListaChamados({ chamados }: { chamados: ChamadoResumo[] }) {
  return (
    <ul aria-label="Chamados" className="divide-y divide-border">
      {chamados.map((c) => {
        const prioridade = PRIORIDADES[c.prioridade]
        const prazo = estaAberto(c.status) ? textoPrazo(c) : null
        const quem = [c.colaborador_nome && upper(c.colaborador_nome), upper(c.unidade_nome), c.item_descricao]
        return (
          <li key={c.id} className="relative flex flex-wrap items-start justify-between gap-x-6 gap-y-2 px-5 py-3.5 hover:bg-surface-alt">
            <div className="min-w-0 flex-1 basis-72">
              <Link
                to={`/chamados/${c.id}`}
                className="rounded-sm font-semibold text-foreground after:absolute after:inset-0 hover:text-brand-text focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
              >
                <span className="num font-normal text-muted-foreground">#{c.id}</span> {c.titulo}
              </Link>
              <p className="mt-0.5 text-body-sm text-muted-foreground">
                {[CATEGORIAS[c.categoria], ...quem].filter(Boolean).join(', ')}
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 sm:justify-end">
              {prioridade.tom !== 'neutral' && <StatusPill status={prioridade.rotulo} tone={prioridade.tom} />}
              <StatusPill status={STATUS[c.status].rotulo} tone={STATUS[c.status].tom} />
              {prazo && (prazo.tom === 'neutral' ? <span className="num text-body-sm">{prazo.texto}</span> : <StatusPill status={prazo.texto} tone={prazo.tom} />)}
              <span className="text-body-sm text-muted-foreground">
                {c.responsavel ? `com ${c.responsavel}` : c.encerrado_em ? '' : 'sem responsável'}
              </span>
              <time dateTime={c.aberto_em} title={formatDateTime(c.aberto_em)} className="num text-body-sm sm:min-w-20 sm:text-right text-muted-foreground">
                {haQuanto(c.aberto_em)}
              </time>
            </div>
          </li>
        )
      })}
    </ul>
  )
}
