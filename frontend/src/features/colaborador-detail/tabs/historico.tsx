import { useState } from 'react'
import { useQuery } from '@tanstack/react-query'
import { Link } from 'react-router-dom'
import {
  BriefcaseBusiness,
  FileSignature,
  KeyRound,
  LifeBuoy,
  Monitor,
  Smartphone,
  UserCog,
  type LucideIcon,
} from 'lucide-react'
import { getHistoricoColaborador, type Colaborador, type EventoColaborador, type OrigemHistorico } from '@/api/colaboradores'
import { formatDia } from '@/lib/format'
import { cn, formatDateTime } from '@/lib/utils'
import type { ColaboradorDetailTab } from '../types'

/** De onde vem cada registro e que tela ele abre. A ordem é a dos filtros. */
const ORIGENS: Record<OrigemHistorico, { rotulo: string; icone: LucideIcon; tela?: string }> = {
  chamado: { rotulo: 'Chamados', icone: LifeBuoy, tela: '/chamados' },
  equipamento: { rotulo: 'Equipamentos', icone: Monitor, tela: '/items' },
  termo: { rotulo: 'Termos', icone: FileSignature, tela: '/items' },
  acesso: { rotulo: 'Acessos', icone: KeyRound },
  evento: { rotulo: 'Admissão e saída', icone: UserCog, tela: '/acessos/eventos' },
  linha: { rotulo: 'Linhas', icone: Smartphone },
  rh: { rotulo: 'RH', icone: BriefcaseBusiness },
}
const POR_VEZ = 30

/** Só a data nos registros do RH, que não têm hora. */
function quando(e: EventoColaborador): string {
  return e.origem === 'rh' ? formatDia(e.ocorrido_em) : formatDateTime(e.ocorrido_em)
}

function HistoricoTab({ colaborador }: { colaborador: Colaborador }) {
  const [origem, setOrigem] = useState<OrigemHistorico | null>(null)
  const [mostrando, setMostrando] = useState(POR_VEZ)
  const { data, isLoading, isError } = useQuery({
    queryKey: ['colaborador-historico', colaborador.id],
    queryFn: () => getHistoricoColaborador(colaborador.id),
  })

  if (isLoading) return <p className="text-sm text-muted-foreground">Carregando histórico...</p>
  if (isError || !data) return <p className="text-sm text-muted-foreground">Não foi possível carregar o histórico.</p>

  const presentes = (Object.keys(ORIGENS) as OrigemHistorico[]).filter((o) => data.eventos.some((e) => e.origem === o))
  const eventos = origem ? data.eventos.filter((e) => e.origem === origem) : data.eventos
  const filtrar = (o: OrigemHistorico | null) => {
    setOrigem(o)
    setMostrando(POR_VEZ)
  }

  return (
    <div className="space-y-4">
      {data.fontes_com_erro.length > 0 && (
        <p role="alert" className="rounded border border-border bg-surface-alt px-3 py-2 text-sm">
          Parte do histórico não pôde ser carregada. Tente novamente mais tarde.
        </p>
      )}
      {data.eventos.length === 0 ? (
        <p className="text-sm text-muted-foreground">Nada registrado para esta pessoa ainda.</p>
      ) : (
        <>
          {presentes.length > 1 && (
            <div role="group" aria-label="Mostrar" className="flex flex-wrap gap-2">
              {[null, ...presentes].map((o) => (
                <button
                  key={o ?? 'tudo'}
                  type="button"
                  aria-pressed={origem === o}
                  onClick={() => filtrar(o)}
                  className={cn(
                    'rounded-full border px-3 py-1 text-body-sm focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
                    origem === o ? 'border-brand-text bg-brand-soft font-semibold' : 'border-border hover:bg-surface-alt'
                  )}
                >
                  {o ? ORIGENS[o].rotulo : 'Tudo'}
                </button>
              ))}
            </div>
          )}
          <ol aria-label="Histórico" className="divide-y divide-border rounded-lg border border-border">
            {eventos.slice(0, mostrando).map((e, i) => {
              const { icone: Icone, tela } = ORIGENS[e.origem]
              return (
                <li key={`${e.origem}-${e.tipo}-${e.referencia_id ?? 'x'}-${i}`} className="flex items-start gap-3 px-4 py-3">
                  <Icone aria-hidden="true" className="mt-0.5 size-4 shrink-0 text-muted-foreground" />
                  <div className="min-w-0 flex-1">
                    {tela && e.referencia_id !== null ? (
                      <Link
                        to={`${tela}/${e.referencia_id}`}
                        className="rounded-sm text-sm font-semibold text-brand-text hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                      >
                        {e.titulo}
                      </Link>
                    ) : (
                      <p className="text-sm font-semibold">{e.titulo}</p>
                    )}
                    {e.descricao && <p className="mt-0.5 break-words text-body-sm text-muted-foreground">{e.descricao}</p>}
                    {e.usuario && <p className="mt-0.5 text-xs text-muted-foreground">por {e.usuario}</p>}
                  </div>
                  <time dateTime={e.ocorrido_em} className="num shrink-0 text-xs text-muted-foreground">
                    {quando(e)}
                  </time>
                </li>
              )
            })}
          </ol>
          {eventos.length > mostrando && (
            <button
              type="button"
              onClick={() => setMostrando(mostrando + POR_VEZ)}
              className="rounded-sm text-sm font-semibold text-brand-text hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
            >
              Mostrar mais ({eventos.length - mostrando})
            </button>
          )}
        </>
      )}
    </div>
  )
}

const tab: ColaboradorDetailTab = {
  id: 'historico',
  label: 'Histórico',
  order: 15,
  roles: ['Gestor', 'Técnico'],
  Component: HistoricoTab,
}
export default tab
