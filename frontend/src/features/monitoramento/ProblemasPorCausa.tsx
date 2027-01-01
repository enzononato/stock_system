import { useState } from 'react'
import { ChevronRight } from 'lucide-react'
import type { Problema } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { StatusPill } from '@/components/ui/StatusPill'
import { cn, formatDateTime } from '@/lib/utils'
import { haQuanto } from './monitoramento'
import { agruparPorCausa, lerProblema, type GrupoDeCausa } from './problemas'

const LINHAS = 20

interface ProblemasPorCausaProps {
  problemas: Problema[]
  /** Quantas causas mostrar (resumo); sem ele, todas, com a rotina separada no fim. */
  limite?: number
}

/** 40 avisos iguais viram uma linha: a causa, quantas máquinas e, ao abrir, quais. */
export function ProblemasPorCausa({ problemas, limite }: ProblemasPorCausaProps) {
  const grupos = agruparPorCausa(problemas)
  const acao = grupos.filter((g) => !g.rotina)
  const rotina = grupos.filter((g) => g.rotina)
  return (
    <div className="space-y-6">
      {acao.length === 0 ? (
        <p className="py-4 text-sm text-muted-foreground">Nenhum problema pedindo ação.</p>
      ) : (
        <Grupos grupos={limite ? acao.slice(0, limite) : acao} rotulo="Problemas que pedem ação" />
      )}
      {!limite && rotina.length > 0 && (
        <section aria-label="Rotina" className="space-y-2">
          <h3 className="text-heading-sm font-semibold">Rotina</h3>
          <p className="text-body-sm text-muted-foreground">Acontece todo dia e normalmente não pede nada da TI.</p>
          <Grupos grupos={rotina} rotulo="Rotina" />
        </section>
      )}
    </div>
  )
}

function Grupos({ grupos, rotulo }: { grupos: GrupoDeCausa[]; rotulo: string }) {
  return (
    <ul aria-label={rotulo} className="divide-y divide-border">
      {grupos.map((g) => (
        <Grupo key={g.causa} grupo={g} />
      ))}
    </ul>
  )
}

function Grupo({ grupo }: { grupo: GrupoDeCausa }) {
  const [aberto, setAberto] = useState(false)
  const [todos, setTodos] = useState(false)
  const visiveis = todos ? grupo.problemas : grupo.problemas.slice(0, LINHAS)
  return (
    <li>
      <button
        type="button"
        aria-expanded={aberto}
        onClick={() => setAberto(!aberto)}
        className="flex w-full items-center gap-3 rounded-sm py-2.5 text-left hover:bg-surface-alt focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
      >
        <ChevronRight className={cn('size-4 shrink-0 text-muted-foreground transition-transform duration-micro', aberto && 'rotate-90')} aria-hidden="true" />
        <span className="min-w-0 flex-1 text-sm font-semibold">{grupo.causa}</span>
        <span className="num shrink-0 text-body-sm text-muted-foreground">
          {grupo.equipamentos} {grupo.equipamentos === 1 ? 'equipamento' : 'equipamentos'}
        </span>
        <StatusPill status={grupo.nivel.nome} tone={grupo.nivel.tom} className="hidden shrink-0 sm:inline-flex" />
      </button>
      {aberto && (
        <div className="relative mb-3 ml-7 overflow-x-auto">
          <table className="w-full text-sm">
            <thead className="sr-only">
              <tr>
                <th>Equipamento</th>
                <th>Problema</th>
                <th>Desde</th>
              </tr>
            </thead>
            <tbody>
              {visiveis.map((p) => (
                <tr key={p.id} className="border-t border-border">
                  <td className="whitespace-nowrap py-1.5 pr-4 font-medium">
                    {p.equipamento.nome}
                    {p.equipamento.local && <span className="block text-xs font-normal text-muted-foreground">{p.equipamento.local}</span>}
                  </td>
                  <td className="min-w-48 py-1.5 pr-4" title={p.nome}>
                    {lerProblema(p).titulo}
                    {p.outro_antivirus && <span className="block text-xs text-muted-foreground">Protegido pelo {p.outro_antivirus}: não é falha.</span>}
                  </td>
                  <td className="whitespace-nowrap py-1.5 text-right text-muted-foreground" title={formatDateTime(p.desde)}>
                    {haQuanto(p.desde)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          {grupo.problemas.length > LINHAS && (
            <Button type="button" variant="ghost" size="sm" onClick={() => setTodos(!todos)}>
              {todos ? 'Mostrar menos' : `Mostrar todos (${grupo.problemas.length})`}
            </Button>
          )}
        </div>
      )}
    </li>
  )
}
