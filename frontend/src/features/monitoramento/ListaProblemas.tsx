import { useMemo, useState } from 'react'
import type { ColumnDef } from '@tanstack/react-table'
import type { Problema } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { Checkbox } from '@/components/ui/checkbox'
import { DataTable } from '@/components/ui/DataTable'
import { StatusPill } from '@/components/ui/StatusPill'
import { formatDateTime } from '@/lib/utils'
import { FiltroSelect } from './FiltroSelect'
import { SEM_NIVEL, contarPorNivel, haQuanto, nomeTipo } from './monitoramento'
import { ProblemasPorCausa } from './ProblemasPorCausa'
import { lerProblema } from './problemas'

const COLUNAS: ColumnDef<Problema, unknown>[] = [
  {
    id: 'nivel',
    header: 'Nível',
    accessorFn: (p) => p.severidade,
    cell: ({ row }) => (
      <span title={row.original.nivel?.descricao ?? undefined}>
        <StatusPill status={row.original.nivel?.nome ?? SEM_NIVEL} tone={row.original.nivel?.tom ?? 'neutral'} />
      </span>
    ),
  },
  {
    id: 'problema',
    header: 'Problema',
    accessorFn: (p) => `${lerProblema(p).titulo} ${p.nome}`,
    cell: ({ row }) => (
      <span className="block min-w-64 whitespace-normal" title={row.original.nome}>
        <span className="font-medium">{lerProblema(row.original).titulo}</span>
        {row.original.outro_antivirus && (
          <span className="block text-xs text-muted-foreground">
            Protegido pelo {row.original.outro_antivirus}: não é falha.
          </span>
        )}
      </span>
    ),
  },
  {
    id: 'equipamento',
    header: 'Equipamento',
    accessorFn: (p) => `${p.equipamento.nome} ${p.equipamento.tipo} ${p.equipamento.local ?? ''}`,
    cell: ({ row: { original: p } }) => (
      <>
        <span className="block font-medium">{p.equipamento.nome}</span>
        <span className="block text-xs text-muted-foreground">
          {[nomeTipo(p.equipamento.tipo), p.equipamento.local].filter(Boolean).join(', ')}
        </span>
      </>
    ),
  },
  {
    id: 'desde',
    header: 'Desde',
    accessorFn: (p) => p.desde,
    cell: ({ row }) => <span title={formatDateTime(row.original.desde)}>{haQuanto(row.original.desde)}</span>,
  },
  {
    id: 'reconhecido',
    header: 'No Zabbix',
    accessorFn: (p) => (p.reconhecido ? 'Reconhecido' : 'Aberto'),
    cell: ({ getValue }) => <span className="text-muted-foreground">{String(getValue())}</span>,
  },
]

export function ListaProblemas({ problemas }: { problemas: Problema[] }) {
  const [nivel, setNivel] = useState('')
  const [local, setLocal] = useState('')
  const [soSeguranca, setSoSeguranca] = useState(false)
  const [emLista, setEmLista] = useState(false)

  const niveis = useMemo(() => contarPorNivel(problemas), [problemas])
  const visiveis = useMemo(
    () =>
      problemas.filter(
        (p) =>
          (!nivel || (p.nivel?.nome ?? SEM_NIVEL) === nivel) &&
          (!local || p.equipamento.local === local) &&
          (!soSeguranca || p.seguranca)
      ),
    [problemas, nivel, local, soSeguranca]
  )

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-end gap-4">
        <FiltroSelect
          id="problemas-nivel"
          rotulo="Nível"
          valor={nivel}
          onChange={setNivel}
          opcoes={niveis.map((n) => ({ valor: n.nome, texto: `${n.nome} (${n.total})` }))}
        />
        <FiltroSelect
          id="problemas-local"
          rotulo="Local"
          valor={local}
          onChange={setLocal}
          opcoes={locaisDe(problemas.map((p) => p.equipamento.local))}
        />
        <div className="flex h-9 items-center gap-2">
          <Checkbox id="problemas-seguranca" checked={soSeguranca} onCheckedChange={setSoSeguranca} />
          <label htmlFor="problemas-seguranca" className="text-sm">
            Só segurança ({problemas.filter((p) => p.seguranca).length})
          </label>
        </div>
        <div role="group" aria-label="Como mostrar" className="flex sm:ml-auto">
          {[
            { lista: false, texto: 'Por causa' },
            { lista: true, texto: 'Um por linha' },
          ].map(({ lista, texto }) => (
            <Button
              key={texto}
              type="button"
              size="sm"
              variant={emLista === lista ? 'secondary' : 'ghost'}
              aria-pressed={emLista === lista}
              onClick={() => setEmLista(lista)}
            >
              {texto}
            </Button>
          ))}
        </div>
      </div>
      {emLista ? (
        <DataTable
          data={visiveis}
          columns={COLUNAS}
          searchPlaceholder="Buscar por problema ou equipamento..."
          clientPageSize={25}
        />
      ) : (
        <div className="surface-panel p-5">
          <ProblemasPorCausa problemas={visiveis} />
        </div>
      )}
    </div>
  )
}

export function locaisDe(locais: (string | null)[]): { valor: string; texto: string }[] {
  return [...new Set(locais.filter((l): l is string => !!l))]
    .sort((a, b) => a.localeCompare(b, 'pt-BR'))
    .map((l) => ({ valor: l, texto: l }))
}
