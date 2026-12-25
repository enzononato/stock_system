import { useMemo } from 'react'
import type { ColumnDef } from '@tanstack/react-table'
import type { EquipamentoMonitorado } from '@/api/zabbix'
import { DataTable } from '@/components/ui/DataTable'
import { StatusPill } from '@/components/ui/StatusPill'
import { FiltroSelect } from './FiltroSelect'
import { locaisDe } from './ListaProblemas'
import { formatarResposta, nomeTipo, resumirTipos, rotuloSituacao } from './monitoramento'

/** Valor do filtro para o que o Zabbix não ligou a nenhuma unidade. */
export const SEM_LOCAL = 'SEM UNIDADE'

const COLUNAS: ColumnDef<EquipamentoMonitorado, unknown>[] = [
  {
    id: 'situacao',
    header: 'Situação',
    accessorFn: (e) => rotuloSituacao(e).texto,
    cell: ({ row }) => {
      const { texto, tom } = rotuloSituacao(row.original)
      return <StatusPill status={texto} tone={tom} />
    },
  },
  {
    accessorKey: 'nome',
    header: 'Equipamento',
    cell: ({ row }) => <span className="font-medium">{row.original.nome}</span>,
  },
  {
    id: 'ip',
    header: 'IP',
    accessorFn: (e) => e.ip ?? '',
    cell: ({ row }) => <span className="font-mono">{row.original.ip ?? '—'}</span>,
  },
  { id: 'tipo', header: 'Tipo', accessorFn: (e) => nomeTipo(e.tipo) },
  { id: 'local', header: 'Local', accessorFn: (e) => e.local ?? '', cell: ({ row }) => row.original.local ?? '—' },
  {
    id: 'latencia',
    header: 'Resposta',
    accessorFn: (e) => e.latencia_ms ?? -1,
    enableGlobalFilter: false,
    cell: ({ row }) => <span className="font-mono">{formatarResposta(row.original.latencia_ms)}</span>,
  },
  {
    accessorKey: 'problemas',
    header: 'Problemas',
    enableGlobalFilter: false,
    cell: ({ row }) => <span className="font-mono">{row.original.problemas || '—'}</span>,
  },
]

interface ListaEquipamentosProps {
  equipamentos: EquipamentoMonitorado[]
  tipo: string
  local: string
  onFiltrar: (tipo: string, local: string) => void
}

/** Todos os equipamentos que o Zabbix acompanha, com IP e situação. */
export function ListaEquipamentos({ equipamentos, tipo, local, onFiltrar }: ListaEquipamentosProps) {
  const visiveis = useMemo(
    () => equipamentos.filter((e) => (!tipo || e.tipo === tipo) && (!local || (e.local ?? SEM_LOCAL) === local)),
    [equipamentos, tipo, local]
  )
  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-end gap-4">
        <FiltroSelect
          id="equipamentos-tipo"
          rotulo="Tipo"
          valor={tipo}
          onChange={(novo) => onFiltrar(novo, local)}
          opcoes={resumirTipos(equipamentos).map((t) => ({ valor: t.tipo, texto: `${nomeTipo(t.tipo)} (${t.total})` }))}
        />
        <FiltroSelect
          id="equipamentos-local"
          rotulo="Local"
          valor={local}
          onChange={(novo) => onFiltrar(tipo, novo)}
          opcoes={locaisDe(equipamentos.map((e) => e.local ?? SEM_LOCAL))}
        />
      </div>
      <DataTable
        data={visiveis}
        columns={COLUNAS}
        searchPlaceholder="Buscar por nome ou IP..."
        clientPageSize={25}
      />
    </div>
  )
}
