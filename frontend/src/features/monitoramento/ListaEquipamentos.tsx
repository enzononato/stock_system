import { useMemo, useState } from 'react'
import type { ColumnDef } from '@tanstack/react-table'
import type { EquipamentoMonitorado } from '@/api/zabbix'
import { DataTable } from '@/components/ui/DataTable'
import { StatusPill } from '@/components/ui/StatusPill'
import { FiltroSelect } from './FiltroSelect'
import { locaisDe } from './ListaProblemas'
import { formatarResposta, resumirTipos, rotuloSituacao } from './monitoramento'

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
  { accessorKey: 'tipo', header: 'Tipo' },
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
  onTipoChange: (tipo: string) => void
}

/** Todos os equipamentos que o Zabbix acompanha, com IP e situação. */
export function ListaEquipamentos({ equipamentos, tipo, onTipoChange }: ListaEquipamentosProps) {
  const [local, setLocal] = useState('')
  const visiveis = useMemo(
    () => equipamentos.filter((e) => (!tipo || e.tipo === tipo) && (!local || e.local === local)),
    [equipamentos, tipo, local]
  )
  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-end gap-4">
        <FiltroSelect
          id="equipamentos-tipo"
          rotulo="Tipo"
          valor={tipo}
          onChange={onTipoChange}
          opcoes={resumirTipos(equipamentos).map((t) => ({ valor: t.tipo, texto: `${t.tipo} (${t.total})` }))}
        />
        <FiltroSelect
          id="equipamentos-local"
          rotulo="Local"
          valor={local}
          onChange={setLocal}
          opcoes={locaisDe(equipamentos.map((e) => e.local))}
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
