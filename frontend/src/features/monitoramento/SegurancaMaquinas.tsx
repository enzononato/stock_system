import { useMemo, useState } from 'react'
import { useQuery } from '@tanstack/react-query'
import type { ColumnDef } from '@tanstack/react-table'
import { Link } from 'react-router-dom'
import { listarMaquinas, type Maquina, type Pendencia } from '@/api/zabbix'
import { DataTable } from '@/components/ui/DataTable'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { upper } from '@/lib/format'
import { cn } from '@/lib/utils'
import { FiltroSelect } from './FiltroSelect'
import { locaisDe } from './ListaProblemas'
import {
  CHAVE_MAQUINAS,
  PENDENCIAS,
  contarPendencias,
  simNao,
  textoAntivirus,
  textoAtualizacao,
} from './monitoramento'

const COLUNAS: ColumnDef<Maquina, unknown>[] = [
  {
    id: 'nome',
    header: 'Computador',
    accessorFn: (m) => m.equipamento.nome,
    cell: ({ row: { original: m } }) => (
      <>
        <span className="block font-medium">{m.equipamento.nome}</span>
        <span className="block text-xs text-muted-foreground">
          {[m.equipamento.local ?? m.equipamento.tipo, m.lido_em ? null : 'sem leitura recente'].filter(Boolean).join(' · ')}
        </span>
      </>
    ),
  },
  {
    id: 'cadastro',
    header: 'Com quem está',
    accessorFn: (m) => (m.item ? (m.item.colaborador ?? 'Sem colaborador') : 'Sem cadastro'),
    cell: ({ row: { original: m }, getValue }) =>
      m.item ? (
        <Link to={`/items/${m.item.id}?aba=zabbix`} className="font-medium text-brand-text hover:underline">
          {upper(String(getValue()))}
        </Link>
      ) : (
        <span className="text-muted-foreground">Sem cadastro</span>
      ),
  },
  { id: 'antivirus', header: 'Antivírus', accessorFn: textoAntivirus },
  {
    id: 'atualizacao',
    header: 'Atualização',
    accessorFn: (m) => m.dias_sem_atualizacao ?? -1,
    enableGlobalFilter: false,
    cell: ({ row }) => textoAtualizacao(row.original.dias_sem_atualizacao),
  },
  { id: 'sistema', header: 'Sistema', accessorFn: (m) => m.sistema ?? '—' },
  { id: 'bitlocker', header: 'BitLocker', accessorFn: (m) => simNao(m.bitlocker), enableGlobalFilter: false },
  {
    id: 'pendencias',
    header: 'Pendências',
    accessorFn: (m) => m.pendencias.length,
    enableGlobalFilter: false,
    cell: ({ row: { original: m } }) => <Pendencias codigos={m.pendencias} />,
  },
]

export function Pendencias({ codigos }: { codigos: Pendencia[] }) {
  if (codigos.length === 0) return <span className="text-muted-foreground">—</span>
  return (
    <span className="flex flex-wrap gap-1">
      {PENDENCIAS.filter((p) => codigos.includes(p.codigo)).map((p) => (
        <StatusPill key={p.codigo} status={p.texto} tone={p.tom} />
      ))}
    </span>
  )
}

/** Computadores com antivírus, atualizações, BitLocker e com quem estão no Patrimônio. */
export function SegurancaMaquinas() {
  const [pendencia, setPendencia] = useState<Pendencia | null>(null)
  const [local, setLocal] = useState('')
  const { data, isLoading, isError, error, refetch } = useQuery({
    queryKey: CHAVE_MAQUINAS,
    queryFn: listarMaquinas,
    // O servidor relê os computadores a cada 10 minutos.
    staleTime: 5 * 60_000,
    retry: false,
  })
  const maquinas = useMemo(() => data ?? [], [data])
  const totais = useMemo(() => contarPendencias(maquinas), [maquinas])
  const visiveis = useMemo(
    () =>
      maquinas.filter(
        (m) => (!pendencia || m.pendencias.includes(pendencia)) && (!local || m.equipamento.local === local)
      ),
    [maquinas, pendencia, local]
  )

  if (isLoading) return <LoadingState label="Lendo os computadores no Zabbix (pode levar alguns segundos)..." />
  if (isError) return <ErrorState error={error} title="Não foi possível ler os computadores" onRetry={() => refetch()} />

  return (
    <div className="space-y-4">
      <ul aria-label="Pendências" className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-6">
        {PENDENCIAS.map(({ codigo, texto }) => (
          <li key={codigo}>
            <button
              type="button"
              aria-pressed={pendencia === codigo}
              onClick={() => setPendencia(pendencia === codigo ? null : codigo)}
              className={cn(
                'flex h-full w-full flex-col gap-0.5 rounded-md border bg-surface px-4 py-3 text-left transition-colors hover:bg-surface-alt focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
                pendencia === codigo ? 'border-foreground' : 'border-border'
              )}
            >
              <span className="text-caption text-muted-foreground">{texto}</span>
              <span className="num font-mono text-heading-lg font-semibold tracking-tight text-foreground">
                {totais[codigo]}
              </span>
            </button>
          </li>
        ))}
      </ul>
      <div className="flex flex-wrap items-end gap-4">
        <FiltroSelect
          id="maquinas-local"
          rotulo="Local"
          valor={local}
          onChange={setLocal}
          opcoes={locaisDe(maquinas.map((m) => m.equipamento.local))}
        />
        <p className="pb-2 text-body-sm text-muted-foreground">
          {maquinas.filter((m) => m.lido_em).length} de {maquinas.length} computadores com leitura nas últimas 24 horas.
        </p>
      </div>
      <DataTable
        data={visiveis}
        columns={COLUNAS}
        searchPlaceholder="Buscar por computador, pessoa, antivírus ou sistema..."
        clientPageSize={25}
      />
    </div>
  )
}
