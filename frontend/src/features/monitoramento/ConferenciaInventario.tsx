import { useState } from 'react'
import { useQuery } from '@tanstack/react-query'
import type { ColumnDef } from '@tanstack/react-table'
import { Link } from 'react-router-dom'
import {
  getConferencia,
  type CadastroRepetido,
  type EquipamentoMonitorado,
  type ItemConferido,
  type ItemForaDoZabbix,
} from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { DataTable } from '@/components/ui/DataTable'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { estadoDoZabbix } from '@/features/coletor/estadoColetor'
import { upper } from '@/lib/format'
import { QuadroFiltro } from './QuadroFiltro'
import { CHAVE_CONFERENCIA, rotuloSituacao, textoMotivo } from './monitoramento'

const nomeItem = (i: ItemConferido) => [i.tipo, i.brand, i.model].filter(Boolean).join(' ')

function LinkItem({ item }: { item: ItemConferido }) {
  return (
    <Link to={`/items/${item.id}`} className="font-medium text-brand-text hover:underline">
      {nomeItem(item)} (nº {item.id})
    </Link>
  )
}

const SEM_CADASTRO: ColumnDef<EquipamentoMonitorado, unknown>[] = [
  {
    accessorKey: 'nome',
    header: 'Nome no Zabbix',
    cell: ({ row }) => <span className="font-medium">{row.original.nome}</span>,
  },
  { accessorKey: 'tipo', header: 'Tipo' },
  { id: 'local', header: 'Local', accessorFn: (e) => e.local ?? '—' },
  { id: 'ip', header: 'IP', accessorFn: (e) => e.ip ?? '—' },
  {
    id: 'situacao',
    header: 'Agora',
    accessorFn: (e) => rotuloSituacao(e).texto,
    cell: ({ row }) => {
      const { texto, tom } = rotuloSituacao(row.original)
      return <StatusPill status={texto} tone={tom} />
    },
  },
  {
    id: 'cadastrar',
    header: () => <span className="sr-only">Cadastrar</span>,
    enableSorting: false,
    cell: ({ row }) => (
      <Button asChild variant="outline" size="sm">
        <Link to="/register" state={estadoDoZabbix(row.original)} aria-label={`Cadastrar ${row.original.nome}`}>
          Cadastrar
        </Link>
      </Button>
    ),
  },
]

const FORA_DO_ZABBIX: ColumnDef<ItemForaDoZabbix, unknown>[] = [
  {
    id: 'equipamento',
    header: 'Equipamento',
    accessorFn: (i) => `${nomeItem(i)} ${i.id}`,
    cell: ({ row }) => <LinkItem item={row.original} />,
  },
  { id: 'nome', header: 'Host ou IP', accessorFn: (i) => i.host?.trim() || i.ip?.trim() || '—' },
  { id: 'colaborador', header: 'Com quem está', accessorFn: (i) => upper(i.colaborador ?? '') || '—' },
  { id: 'revenda', header: 'Unidade', accessorFn: (i) => upper(i.revenda ?? '') || '—' },
  {
    accessorKey: 'status',
    header: 'Situação',
    cell: ({ row }) => <StatusPill status={row.original.status} />,
  },
  { id: 'motivo', header: 'O que falta', accessorFn: textoMotivo },
]

const REPETIDOS: ColumnDef<CadastroRepetido, unknown>[] = [
  {
    id: 'nome',
    header: 'Nome no Zabbix',
    accessorFn: (r) => r.equipamento.nome,
    cell: ({ row }) => <span className="font-medium">{row.original.equipamento.nome}</span>,
  },
  { id: 'local', header: 'Local', accessorFn: (r) => r.equipamento.local ?? '—' },
  {
    id: 'itens',
    header: 'Cadastros',
    accessorFn: (r) => r.itens.map((i) => `${nomeItem(i)} ${i.id}`).join(' '),
    cell: ({ row }) => (
      <span className="flex flex-col gap-1">
        {row.original.itens.map((i) => (
          <LinkItem key={i.id} item={i} />
        ))}
      </span>
    ),
  },
]

type Vista = 'sem_cadastro' | 'fora_do_zabbix' | 'repetidos'

/** O que está na rede e não no cadastro, e o contrário. */
export function ConferenciaInventario() {
  const [vista, setVista] = useState<Vista>('sem_cadastro')
  const { data, isLoading, isError, error, refetch } = useQuery({
    queryKey: CHAVE_CONFERENCIA,
    queryFn: getConferencia,
    retry: false,
  })
  if (isLoading) return <LoadingState label="Comparando o cadastro com o Zabbix..." />
  if (isError || !data) {
    return <ErrorState error={error} title="Não foi possível conferir o inventário" onRetry={() => refetch()} />
  }

  const quadros: { id: Vista; texto: string }[] = [
    { id: 'sem_cadastro', texto: 'Na rede e sem cadastro' },
    { id: 'fora_do_zabbix', texto: 'Cadastrado e fora do Zabbix' },
    { id: 'repetidos', texto: 'Cadastro repetido' },
  ]
  return (
    <div className="space-y-4">
      <ul aria-label="Diferenças" className="grid gap-3 sm:grid-cols-3">
        {quadros.map(({ id, texto }) => (
          <li key={id}>
            <QuadroFiltro texto={texto} total={data[id].length} ativo={vista === id} onClick={() => setVista(id)} />
          </li>
        ))}
      </ul>
      <p className="text-body-sm text-muted-foreground">
        {data.conferidos === 1 ? '1 equipamento confere' : `${data.conferidos} equipamentos conferem`} nos dois lados.
        Computadores são comparados pelo Host; impressoras e access points, pelo IP.
      </p>
      {vista === 'sem_cadastro' ? (
        <DataTable
          key={vista}
          data={data.sem_cadastro}
          columns={SEM_CADASTRO}
          searchPlaceholder="Buscar por nome, local ou IP..."
          clientPageSize={25}
        />
      ) : vista === 'fora_do_zabbix' ? (
        <DataTable
          key={vista}
          data={data.fora_do_zabbix}
          columns={FORA_DO_ZABBIX}
          searchPlaceholder="Buscar por equipamento, host, pessoa ou unidade..."
          clientPageSize={25}
        />
      ) : (
        <DataTable
          key={vista}
          data={data.repetidos}
          columns={REPETIDOS}
          searchPlaceholder="Buscar por nome..."
          clientPageSize={25}
        />
      )}
    </div>
  )
}
