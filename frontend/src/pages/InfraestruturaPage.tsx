import { useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import type { ColumnDef } from '@tanstack/react-table'
import { Plus } from 'lucide-react'
import {
  createDispositivo, updateDispositivo, listInfraestrutura, listVerificacoes, verificarDispositivo,
  type Dispositivo, type TipoDispositivo, type Verificacao,
} from '@/api/infraestrutura'
import { listUnidades, type Unidade } from '@/api/unidades'
import { PageHeader } from '@/components/layout/PageHeader'
import { DataTable } from '@/components/ui/DataTable'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { Dialog, DialogContent, DialogHeader, DialogTitle, DialogDescription, DialogFooter } from '@/components/ui/dialog'
import { ErrorState, LoadingState, EmptyState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { useAuth } from '@/contexts/AuthContext'
import { getErrorMessage } from '@/lib/api-error'
import { upper } from '@/lib/format'

const nomes = { camera: 'Câmeras', gravador: 'Gravadores', catraca: 'Catracas' }
const statusNome = { nao_verificado: 'Não verificado', operacional: 'Operacional', indisponivel: 'Indisponível' }
const selectClass = 'h-9 rounded border border-input bg-surface-alt px-3 text-sm text-foreground'
const dataHora = (value: string | null) => value ? new Date(/(Z|[+-]\d{2}:\d{2})$/i.test(value) ? value : value + 'Z').toLocaleString('pt-BR', { timeZone: 'America/Sao_Paulo' }) : '—'

export default function InfraestruturaPage({ tipo }: { tipo: 'camera' | 'catraca' }) {
  const { hasRole } = useAuth()
  const podeEditar = hasRole('Gestor', 'Técnico')
  const [categoria, setCategoria] = useState<TipoDispositivo>(tipo)
  const [unidade, setUnidade] = useState('')
  const [pagina, setPagina] = useState(0)
  const [dialog, setDialog] = useState<{ modo: 'form' | 'verificar' | 'historico'; item: Dispositivo | null } | null>(null)
  const unidades = useQuery({ queryKey: ['unidades', { includeInactive: false }], queryFn: () => listUnidades() })
  const lista = useQuery({
    queryKey: ['infraestrutura', categoria, unidade, pagina],
    queryFn: () => listInfraestrutura({ tipo: categoria, unidade_id: unidade ? Number(unidade) : undefined, limit: 50, offset: pagina * 50 }),
  })
  const columns: ColumnDef<Dispositivo, unknown>[] = [
    { accessorKey: 'nome', header: 'Nome' },
    { accessorKey: 'unidade_nome', header: 'Unidade', cell: ({ row }) => upper(row.original.unidade_nome) },
    { accessorKey: 'patrimonio', header: 'Patrimônio', cell: ({ row }) => row.original.patrimonio || '—' },
    { accessorKey: 'ip', header: 'IP', cell: ({ row }) => row.original.ip || '—' },
    { accessorKey: 'local_instalacao', header: 'Local', cell: ({ row }) => row.original.local_instalacao || '—' },
    { accessorKey: 'status', header: 'Verificação manual', cell: ({ row }) => (
      <div><StatusPill status={statusNome[row.original.status]} /><div className="text-xs text-muted-foreground">{dataHora(row.original.verificado_em)}</div></div>
    ) },
    { accessorKey: 'ativo', header: 'Cadastro', cell: ({ row }) => row.original.ativo ? 'Ativo' : 'Inativo' },
    { id: 'acoes', header: 'Ações', cell: ({ row }) => (
      <div className="flex flex-wrap gap-1">
        <Button size="sm" variant="ghost" onClick={() => setDialog({ modo: 'historico', item: row.original })}>Histórico</Button>
        {podeEditar && <>
          <Button size="sm" variant="outline" onClick={() => setDialog({ modo: 'form', item: row.original })}>Editar</Button>
          <Button size="sm" onClick={() => setDialog({ modo: 'verificar', item: row.original })}>Verificar</Button>
        </>}
      </div>
    ) },
  ]
  return <div className="space-y-6">
    <PageHeader eyebrow="Infraestrutura" title={tipo === 'camera' ? 'Câmeras e gravadores' : 'Catracas'}
      description="Cadastre equipamentos e registre a verificação manual de funcionamento."
      actions={podeEditar && <Button onClick={() => setDialog({ modo: 'form', item: null })}><Plus /> Cadastrar</Button>} />
    <div className="surface-panel flex flex-wrap gap-3 p-3">
      {tipo === 'camera' && <label className="flex flex-col gap-1 text-caption">Tipo
        <select className={selectClass} value={categoria} onChange={e => { setCategoria(e.target.value as TipoDispositivo); setPagina(0) }}>
          <option value="camera">Câmeras</option><option value="gravador">Gravadores</option>
        </select>
      </label>}
      <label className="flex flex-col gap-1 text-caption">Unidade
        <select className={selectClass} value={unidade} onChange={e => { setUnidade(e.target.value); setPagina(0) }}>
          <option value="">Todas</option>
          {unidades.data?.map(u => <option key={u.id} value={u.id}>{upper(u.nome)}</option>)}
        </select>
      </label>
    </div>
    <p className="text-sm text-muted-foreground">A conectividade por si só não comprova o funcionamento. Registre o resultado da verificação manual.</p>
    {unidades.isError && <ErrorState error={unidades.error} onRetry={() => unidades.refetch()} />}
    {lista.isLoading ? <LoadingState /> : lista.isError ? <ErrorState error={lista.error} onRetry={() => lista.refetch()} />
      : !lista.data?.items.length ? <EmptyState title="Nenhum equipamento cadastrado" description="Não há registros para estes filtros." />
      : <DataTable data={lista.data.items} columns={columns} pagination={{ total: lista.data.total, pageIndex: pagina, pageSize: 50, onPageChange: setPagina }} />}
    {dialog && <Dialog open onOpenChange={open => { if (!open) setDialog(null) }}>
      <DialogContent className="max-w-lg">
        {dialog.modo === 'form' ? <Formulario item={dialog.item} tipo={categoria} unidades={unidades.data ?? []} fechar={() => setDialog(null)} />
          : dialog.modo === 'verificar' && dialog.item ? <Verificar item={dialog.item} fechar={() => setDialog(null)} />
          : dialog.item && <Historico item={dialog.item} />}
      </DialogContent>
    </Dialog>}
  </div>
}

function Formulario({ item, tipo, unidades, fechar }: {
  item: Dispositivo | null; tipo: TipoDispositivo; unidades: Unidade[]; fechar: () => void
}) {
  const client = useQueryClient()
  const [nome, setNome] = useState(item?.nome ?? '')
  const [unidade, setUnidade] = useState(String(item?.unidade_id ?? ''))
  const [patrimonio, setPatrimonio] = useState(item?.patrimonio ?? '')
  const [ip, setIp] = useState(item?.ip ?? '')
  const [local, setLocal] = useState(item?.local_instalacao ?? '')
  const [gravador, setGravador] = useState(String(item?.gravador_id ?? ''))
  const [ativo, setAtivo] = useState(item?.ativo ?? true)
  const mutation = useMutation({
    mutationFn: () => {
      const data = { tipo, nome: nome.trim(), unidade_id: Number(unidade), patrimonio: patrimonio.trim() || null,
        ip: ip.trim() || null, local_instalacao: local.trim() || null,
        gravador_id: tipo === 'camera' && gravador ? Number(gravador) : null }
      return item ? updateDispositivo(item.id, { ...data, ativo }) : createDispositivo(data)
    },
    onSuccess: () => { void client.invalidateQueries({ queryKey: ['infraestrutura'] }); fechar() },
  })
  return <form className="space-y-3" onSubmit={e => { e.preventDefault(); if (nome.trim() && unidade) mutation.mutate() }}>
    <DialogHeader><DialogTitle>{item ? 'Editar' : 'Cadastrar'} {nomes[tipo].toLowerCase()}</DialogTitle>
      <DialogDescription>Informe os dados do equipamento.</DialogDescription></DialogHeader>
    <div><Label htmlFor="nome">Nome</Label><Input id="nome" required value={nome} onChange={e => setNome(e.target.value)} /></div>
    <div><Label htmlFor="unidade">Unidade</Label>
      <select id="unidade" required className={selectClass} value={unidade} onChange={e => setUnidade(e.target.value)}>
        <option value="">Selecione</option>{unidades.map(u => <option key={u.id} value={u.id}>{upper(u.nome)}</option>)}
      </select></div>
    {([['Patrimônio', patrimonio, setPatrimonio], ['IP', ip, setIp], ['Local de instalação', local, setLocal]] as const).map(([label, value, set]) =>
      <div key={label}><Label>{label} (opcional)</Label><Input aria-label={label} value={value} onChange={e => set(e.target.value)} /></div>)}
    {tipo === 'camera' && <div><Label htmlFor="gravador">ID do gravador (opcional)</Label>
      <Input id="gravador" type="number" min="1" step="1" value={gravador} onChange={e => setGravador(e.target.value)} /></div>}
    {item && <label className="flex gap-2"><input type="checkbox" checked={ativo} onChange={e => setAtivo(e.target.checked)} /> Cadastro ativo</label>}
    {mutation.isError && <p role="alert">{getErrorMessage(mutation.error, 'Não foi possível salvar.')}</p>}
    <DialogFooter><Button type="submit" loading={mutation.isPending}>Salvar</Button></DialogFooter>
  </form>
}

function Verificar({ item, fechar }: { item: Dispositivo; fechar: () => void }) {
  const client = useQueryClient()
  const [status, setStatus] = useState<Verificacao['status']>('operacional')
  const [observacao, setObservacao] = useState('')
  const mutation = useMutation({
    mutationFn: () => verificarDispositivo(item.id, { status, observacao: observacao.trim() }),
    onSuccess: () => {
      void client.invalidateQueries({ queryKey: ['infraestrutura'] })
      void client.invalidateQueries({ queryKey: ['verificacoes', item.id] })
      fechar()
    },
  })
  return <form className="space-y-3" onSubmit={e => { e.preventDefault(); if (observacao.trim()) mutation.mutate() }}>
    <DialogHeader><DialogTitle>Verificar funcionamento</DialogTitle><DialogDescription>{item.nome}</DialogDescription></DialogHeader>
    <Label htmlFor="status">Resultado</Label>
    <select id="status" className={selectClass} value={status} onChange={e => setStatus(e.target.value as Verificacao['status'])}>
      <option value="operacional">Operacional</option><option value="indisponivel">Indisponível</option>
    </select>
    <Label htmlFor="observacao">Observação</Label>
    <textarea id="observacao" className="w-full rounded border border-input p-2" required maxLength={500} value={observacao} onChange={e => setObservacao(e.target.value)} />
    {mutation.isError && <p role="alert">{getErrorMessage(mutation.error, 'Não foi possível registrar a verificação.')}</p>}
    <DialogFooter><Button type="submit" loading={mutation.isPending} disabled={!observacao.trim()}>Registrar</Button></DialogFooter>
  </form>
}

function Historico({ item }: { item: Dispositivo }) {
  const query = useQuery({ queryKey: ['verificacoes', item.id], queryFn: () => listVerificacoes(item.id) })
  return <><DialogHeader><DialogTitle>Histórico de verificações</DialogTitle><DialogDescription>{item.nome}</DialogDescription></DialogHeader>
    {query.isLoading ? <LoadingState /> : query.isError ? <ErrorState error={query.error} onRetry={() => query.refetch()} />
      : !query.data?.length ? <EmptyState title="Sem verificações" description="Nenhuma verificação registrada." />
      : <ul className="space-y-3">{query.data.map(v => <li key={v.id} className="border-b pb-2 text-sm">
        <strong>{statusNome[v.status]}</strong> · {dataHora(v.verificado_em)} · {v.verificado_por}<p>{v.observacao}</p>
      </li>)}</ul>}
  </>
}