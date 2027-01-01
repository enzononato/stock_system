import { useEffect, useState } from 'react'
import { useNavigate, useSearchParams } from 'react-router-dom'
import { keepPreviousData, useQuery } from '@tanstack/react-query'
import { Plus, Timer } from 'lucide-react'
import {
  getResumoChamados,
  listarChamados,
  type CategoriaChamado,
  type ResumoChamados,
  type SituacaoChamados,
} from '@/api/chamados'
import { PageHeader } from '@/components/layout/PageHeader'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { Pagination } from '@/components/ui/Pagination'
import { Quadro } from '@/components/ui/Quadro'
import { StatBlock } from '@/components/ui/StatBlock'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { ListaChamados } from '@/features/chamados/ListaChamados'
import { NovoChamadoDialog } from '@/features/chamados/NovoChamadoDialog'
import { PrazosDialog } from '@/features/chamados/PrazosDialog'
import { CATEGORIAS, CHAVE_CHAMADOS } from '@/features/chamados/rotulos'
import { FiltroSelect, selectClass } from '@/features/monitoramento/FiltroSelect'
import { useAuth } from '@/contexts/AuthContext'
import { useDebouncedValue } from '@/hooks/useDebouncedValue'
import { usePageSize } from '@/hooks/usePageSize'
import { formatarDuracao } from '@/lib/format'
import { cn } from '@/lib/utils'

/** Fila de atendimento da TI: do mais urgente ao mais antigo. */
export default function ChamadosPage() {
  const navigate = useNavigate()
  const [params, setParams] = useSearchParams()
  const { hasRole } = useAuth()
  const [prazosAbertos, setPrazosAbertos] = useState(false)
  // `?situacao=atrasados` vem do aviso do Painel.
  const [situacao, setSituacao] = useState<SituacaoChamados>(params.get('situacao') === 'atrasados' ? 'atrasados' : 'abertos')
  const [categoria, setCategoria] = useState<CategoriaChamado | ''>('')
  const [meus, setMeus] = useState(false)
  const [busca, setBusca] = useState('')
  const [pageSize, setPageSize] = usePageSize('chamados')
  const [page, setPage] = useState(1)
  const buscaAplicada = useDebouncedValue(busca.trim(), 300)
  // `?novo=1` vem do botão "Novo" do topo e da busca (Ctrl+K).
  const novo = params.get('novo') !== null

  function abrirForm(aberto: boolean) {
    const proximos = new URLSearchParams(params)
    if (aberto) proximos.set('novo', '1')
    else proximos.delete('novo')
    setParams(proximos, { replace: true })
  }

  /** Mudar um filtro volta à primeira página no mesmo evento. */
  function filtrar(mudanca: () => void) {
    mudanca()
    setPage(1)
  }

  const filtros = {
    situacao,
    meus: meus || undefined,
    categoria: categoria || undefined,
    busca: buscaAplicada || undefined,
    limit: pageSize,
    offset: (page - 1) * pageSize,
  }
  const lista = useQuery({
    queryKey: [...CHAVE_CHAMADOS, 'lista', filtros],
    queryFn: () => listarChamados(filtros),
    placeholderData: keepPreviousData,
    refetchInterval: 60_000,
  })
  const resumo = useQuery({ queryKey: [...CHAVE_CHAMADOS, 'resumo'], queryFn: getResumoChamados, refetchInterval: 60_000 })

  const total = lista.data?.total ?? 0
  const ultima = Math.max(1, Math.ceil(total / pageSize))
  useEffect(() => {
    if (lista.data && page > ultima) setPage(ultima)
  }, [lista.data, page, ultima])

  const filtrado = meus || categoria !== '' || buscaAplicada !== ''
  const botaoNovo = (
    <Button onClick={() => abrirForm(true)}>
      <Plus aria-hidden="true" />
      Abrir chamado
    </Button>
  )

  return (
    <div className="space-y-6">
      <PageHeader
        title="Chamados"
        description="O que foi pedido à TI, quem está cuidando e até quando."
        actions={
          <>
            {hasRole('Gestor') && (
              <Button variant="outline" onClick={() => setPrazosAbertos(true)}>
                <Timer aria-hidden="true" />
                Prazos
              </Button>
            )}
            {botaoNovo}
          </>
        }
      />

      {resumo.data && <Numeros resumo={resumo.data} />}
      {resumo.data?.portal_ligado && (
        <p className="text-sm text-muted-foreground">
          Os colaboradores abrem chamado em{' '}
          <a href="/ajuda" target="_blank" rel="noreferrer" className="font-semibold text-brand-text hover:underline">
            {`${window.location.origin}/ajuda`}
          </a>
        </p>
      )}

      <div className="grid items-start gap-4 xl:grid-cols-[minmax(0,1fr)_20rem]">
        <section aria-label="Lista de chamados" className="surface-panel min-w-0">
          <div className="flex flex-wrap items-end gap-3 border-b border-border px-5 py-4">
            <div className="flex min-w-36 flex-col gap-1.5">
              <Label htmlFor="chamados-situacao">Situação</Label>
              <select
                id="chamados-situacao"
                className={selectClass}
                value={situacao}
                onChange={(e) => filtrar(() => setSituacao(e.target.value as SituacaoChamados))}
              >
                <option value="abertos">Em aberto</option>
                <option value="atrasados">Atrasados</option>
                <option value="encerrados">Encerrados</option>
                <option value="todos">Todos</option>
              </select>
            </div>
            <FiltroSelect
              id="chamados-categoria"
              rotulo="Assunto"
              valor={categoria}
              onChange={(v) => filtrar(() => setCategoria(v as CategoriaChamado | ''))}
              opcoes={Object.entries(CATEGORIAS).map(([valor, texto]) => ({ valor, texto }))}
            />
            <div className="flex min-w-48 flex-1 flex-col gap-1.5">
              <Label htmlFor="chamados-busca">Buscar</Label>
              <Input
                id="chamados-busca"
                value={busca}
                onChange={(e) => filtrar(() => setBusca(e.target.value))}
                placeholder="Título, pessoa ou número"
              />
            </div>
            <Button type="button" variant={meus ? 'default' : 'outline'} aria-pressed={meus} onClick={() => filtrar(() => setMeus(!meus))}>
              Só os meus
            </Button>
          </div>

          {lista.isLoading ? (
            <LoadingState label="Carregando chamados..." />
          ) : lista.isError || !lista.data ? (
            <ErrorState error={lista.error} onRetry={() => lista.refetch()} />
          ) : total === 0 ? (
            <EmptyState
              title={filtrado ? 'Nenhum chamado com estes filtros' : situacao === 'atrasados' ? 'Nenhum chamado atrasado' : situacao === 'abertos' ? 'Nenhum chamado em aberto' : 'Nenhum chamado ainda'}
              description={filtrado ? 'Mude o assunto, a situação ou a busca.' : situacao === 'atrasados' ? 'Tudo o que está em aberto ainda está no prazo.' : 'Quando alguém pedir ajuda, registre aqui para não se perder.'}
              action={filtrado || situacao === 'atrasados' ? undefined : botaoNovo}
            />
          ) : (
            <>
              <ListaChamados chamados={lista.data.items} />
              <div className="border-t border-border px-5 py-3">
                <Pagination
                  page={Math.min(page, ultima)}
                  pageSize={pageSize}
                  total={total}
                  onPageChange={setPage}
                  onPageSizeChange={(n) => filtrar(() => setPageSize(n))}
                  isFetching={lista.isFetching}
                />
              </div>
            </>
          )}
        </section>

        {resumo.data && (
          <Quadro titulo="Mais pedidos" descricao="Abertos nos últimos 30 dias.">
            <PorCategoria
              resumo={resumo.data}
              escolhida={categoria}
              onEscolher={(c) => filtrar(() => setCategoria(c === categoria ? '' : c))}
            />
          </Quadro>
        )}
      </div>

      {prazosAbertos && <PrazosDialog onClose={() => setPrazosAbertos(false)} />}
      <NovoChamadoDialog open={novo} onOpenChange={abrirForm} onCreated={(c) => navigate(`/chamados/${c.id}`)} />
    </div>
  )
}

function Numeros({ resumo }: { resumo: ResumoChamados }) {
  return (
    <section aria-label="Números dos chamados" className="surface-panel grid grid-cols-2 gap-x-6 gap-y-5 p-4 sm:grid-cols-3 sm:p-5 xl:grid-cols-6">
      <StatBlock label="Em aberto" value={resumo.abertos} />
      <StatBlock label="Atrasados" value={resumo.atrasados} />
      <StatBlock label="Urgentes" value={resumo.urgentes} />
      <StatBlock label="Sem responsável" value={resumo.sem_responsavel} />
      <StatBlock label="Resolvidos" value={resumo.resolvidos_30d} hint={resumo.no_prazo_pct === null ? 'nos últimos 30 dias' : `${resumo.no_prazo_pct}% no prazo, 30 dias`} />
      <StatBlock label="Tempo até resolver" value={formatarDuracao(resumo.tempo_medio_horas)} hint="em média, 30 dias" />
    </section>
  )
}

function PorCategoria({
  resumo,
  escolhida,
  onEscolher,
}: {
  resumo: ResumoChamados
  escolhida: CategoriaChamado | ''
  onEscolher: (categoria: CategoriaChamado) => void
}) {
  if (resumo.por_categoria.length === 0) {
    return <p className="text-body-sm text-muted-foreground">Nenhum chamado neste período.</p>
  }
  const maior = resumo.por_categoria[0].total
  return (
    <ul className="space-y-1">
      {resumo.por_categoria.map(({ categoria, total }) => (
        <li key={categoria}>
          <button
            type="button"
            aria-pressed={escolhida === categoria}
            onClick={() => onEscolher(categoria)}
            className={cn(
              'block w-full rounded-md px-2 py-1.5 text-left hover:bg-surface-alt focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
              escolhida === categoria && 'bg-brand-soft'
            )}
          >
            <span className="flex justify-between gap-3 text-sm">
              <span>{CATEGORIAS[categoria]}</span>
              <span className="num font-semibold">{total}</span>
            </span>
            <span aria-hidden="true" className="mt-1 block h-1.5 rounded-full bg-surface-alt">
              <span className="block h-full rounded-full bg-brand-text" style={{ width: `${(total / maior) * 100}%` }} />
            </span>
          </button>
        </li>
      ))}
    </ul>
  )
}
