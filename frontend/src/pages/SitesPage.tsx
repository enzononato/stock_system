import { useMemo, useState } from 'react'
import { useQuery } from '@tanstack/react-query'
import { Plus, Search } from 'lucide-react'
import { Link, useSearchParams } from 'react-router-dom'
import { listarSites, type SituacaoSite } from '@/api/sites'
import { listarLinks } from '@/api/zabbix'
import { PageHeader } from '@/components/layout/PageHeader'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { Quadro } from '@/components/ui/Quadro'
import { EmptyState, ErrorState } from '@/components/ui/StateBlocks'
import { ENDERECO_ALERTAS } from '@/features/alertas/alertas'
import { GradeCartoesLinks } from '@/features/monitoramento/CartoesLinks'
import { CHAVE_LINKS, ordenarLinks, situacaoDoLink } from '@/features/monitoramento/links'
import { LinksForaDaLista } from '@/features/monitoramento/LinksForaDaLista'
import { QuedasRecentes } from '@/features/monitoramento/QuedasRecentes'
import { CartoesSites } from '@/features/sites/CartoesSites'
import { SiteFormDialog } from '@/features/sites/SiteFormDialog'
import { CHAVE_SITES, SITUACOES_SITE, contarSituacoes, ordenarSites } from '@/features/sites/sites'
import { getErrorMessage } from '@/lib/api-error'
import { semAcento } from '@/lib/format'
import { cn } from '@/lib/utils'

const LEGENDA = 'Últimas 24 horas. Barra mais alta, resposta mais lenta.'
const GRADE = 'md:grid-cols-2'
const DIAS_DE_QUEDAS = 7

/** O dia a dia da TI: cada site e cada link de internet, se está no ar e quando caiu. */
export default function SitesPage() {
  const [params, setParams] = useSearchParams()
  const [situacao, setSituacao] = useState<SituacaoSite | null>(null)
  const [busca, setBusca] = useState('')
  // `?novo=1` vem do Painel, do botão "Novo" do topo e da busca (Ctrl+K).
  const novo = params.get('novo') !== null

  const consultaSites = useQuery({ queryKey: CHAVE_SITES, queryFn: listarSites, refetchInterval: 60_000 })
  const consultaLinks = useQuery({ queryKey: CHAVE_LINKS, queryFn: listarLinks, refetchInterval: 60_000, retry: false })
  const sites = useMemo(() => ordenarSites(consultaSites.data ?? []), [consultaSites.data])
  const links = useMemo(() => ordenarLinks(consultaLinks.data ?? [], (l) => l.disponibilidade_pct), [consultaLinks.data])

  const alvo = semAcento(busca.trim())
  const passa = (s: SituacaoSite, ...textos: (string | null)[]) =>
    (situacao === null || s === situacao) && textos.some((t) => semAcento(t ?? '').includes(alvo))
  const sitesVisiveis = sites.filter((s) => passa(s.situacao, s.nome, s.url))
  const linksVisiveis = links.filter((l) => passa(situacaoDoLink(l), l.equipamento.nome, l.equipamento.ip, l.operadora))
  const situacoes = [...sites.map((s) => s.situacao), ...links.map(situacaoDoLink)]

  function abrirForm(aberto: boolean) {
    const proximos = new URLSearchParams(params)
    if (aberto) proximos.set('novo', '1')
    else proximos.delete('novo')
    setParams(proximos, { replace: true })
  }

  const botaoNovo = (
    <Button onClick={() => abrirForm(true)}>
      <Plus aria-hidden="true" />
      Adicionar site
    </Button>
  )

  return (
    <div className="space-y-5">
      <PageHeader
        title="Sites e links"
        description="O sistema confere cada site e cada link de internet uma vez por minuto e guarda quando caiu."
        actions={
          <>
            <Button asChild variant="outline">
              <Link to={ENDERECO_ALERTAS}>Limites e alertas</Link>
            </Button>
            {botaoNovo}
          </>
        }
      />

      {situacoes.length > 0 && (
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div role="group" aria-label="Situação" className="flex flex-wrap gap-2">
            <Filtro texto="Todos" total={situacoes.length} ativo={situacao === null} onClick={() => setSituacao(null)} />
            {contarSituacoes(situacoes).map((c) => (
              <Filtro
                key={c.situacao}
                texto={c.situacao === 'sem_dados' ? 'Sem leitura' : SITUACOES_SITE[c.situacao].texto}
                total={c.total}
                ativo={situacao === c.situacao}
                onClick={() => setSituacao(situacao === c.situacao ? null : c.situacao)}
              />
            ))}
          </div>
          <div className="relative w-full sm:w-72">
            <Search className="pointer-events-none absolute left-3 top-1/2 size-4 -translate-y-1/2 text-muted-foreground" aria-hidden="true" />
            <Input
              type="search"
              aria-label="Procurar site ou link"
              placeholder="Procurar por nome, endereço ou IP"
              value={busca}
              onChange={(e) => setBusca(e.target.value)}
              className="pl-9"
            />
          </div>
        </div>
      )}

      <div className="grid items-start gap-4 xl:grid-cols-[minmax(0,1fr)_22rem]">
        <div className="min-w-0 space-y-4">
          <Quadro titulo="Sites" descricao={LEGENDA}>
            {consultaSites.isError ? (
              <ErrorState error={consultaSites.error} onRetry={() => consultaSites.refetch()} className="py-8" />
            ) : consultaSites.isLoading ? (
              <Aviso>Carregando os sites...</Aviso>
            ) : sites.length === 0 ? (
              <EmptyState
                title="Nenhum site acompanhado ainda"
                description="Adicione os sites que a empresa usa todo dia: o do ERP, o de vendas, o do banco, o da operadora."
                action={botaoNovo}
                className="border-0 py-8 shadow-none"
              />
            ) : sitesVisiveis.length === 0 ? (
              <Aviso>Nenhum site com este filtro.</Aviso>
            ) : (
              <CartoesSites sites={sitesVisiveis} className={GRADE} />
            )}
          </Quadro>
          <Quadro titulo="Links de internet" descricao={LEGENDA}>
            {consultaLinks.isLoading ? (
              <Aviso>Lendo as últimas 24 horas...</Aviso>
            ) : !consultaLinks.data ? (
              <Aviso>{getErrorMessage(consultaLinks.error)}</Aviso>
            ) : linksVisiveis.length === 0 ? (
              <Aviso>{links.length === 0 ? 'Nenhum link monitorado.' : 'Nenhum link com este filtro.'}</Aviso>
            ) : (
              <GradeCartoesLinks links={linksVisiveis} className={GRADE} />
            )}
            <LinksForaDaLista />
          </Quadro>
        </div>
        <Quadro titulo="Quedas" descricao={`Últimos ${DIAS_DE_QUEDAS} dias, a mais recente primeiro.`}>
          <QuedasRecentes dias={DIAS_DE_QUEDAS} />
        </Quadro>
      </div>

      <SiteFormDialog open={novo} onOpenChange={abrirForm} site={null} />
    </div>
  )
}

function Aviso({ children }: { children: string }) {
  return <p className="py-2 text-body-sm text-muted-foreground">{children}</p>
}

function Filtro({ texto, total, ativo, onClick }: { texto: string; total: number; ativo: boolean; onClick: () => void }) {
  return (
    <button
      type="button"
      aria-pressed={ativo}
      onClick={onClick}
      className={cn(
        'flex h-9 items-center gap-2 rounded-full border px-3.5 text-sm focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
        ativo ? 'border-transparent bg-brand-soft font-semibold' : 'border-border bg-surface hover:bg-surface-alt'
      )}
    >
      {texto} <span className="num font-semibold">{total}</span>
    </button>
  )
}
