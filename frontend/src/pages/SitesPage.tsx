import { useMemo, useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { ExternalLink, Pencil, Plus, Trash2 } from 'lucide-react'
import { apagarSite, listarSites, type Site } from '@/api/sites'
import { PageHeader } from '@/components/layout/PageHeader'
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from '@/components/ui/alert-dialog'
import { Button } from '@/components/ui/button'
import { FaixaHistorico } from '@/components/ui/FaixaHistorico'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { toast } from '@/components/ui/toast'
import { useAuth } from '@/contexts/AuthContext'
import { haQuanto } from '@/features/monitoramento/monitoramento'
import { SiteFormDialog } from '@/features/sites/SiteFormDialog'
import { CHAVE_SITES, SITUACOES_SITE, contarSituacoes, enderecoCurto, formatarPct, ordenarSites } from '@/features/sites/sites'
import { getErrorMessage } from '@/lib/api-error'

/** Sites da empresa: o que está no ar, instável ou fora, e as últimas 24 horas de cada um. */
export default function SitesPage() {
  const { hasRole } = useAuth()
  const gestor = hasRole('Gestor')
  const queryClient = useQueryClient()
  const [formAberto, setFormAberto] = useState(false)
  const [editando, setEditando] = useState<Site | null>(null)
  const [apagando, setApagando] = useState<Site | null>(null)

  const consulta = useQuery({ queryKey: CHAVE_SITES, queryFn: listarSites, refetchInterval: 60_000 })
  const sites = useMemo(() => ordenarSites(consulta.data ?? []), [consulta.data])

  const apagar = useMutation({
    mutationFn: (id: number) => apagarSite(id),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: CHAVE_SITES })
      toast('Site removido.')
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível remover o site.'), 'error'),
  })

  function abrir(site: Site | null) {
    setEditando(site)
    setFormAberto(true)
  }

  const botaoNovo = gestor && (
    <Button onClick={() => abrir(null)}>
      <Plus aria-hidden="true" />
      Adicionar site
    </Button>
  )

  return (
    <div className="space-y-6">
      <PageHeader
        title="Sites"
        description="O sistema visita cada endereço uma vez por minuto e guarda se abriu e em quanto tempo."
        actions={sites.length > 0 && botaoNovo}
      />

      {consulta.isLoading ? (
        <LoadingState label="Carregando os sites..." />
      ) : consulta.isError ? (
        <ErrorState error={consulta.error} onRetry={() => consulta.refetch()} />
      ) : sites.length === 0 ? (
        <EmptyState
          title="Nenhum site acompanhado ainda"
          description={
            gestor
              ? 'Adicione os sites que a empresa usa todo dia: o do ERP, o de vendas, o do banco, o da operadora.'
              : 'Peça ao Gestor para adicionar os sites que a empresa usa todo dia.'
          }
          action={botaoNovo}
        />
      ) : (
        <section aria-label="Sites acompanhados" className="surface-panel">
          <div className="flex flex-wrap items-center gap-x-5 gap-y-2 border-b border-border px-5 py-3">
            {contarSituacoes(sites).map(({ situacao, total }) => (
              <span key={situacao} className="flex items-center gap-2 text-sm">
                <StatusPill status={SITUACOES_SITE[situacao].texto} tone={SITUACOES_SITE[situacao].tom} />
                <span className="num font-semibold">{total}</span>
              </span>
            ))}
            <span className="ml-auto text-xs text-muted-foreground">Últimas 24 horas. Barra mais alta, resposta mais lenta.</span>
          </div>
          <ul className="divide-y divide-border">
            {sites.map((site) => (
              <LinhaSite
                key={site.id}
                site={site}
                aoEditar={gestor ? () => abrir(site) : undefined}
                aoApagar={gestor ? () => setApagando(site) : undefined}
              />
            ))}
          </ul>
        </section>
      )}

      <section aria-label="Acessos à internet" className="surface-panel p-5">
        <h2 className="text-heading-sm font-semibold">Sites mais acessados e mais bloqueados</h2>
        <p className="mt-1 max-w-[75ch] text-body-sm text-muted-foreground">
          Ainda sem dados. Quem sabe quais sites foram abertos ou bloqueados é o firewall da empresa, e ele ainda não
          envia esse registro para cá: o Zabbix só recebe dele se está ligado ou não. Quando o registro for ligado, este
          quadro mostra os endereços mais abertos e os mais bloqueados por unidade, sem nome de pessoa.
        </p>
      </section>

      <SiteFormDialog open={formAberto} onOpenChange={setFormAberto} site={editando} />
      <AlertDialog open={apagando !== null} onOpenChange={(aberto) => !aberto && setApagando(null)}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Remover {apagando?.nome}?</AlertDialogTitle>
            <AlertDialogDescription>
              O histórico deste site é apagado junto. Para só parar de visitar, edite o site e desmarque a visita.
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Cancelar</AlertDialogCancel>
            <AlertDialogAction onClick={() => apagando && apagar.mutate(apagando.id)}>Remover</AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </div>
  )
}

function LinhaSite({ site, aoEditar, aoApagar }: { site: Site; aoEditar?: () => void; aoApagar?: () => void }) {
  const { texto, tom } = SITUACOES_SITE[site.situacao]
  return (
    <li className="grid items-center gap-x-6 gap-y-3 px-5 py-4 md:grid-cols-[minmax(0,1.1fr)_minmax(0,1.4fr)_auto]">
      <div className="min-w-0">
        <div className="flex flex-wrap items-center gap-2">
          <span className="min-w-0 truncate font-semibold">{site.nome}</span>
          <StatusPill status={texto} tone={tom} />
        </div>
        <a
          href={site.url}
          target="_blank"
          rel="noreferrer"
          className="mt-0.5 inline-flex max-w-full items-center gap-1 text-body-sm text-brand-text hover:underline"
        >
          <span className="truncate">{enderecoCurto(site.url)}</span>
          <ExternalLink className="size-3 shrink-0" aria-hidden="true" />
        </a>
        {site.erro && site.situacao !== 'pausado' && <p className="mt-0.5 text-body-sm text-foreground">{site.erro}.</p>}
      </div>
      <FaixaHistorico serie={site.serie} nome={site.nome} className={site.ativo ? undefined : 'opacity-50'} />
      <div className="flex items-center justify-between gap-5 md:justify-end">
        <dl className="flex gap-5 text-right">
          <div className="min-w-16">
            <dt className="text-xs text-muted-foreground">No ar</dt>
            <dd className="num font-semibold">{formatarPct(site.disponibilidade_pct)}</dd>
          </div>
          <div className="min-w-16">
            <dt className="text-xs text-muted-foreground">
              {site.verificado_em ? haQuanto(site.verificado_em) : 'Resposta'}
            </dt>
            <dd className="num font-semibold">{site.tempo_ms === null ? '—' : `${site.tempo_ms} ms`}</dd>
          </div>
        </dl>
        {aoEditar && aoApagar && (
          <div className="flex">
            <Button size="sm" variant="ghost" className="size-8 p-0" aria-label={`Editar ${site.nome}`} title="Editar" onClick={aoEditar}>
              <Pencil size={14} aria-hidden="true" />
            </Button>
            <Button size="sm" variant="ghost" className="size-8 p-0" aria-label={`Remover ${site.nome}`} title="Remover" onClick={aoApagar}>
              <Trash2 size={14} aria-hidden="true" />
            </Button>
          </div>
        )}
      </div>
    </li>
  )
}
