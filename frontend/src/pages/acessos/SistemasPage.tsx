import { useState } from 'react'
import { Link } from 'react-router-dom'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { Activity, Ban, Copy, ExternalLink, Pencil, Plus, RotateCcw } from 'lucide-react'
import { listSistemas, updateSistema, type Sistema, type SistemaCatalogo } from '@/api/acessos'
import { listarSites, salvarSite, type Site } from '@/api/sites'
import { SistemaFormDialog } from '@/components/acessos/SistemaFormDialog'
import { STATUS_ACESSO, TIPOS_SISTEMA } from '@/components/acessos/rotulos'
import { PageHeader } from '@/components/layout/PageHeader'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { toast } from '@/components/ui/toast'
import { CHAVE_SITES, SITUACOES_SITE, enderecoCurto } from '@/features/sites/sites'
import { getErrorMessage } from '@/lib/api-error'

const CABECALHOS = ['Sistema', 'Onde abre', 'Suporte', 'Pessoas com acesso', 'Situação', '']

function host(url: string): string {
  try {
    return new URL(url).host.toLowerCase()
  } catch {
    return ''
  }
}

function ehLink(endereco: string): boolean {
  return /^https?:\/\//i.test(endereco)
}

/** Catálogo de sistemas (só Gestor). Sem paginação: o catálogo é curto e limitado. */
export default function SistemasPage() {
  const queryClient = useQueryClient()
  const [formAberto, setFormAberto] = useState(false)
  const [editando, setEditando] = useState<Sistema | null>(null)
  const [busca, setBusca] = useState('')

  const { data: sistemas = [], isLoading, isError, error, refetch } = useQuery({
    queryKey: ['acessos', 'sistemas', { include_inactive: true }],
    queryFn: () => listSistemas({ include_inactive: true }),
  })

  // Só para mostrar a situação ao lado do link: se falhar, a lista segue sem ela.
  const sites = useQuery({ queryKey: CHAVE_SITES, queryFn: listarSites })
  const termo = busca.trim().toLowerCase()
  const visiveis = sistemas.filter((s) =>
    [s.nome, s.descricao, s.endereco, s.suporte].some((t) => t?.toLowerCase().includes(termo))
  )

  const alterarSituacao = useMutation({
    mutationFn: ({ id, ativo }: { id: number; ativo: boolean }) => updateSistema(id, { ativo }),
    onSuccess: (_, { ativo }) => {
      queryClient.invalidateQueries({ queryKey: ['acessos'] })
      toast(ativo ? 'Sistema reativado.' : 'Sistema desativado.')
    },
    onError: (err: unknown) => toast(getErrorMessage(err, 'Erro ao atualizar sistema.'), 'error'),
  })
  const idEmAndamento = alterarSituacao.isPending ? alterarSituacao.variables?.id : undefined

  function abrir(sistema: Sistema | null) {
    setEditando(sistema)
    setFormAberto(true)
  }

  return (
    <div className="space-y-6">
      <PageHeader
        title="Sistemas"
        description="O que a empresa usa, onde abre, quem dá suporte e quantas pessoas têm acesso."
        actions={
          <Button onClick={() => abrir(null)}>
            <Plus aria-hidden="true" />
            Novo sistema
          </Button>
        }
      />

      {isLoading ? (
        <LoadingState label="Carregando sistemas..." />
      ) : isError ? (
        <ErrorState error={error} onRetry={() => refetch()} />
      ) : sistemas.length === 0 ? (
        <EmptyState title="Nenhum sistema cadastrado" description="Cadastre o primeiro sistema do catálogo." />
      ) : (
        <div className="surface-panel overflow-hidden">
          <div className="border-b border-border p-3">
            <Input
              aria-label="Buscar sistema"
              placeholder="Buscar por nome, link ou suporte"
              value={busca}
              onChange={(e) => setBusca(e.target.value)}
              className="max-w-sm"
            />
          </div>
          <div className="relative overflow-x-auto">
            <table className="w-full text-sm">
              <thead className="border-b border-border bg-surface-alt">
                <tr>
                  {CABECALHOS.map((h, i) => (
                    <th key={h || i} className="whitespace-nowrap px-4 py-2.5 text-left text-caption text-muted-foreground">
                      {h}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {visiveis.map((s) => {
                  const situacao = STATUS_ACESSO[s.ativo ? 'ativo' : 'desativado']
                  return (
                    <tr key={s.id} className="border-b border-border last:border-0 hover:bg-surface-alt">
                      <td className="px-4 py-2.5">
                        <p className="text-body-sm font-medium">{s.nome}</p>
                        {s.descricao && <p className="text-xs text-muted-foreground">{s.descricao}</p>}
                      </td>
                      <td className="px-4 py-2.5">
                        <OndeAbre sistema={s} sites={sites.data} aoInformar={() => abrir(s)} />
                      </td>
                      <td className="px-4 py-2.5 text-body-sm text-muted-foreground">{s.suporte || '—'}</td>
                      <td className="px-4 py-2.5 text-body-sm">
                        {s.pessoas}
                        <span className="block text-xs text-muted-foreground">
                          {s.funcoes === 1 ? 'em 1 função' : `em ${s.funcoes} funções`}
                        </span>
                      </td>
                      <td className="whitespace-nowrap px-4 py-2.5">
                        <StatusPill status={situacao.label} tone={situacao.tone} />
                      </td>
                      <td className="whitespace-nowrap px-4 py-2.5">
                        <div className="flex gap-1">
                          <Button size="sm" variant="ghost" aria-label={`Editar ${s.nome}`} onClick={() => abrir(s)}>
                            <Pencil size={14} />
                            Editar
                          </Button>
                          {s.ativo ? (
                            <Button
                              size="sm"
                              variant="ghost"
                              aria-label={`Desativar ${s.nome}`}
                              className="text-muted-foreground hover:text-destructive"
                              loading={idEmAndamento === s.id}
                              onClick={() => alterarSituacao.mutate({ id: s.id, ativo: false })}
                            >
                              <Ban size={14} />
                              Desativar
                            </Button>
                          ) : (
                            <Button
                              size="sm"
                              variant="ghost"
                              aria-label={`Reativar ${s.nome}`}
                              loading={idEmAndamento === s.id}
                              onClick={() => alterarSituacao.mutate({ id: s.id, ativo: true })}
                            >
                              <RotateCcw size={14} />
                              Reativar
                            </Button>
                          )}
                        </div>
                      </td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
          {visiveis.length === 0 && (
            <p className="p-4 text-body-sm text-muted-foreground">Nenhum sistema encontrado para “{busca}”.</p>
          )}
        </div>
      )}

      <SistemaFormDialog open={formAberto} onOpenChange={setFormAberto} sistema={editando} />
    </div>
  )
}

/** O link (com a situação do site) ou o caminho do programa; sem nada, o convite para informar. */
function OndeAbre({
  sistema,
  sites,
  aoInformar,
}: {
  sistema: SistemaCatalogo
  sites: Site[] | undefined
  aoInformar: () => void
}) {
  const queryClient = useQueryClient()
  const acompanhar = useMutation({
    mutationFn: (url: string) => salvarSite(null, { nome: sistema.nome, url, ativo: true }),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: CHAVE_SITES })
      toast('Site adicionado ao acompanhamento.')
    },
    onError: (err: unknown) => toast(getErrorMessage(err, 'Não foi possível acompanhar o site.'), 'error'),
  })
  const { endereco, tipo, nome } = sistema

  if (!endereco) {
    return (
      <Button size="sm" variant="ghost" className="-ml-3 text-muted-foreground" onClick={aoInformar}>
        Informar link ou programa
      </Button>
    )
  }

  if (!ehLink(endereco)) {
    return (
      <div className="flex items-center gap-1">
        <div className="min-w-0">
          <p className="max-w-xs break-all text-body-sm">{endereco}</p>
          {tipo && <p className="text-xs text-muted-foreground">{TIPOS_SISTEMA[tipo].rotulo}</p>}
        </div>
        <Button
          size="icon"
          variant="ghost"
          aria-label={`Copiar o caminho de ${nome}`}
          onClick={() =>
            navigator.clipboard.writeText(endereco).then(
              () => toast('Caminho copiado.'),
              () => toast('Não foi possível copiar. Selecione o texto e use Ctrl+C.', 'error')
            )
          }
        >
          <Copy size={14} />
        </Button>
      </div>
    )
  }

  const site = sites?.find((s) => host(s.url) === host(endereco))
  return (
    <div className="space-y-1">
      <a
        href={endereco}
        target="_blank"
        rel="noopener noreferrer"
        aria-label={`Abrir ${nome}`}
        className="inline-flex items-center gap-1.5 break-all text-body-sm font-medium text-brand-text hover:underline"
      >
        {enderecoCurto(endereco)}
        <ExternalLink size={13} className="shrink-0" aria-hidden="true" />
      </a>
      {site ? (
        <Link to="/sites" className="block w-fit" aria-label={`Ver ${nome} em Sites`}>
          <StatusPill status={SITUACOES_SITE[site.situacao].texto} tone={SITUACOES_SITE[site.situacao].tom} />
        </Link>
      ) : (
        sites && (
          <button
            type="button"
            className="flex items-center gap-1 text-xs text-muted-foreground hover:text-foreground"
            disabled={acompanhar.isPending}
            onClick={() => acompanhar.mutate(endereco)}
          >
            <Activity size={12} aria-hidden="true" />
            Acompanhar se está no ar
          </button>
        )
      )}
    </div>
  )
}
