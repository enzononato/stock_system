import { useMemo, useState } from 'react'
import { useIsFetching, useQuery, useQueryClient } from '@tanstack/react-query'
import { Link } from 'react-router-dom'
import {
  AreaChart,
  Area,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  ResponsiveContainer,
} from 'recharts'
import {
  ArrowRight,
  Bell,
  Boxes,
  FileSignature,
  Loader2,
  PackageCheck,
  RefreshCw,
  TrendingUp,
  Undo2,
  Wrench,
} from 'lucide-react'

import { getAlertasPainel, getResumoPainel } from '@/api/painel'
import { listUnidades } from '@/api/unidades'
import { getLoansChart } from '@/api/reports'
import { PageHeader } from '@/components/layout/PageHeader'
import { Button } from '@/components/ui/button'
import {
  Dialog, DialogContent, DialogDescription, DialogTitle, DialogTrigger,
} from '@/components/ui/dialog'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { useAuth } from '@/contexts/AuthContext'
import { EquipamentosPorUnidade } from '@/features/painel/EquipamentosPorUnidade'
import { IndicadoresPainel } from '@/features/painel/IndicadoresPainel'
import { ListaAlertas } from '@/features/painel/ListaAlertas'
import { useTheme } from '@/lib/theme'
import { formatDateTime } from '@/lib/utils'

interface PontoDia {
  dia: string
  Empréstimos: number
  Devoluções: number
}

// A referência CSS acompanha a troca de tema sem capturar a cor anterior.
function corDoToken(nome: string, alternativa: string): string {
  return "var(" + nome + ", " + alternativa + ")"
}

const CORES_GRAFICO = {
  serie1: () => 'var(--brand-text)',
  serie2: () => 'var(--wave-return)',
  grade: () => corDoToken('--border', '#D9D9D4'),
  eixo: () => corDoToken('--text-secondary', '#5F5F5A'),
}

interface LinkRapido {
  to: string
  label: string
  description: string
  icon: typeof Boxes
  /** Sem `roles`: visível para qualquer papel (mesma convenção da Sidebar). */
  roles?: string[]
}

const LINKS_RAPIDOS: LinkRapido[] = [
  {
    to: '/stock',
    label: 'Consultar Estoque',
    description: 'Localizar e consultar patrimônios',
    icon: Boxes,
  },
  {
    to: '/loan',
    label: 'Novo Empréstimo',
    description: 'Atribuir ativo e gerar termo',
    icon: PackageCheck,
    roles: ['Gestor', 'Técnico'],
  },
  {
    to: '/return',
    label: 'Devolução Física',
    description: 'Conferir periféricos e estado',
    icon: Undo2,
    roles: ['Gestor', 'Técnico'],
  },
  {
    to: '/terms',
    label: 'Termos de Responsabilidade',
    description: 'Assinaturas e PDFs arquivados',
    icon: FileSignature,
    roles: ['Gestor', 'Técnico'],
  },
  {
    to: '/manutencoes',
    label: 'Manutenções',
    description: 'Ordens abertas e custo',
    icon: Wrench,
    roles: ['Gestor', 'Técnico'],
  },
]

export default function DashboardPage() {
  useTheme()

  const { hasRole } = useAuth()
  // Os alertas são pendências que só Gestor e Técnico resolvem (e trazem nome de
  // colaborador desligado): o endpoint é restrito a eles, então o Jovem Aprendiz nem
  // dispara a consulta (sem 403 previsível) e vê só os indicadores.
  const podeVerAlertas = hasRole('Gestor', 'Técnico')

  const [revenda, setRevenda] = useState('')
  const [notificacoesAbertas, setNotificacoesAbertas] = useState(false)
  const [ocultas, setOcultas] = useState<Set<string>>(() => new Set())
  const unidadesQuery = useQuery({
    queryKey: ['unidades', 'painel'],
    queryFn: () => listUnidades(),
  })
  const filtro = revenda || undefined
  const queryClient = useQueryClient()
  const buscandoIndicadores = useIsFetching({ queryKey: ['painel'] }) > 0

  const now = new Date()
  const currentYear = now.getFullYear()
  const currentMonth = now.getMonth() + 1

  // Todos os números vêm do servidor (sem o limite de 500 itens do cliente).
  const resumoQuery = useQuery({
    queryKey: ['painel', 'resumo', filtro],
    queryFn: () => getResumoPainel(filtro),
  })
  const alertasQuery = useQuery({
    queryKey: ['painel', 'alertas', filtro],
    queryFn: () => getAlertasPainel(filtro),
    enabled: podeVerAlertas,
  })

  const notificacoes = alertasQuery.data?.alertas.filter((alerta) => !ocultas.has(alerta.chave)) ?? []

  function ocultarNotificacoes(chaves: string[]) {
    setOcultas((atuais) => new Set([...atuais, ...chaves]))
  }

  const loansChartQuery = useQuery({
    queryKey: ['dashboard', 'chart-loans', currentYear, currentMonth, filtro],
    queryFn: () => getLoansChart(currentYear, currentMonth, filtro),
  })

  const atualizando = buscandoIndicadores || loansChartQuery.isFetching

  // Últimos 15 dias do gráfico mensal de empréstimos x devoluções. O
  // endpoint (`/reports/charts/loans`) devolve o mês inteiro; o recorte para
  // os últimos 15 dias é feito aqui, DEPOIS de parear cada dia com seu valor
  // pelo índice — recortar `days.slice(-15)` primeiro e só então indexar o
  // array `values` original pelo novo índice desalinha dia e valor em
  // qualquer mês com mais de 15 dias de movimentação.
  const chartData = useMemo<PontoDia[]>(() => {
    const dias = loansChartQuery.data?.days ?? []
    const valores = loansChartQuery.data?.values ?? []
    const valores2 = loansChartQuery.data?.values2 ?? []
    // Sem dias retornados, mostrar estado vazio em vez de inventar pontos.
    if (dias.length === 0) {
      return []
    }
    const completo: PontoDia[] = dias.map((dia, i) => ({
      dia: `D${dia}`,
      Empréstimos: valores[i] ?? 0,
      Devoluções: valores2[i] ?? 0,
    }))
    return completo.slice(-15)
  }, [loansChartQuery.data])

  const linksVisiveis = LINKS_RAPIDOS.filter((link) => !link.roles || hasRole(...link.roles))

  const classePainel = 'min-w-0 bg-surface border border-border rounded-lg p-5 sm:p-6 space-y-5'
  const resumo = resumoQuery.data

  return (
    <div className="space-y-6">
      <PageHeader
        title="Painel"
        className="items-start sm:flex-wrap"
        description={resumo ? `Atualizado em ${formatDateTime(resumo.gerado_em)}` : undefined}
        actions={
          <div className="flex flex-wrap items-center gap-2">
            <label className="flex items-center gap-2 text-body-sm text-muted-foreground">
              Revenda
              <select
                value={revenda}
                onChange={(event) => setRevenda(event.target.value)}
                className="h-9 min-w-0 max-w-[60vw] rounded-md border border-border bg-surface px-2 text-foreground"
              >
                <option value="">Todas as revendas</option>
                {(unidadesQuery.data ?? []).map((unidade) => (
                  <option key={unidade.id} value={unidade.nome}>{unidade.nome.toUpperCase()}</option>
                ))}
              </select>
            </label>
            {podeVerAlertas && (
              <Dialog open={notificacoesAbertas} onOpenChange={setNotificacoesAbertas}>
                <DialogTrigger asChild>
                  <Button
                    type="button"
                    variant="outline"
                    size="sm"
                    className="min-w-9 px-2"
                    aria-label={notificacoes.length ? 'Notificações (' + notificacoes.length + ')' : 'Notificações'}
                  >
                    <Bell aria-hidden="true" />
                    {notificacoes.length > 0 && <span>{notificacoes.length}</span>}
                  </Button>
                </DialogTrigger>
                <DialogContent className="left-auto right-0 top-0 h-dvh w-full max-w-md translate-x-0 translate-y-0 content-start overflow-y-auto bg-surface sm:rounded-none">
                  <div className="flex flex-wrap items-start justify-between gap-3 pr-8">
                    <div className="space-y-1">
                      <DialogTitle>Notificações</DialogTitle>
                      <DialogDescription>{revenda ? revenda.toUpperCase() : 'Todas as revendas'}</DialogDescription>
                    </div>
                    {notificacoes.length > 0 && (
                      <Button
                        variant="outline"
                        size="sm"
                        onClick={() => ocultarNotificacoes(notificacoes.map((alerta) => alerta.chave))}
                      >
                        Limpar tudo
                      </Button>
                    )}
                  </div>
                  {alertasQuery.isLoading ? (
                    <LoadingState label="Carregando notificações..." className="py-8" />
                  ) : alertasQuery.isError || !alertasQuery.data ? (
                    <ErrorState
                      error={alertasQuery.error}
                      title="Não foi possível carregar as notificações"
                      onRetry={() => alertasQuery.refetch()}
                    />
                  ) : (
                    <ListaAlertas
                      dados={{ ...alertasQuery.data, total: notificacoes.length, alertas: notificacoes }}
                      onNavigate={() => setNotificacoesAbertas(false)}
                      onDismiss={(chave) => ocultarNotificacoes([chave])}
                    />
                  )}
                </DialogContent>
              </Dialog>
            )}
            <Button
              type="button"
              variant="outline"
              size="sm"
              loading={atualizando}
              onClick={() => {
                void queryClient.refetchQueries({ queryKey: ['painel'], type: 'active' })
                void loansChartQuery.refetch()
              }}
            >
              {!atualizando && <RefreshCw />}
              Atualizar
            </Button>
          </div>
        }
      />

      {unidadesQuery.isError && (
        <div role="status" className="flex flex-wrap items-center gap-2 text-body-sm text-muted-foreground">
          Não foi possível carregar as revendas.
          <Button variant="outline" size="sm" onClick={() => unidadesQuery.refetch()}>Tentar novamente</Button>
        </div>
      )}

      {resumoQuery.isLoading ? (
        <LoadingState label="Carregando indicadores..." />
      ) : resumoQuery.isError || !resumo ? (
        <ErrorState
          error={resumoQuery.error}
          title="Não foi possível carregar o painel"
          onRetry={() => resumoQuery.refetch()}
        />
      ) : (
        <>
          <IndicadoresPainel resumo={resumo} />


        </>
      )}

      {/* Seção inferior: movimentação e acesso rápido */}
      <div className="grid grid-cols-1 items-start gap-6 lg:grid-cols-12">
        <div className={`lg:col-span-8 ${classePainel}`}>
          <div className="flex flex-col gap-3 border-b border-border pb-3 xl:flex-row xl:items-start xl:justify-between">
            <div>
              <h2 className="text-body font-semibold text-foreground flex items-center gap-2">
                <TrendingUp className="size-4 text-muted-foreground" />
                Empréstimos e devoluções
              </h2>
              <p className="text-body-sm text-muted-foreground">
                Fluxo de empréstimos e devoluções nos últimos dias
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-x-4 gap-y-2 text-xs font-mono">
              <span className="flex items-center gap-1">
                <span className="size-2 rounded-full bg-[var(--brand-text)]" /> Empréstimos
              </span>
              <span className="flex items-center gap-1 text-muted-foreground">
                <span className="w-5 border-t-[3px] border-dashed border-[color:var(--wave-return)]" /> Devoluções
              </span>
            </div>
          </div>

          <div className="h-64 w-full pt-2">
            {loansChartQuery.isLoading ? (
              <div className="h-full flex items-center justify-center gap-2 text-body-sm text-muted-foreground">
                <Loader2 className="h-4 w-4 animate-spin" />
                Carregando gráfico...
              </div>
            ) : loansChartQuery.isError ? (
              <div className="h-full flex flex-col items-center justify-center gap-3 text-body-sm text-muted-foreground">
                <p>Não foi possível carregar este gráfico.</p>
                <Button variant="outline" size="sm" onClick={() => loansChartQuery.refetch()}>
                  <RefreshCw size={14} />
                  Tentar novamente
                </Button>
              </div>
            ) : (
              chartData.length === 0 ? (
                <div className="flex h-full flex-col items-center justify-center gap-2 text-center">
                  <TrendingUp aria-hidden="true" className="size-6 text-muted-foreground" />
                  <p className="text-sm font-medium">Sem movimentações neste período</p>
                  <p className="text-body-sm text-muted-foreground">Os empréstimos e as devoluções aparecerão aqui.</p>
                </div>
              ) : <ResponsiveContainer width="100%" height="100%">
                <AreaChart accessibilityLayer data={chartData} margin={{ top: 5, right: 10, left: -20, bottom: 0 }}>
                  {/* Degradê vertical sob cada linha; as cores vêm de corDoToken
                      para acompanhar a troca de tema (ver useTheme acima). */}
                  <defs>
                    <linearGradient id="colorEmp" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%" stopColor={CORES_GRAFICO.serie1()} stopOpacity={0.25} />
                      <stop offset="95%" stopColor={CORES_GRAFICO.serie1()} stopOpacity={0} />
                    </linearGradient>
                    <linearGradient id="colorDev" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%" stopColor={CORES_GRAFICO.serie2()} stopOpacity={0.2} />
                      <stop offset="95%" stopColor={CORES_GRAFICO.serie2()} stopOpacity={0} />
                    </linearGradient>
                  </defs>
                  <CartesianGrid strokeDasharray="3 3" stroke={CORES_GRAFICO.grade()} vertical={false} />
                  <XAxis
                    dataKey="dia"
                    tick={{ fontSize: 11, fill: CORES_GRAFICO.eixo() }}
                    axisLine={false}
                    tickLine={false}
                  />
                  <YAxis
                    allowDecimals={false}
                    tick={{ fontSize: 11, fill: CORES_GRAFICO.eixo() }}
                    axisLine={false}
                    tickLine={false}
                  />
                  <Tooltip
                    contentStyle={{
                      backgroundColor: corDoToken('--surface', '#FFFFFF'),
                      borderColor: corDoToken('--border', '#D9D9D4'),
                      borderRadius: 6,
                      fontSize: 12,
                      fontWeight: 600,
                      color: corDoToken('--text-primary', '#111111'),
                      boxShadow: corDoToken('--shadow-overlay', '0 2px 12px rgba(0, 0, 0, 0.08)'),
                    }}
                  />
                  <Area
                    type="monotone" isAnimationActive={false}
                    dataKey="Empréstimos"
                    stroke={CORES_GRAFICO.serie1()}
                    strokeWidth={2.75}
                    fill="url(#colorEmp)"
                  />
                  <Area
                    type="monotone" isAnimationActive={false}
                    dataKey="Devoluções"
                    stroke={CORES_GRAFICO.serie2()} strokeDasharray="7 4"
                    strokeWidth={2.75}
                    fill="url(#colorDev)"
                  />
                </AreaChart>
              </ResponsiveContainer>
            )}
          </div>

          <div className="flex flex-wrap items-center justify-between gap-x-4 gap-y-2 border-t border-border pt-3 text-xs text-muted-foreground">
            <Link
              to="/charts"
              className="text-foreground hover:underline inline-flex items-center gap-1 font-medium"
            >
              Ver indicadores detalhados <ArrowRight className="size-3" />
            </Link>
          </div>
        </div>

        {/* Acesso operacional rápido (4 colunas) */}
        <div className={`lg:col-span-4 ${classePainel}`}>
          <div className="border-b border-border pb-3">
            <h2 className="text-body font-semibold text-foreground">Acesso rápido</h2>
            <p className="text-body-sm text-muted-foreground">
              Acesso direto às operações rotineiras
            </p>
          </div>

          <div className="divide-y divide-border">
            {linksVisiveis.map(({ to, label, description, icon: Icon }) => (
              <Link
                key={to}
                to={to}
                className="group flex min-h-12 items-center justify-between gap-3 px-2 py-2.5 transition-colors hover:bg-surface-alt focus-visible:bg-surface-alt"
              >
                <div className="flex items-center gap-2.5">
                  <Icon className="size-4 shrink-0 text-muted-foreground group-hover:text-foreground" />
                  <div>
                    <p className="text-body-sm font-medium text-foreground">{label}</p>
                    <p className="text-[11px] text-muted-foreground">{description}</p>
                  </div>
                </div>
                <ArrowRight className="size-3.5 shrink-0 text-muted-foreground group-hover:text-foreground" />
              </Link>
            ))}
          </div>
        </div>
      </div>
      {resumo && (
        <section className={classePainel} aria-label="Equipamentos por revenda">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-border pb-4">
            <h2 className="text-body font-semibold text-foreground">Equipamentos por revenda</h2>
            <Link to="/stock" className="inline-flex items-center gap-2 text-body-sm font-medium text-brand-text hover:underline">
              Consultar estoque <ArrowRight aria-hidden="true" className="size-4" />
            </Link>
          </div>
          <EquipamentosPorUnidade unidades={resumo.equipamentos.por_unidade} />
        </section>
      )}
    </div>
  )
}
