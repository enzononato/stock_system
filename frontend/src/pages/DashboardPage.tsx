import { useIsFetching, useQuery, useQueryClient } from '@tanstack/react-query'
import { RefreshCw } from 'lucide-react'
import { Link } from 'react-router-dom'
import { getAlertasPainel, getResumoPainel } from '@/api/painel'
import { PageHeader } from '@/components/layout/PageHeader'
import { Button } from '@/components/ui/button'
import { Quadro } from '@/components/ui/Quadro'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { useAuth } from '@/contexts/AuthContext'
import { MonitoramentoPainel } from '@/features/monitoramento/MonitoramentoPainel'
import { EquipamentosPorUnidade } from '@/features/painel/EquipamentosPorUnidade'
import { IndicadoresPainel } from '@/features/painel/IndicadoresPainel'
import { ListaAlertas } from '@/features/painel/ListaAlertas'
import { Movimentacao } from '@/features/painel/Movimentacao'
import { formatDateTime } from '@/lib/utils'

/** Tudo o que o botão "Atualizar" relê. */
const LEITURAS = ['painel', 'zabbix', 'sites']

/** Primeira tela: o que precisa de atenção na rede e nos equipamentos, sem abrir mais nada. */
export default function DashboardPage() {
  const { hasRole } = useAuth()
  // Rede e alertas são da TI (o servidor recusa os outros papéis): o Jovem Aprendiz nem consulta.
  const daTI = hasRole('Gestor', 'Técnico')
  const queryClient = useQueryClient()
  const atualizando =
    useIsFetching({ predicate: (q) => LEITURAS.includes(String(q.queryKey[0])) }) > 0

  const resumoQuery = useQuery({ queryKey: ['painel', 'resumo'], queryFn: getResumoPainel })
  const alertasQuery = useQuery({ queryKey: ['painel', 'alertas'], queryFn: getAlertasPainel, enabled: daTI })
  const resumo = resumoQuery.data

  return (
    <div className="space-y-6">
      <PageHeader
        title="Painel"
        description={resumo ? `Atualizado em ${formatDateTime(resumo.gerado_em)}` : undefined}
        actions={
          <Button
            type="button"
            variant="outline"
            size="sm"
            loading={atualizando}
            onClick={() => LEITURAS.forEach((chave) => void queryClient.refetchQueries({ queryKey: [chave], type: 'active' }))}
          >
            {!atualizando && <RefreshCw />}
            Atualizar
          </Button>
        }
      />

      {daTI && <MonitoramentoPainel alertas={alertasQuery.data} />}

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
          <div className="grid items-start gap-4 xl:grid-cols-2">
            {daTI && (
              <div id="alertas" className="surface-panel min-w-0 scroll-mt-4 p-4 sm:p-5">
                {alertasQuery.isLoading ? (
                  <LoadingState label="Carregando alertas..." className="py-8" />
                ) : alertasQuery.isError || !alertasQuery.data ? (
                  <ErrorState
                    error={alertasQuery.error}
                    title="Não foi possível carregar os alertas"
                    onRetry={() => alertasQuery.refetch()}
                    className="py-8"
                  />
                ) : (
                  <ListaAlertas dados={alertasQuery.data} />
                )}
              </div>
            )}
            <div className="min-w-0 space-y-4">
              <Quadro titulo="Equipamentos por unidade" descricao="Ativos cadastrados e a situação de cada um.">
                <EquipamentosPorUnidade unidades={resumo.equipamentos.por_unidade} />
              </Quadro>
              <Quadro
                titulo="Empréstimos e devoluções"
                descricao="Por dia, neste mês."
                acao={
                  <Link to="/charts" className="text-body-sm font-medium text-brand-text hover:underline">
                    Ver indicadores
                  </Link>
                }
              >
                <Movimentacao />
              </Quadro>
            </div>
          </div>
        </>
      )}
    </div>
  )
}
