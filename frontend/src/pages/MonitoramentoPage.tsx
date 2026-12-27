import { useQuery } from '@tanstack/react-query'
import { RefreshCw } from 'lucide-react'
import { useSearchParams } from 'react-router-dom'
import { getResumoZabbix } from '@/api/zabbix'
import { PageHeader } from '@/components/layout/PageHeader'
import { Button } from '@/components/ui/button'
import { DetailTabs } from '@/components/ui/DetailTabs'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { useAuth } from '@/contexts/AuthContext'
import { AbaAlertas } from '@/features/alertas/AbaAlertas'
import { useAlertas } from '@/features/alertas/alertas'
import { AbaGraficos } from '@/features/monitoramento/AbaGraficos'
import { ConferenciaInventario } from '@/features/monitoramento/ConferenciaInventario'
import { ListaEquipamentos, SEM_LOCAL } from '@/features/monitoramento/ListaEquipamentos'
import { ListaProblemas } from '@/features/monitoramento/ListaProblemas'
import { NiveisFalha } from '@/features/monitoramento/NiveisFalha'
import { SegurancaMaquinas } from '@/features/monitoramento/SegurancaMaquinas'
import { SituacaoPorTipo } from '@/features/monitoramento/SituacaoPorTipo'
import { VisaoGeral } from '@/features/monitoramento/VisaoGeral'
import { CHAVE_RESUMO, INTERVALO_LEITURA } from '@/features/monitoramento/monitoramento'
import { formatDateTime } from '@/lib/utils'

/** O que o Zabbix diz agora: problemas, equipamentos com IP e os níveis de falha da empresa. */
export default function MonitoramentoPage() {
  const { hasRole } = useAuth()
  const [params, setParams] = useSearchParams()
  const pedida = params.get('aba') ?? ''
  const aba = ['alertas', 'graficos', 'problemas', 'equipamentos', 'seguranca', 'conferencia', 'niveis'].includes(pedida) ? pedida : 'geral'
  const tipo = params.get('tipo') ?? ''
  const local = params.get('local') ?? ''

  const { data, isLoading, isError, error, isFetching, refetch } = useQuery({
    queryKey: CHAVE_RESUMO,
    queryFn: getResumoZabbix,
    refetchInterval: INTERVALO_LEITURA,
    retry: false,
  })

  const { data: ativos } = useAlertas()

  function abrir(novaAba: string, novoTipo = '', novoLocal = '') {
    setParams({ aba: novaAba, ...(novoTipo && { tipo: novoTipo }), ...(novoLocal && { local: novoLocal }) }, { replace: true })
  }

  const abertos = ativos?.alertas.length || undefined
  const total = (n?: number) => (n === undefined ? '' : ` (${n})`)
  return (
    <div className="space-y-6">
      <PageHeader
        title="Rede e servidores"
        description={data ? `Lido do Zabbix em ${formatDateTime(data.lido_em)}` : 'Situação da rede lida do Zabbix.'}
        actions={
          <Button variant="outline" size="sm" loading={isFetching} onClick={() => refetch()}>
            {!isFetching && <RefreshCw />}
            Atualizar
          </Button>
        }
      />

      {data && (
        <SituacaoPorTipo
          equipamentos={data.equipamentos}
          selecionado={aba === 'equipamentos' ? tipo : undefined}
          onSelect={(novo) => abrir('equipamentos', novo)}
        />
      )}

      <DetailTabs
        label="Monitoramento"
        activeId={aba}
        onSelect={(id) => abrir(id)}
        tabs={[
          { id: 'geral', label: 'Visão geral' },
          { id: 'graficos', label: 'Gráficos' },
          { id: 'alertas', label: `Alertas${total(abertos)}` },
          { id: 'problemas', label: `Problemas${total(data?.problemas.length)}` },
          { id: 'equipamentos', label: `Equipamentos${total(data?.equipamentos.length)}` },
          { id: 'seguranca', label: 'Segurança dos PCs' },
          { id: 'conferencia', label: 'Conferência' },
          { id: 'niveis', label: 'Níveis de falha' },
        ]}
      >
        {aba === 'niveis' ? (
          <NiveisFalha podeEditar={hasRole('Gestor')} />
        ) : aba === 'alertas' ? (
          <AbaAlertas podeEditar={hasRole('Gestor')} />
        ) : aba === 'graficos' ? (
          <AbaGraficos />
        ) : aba === 'seguranca' ? (
          <SegurancaMaquinas />
        ) : aba === 'conferencia' ? (
          <ConferenciaInventario />
        ) : isLoading ? (
          <LoadingState label="Lendo o Zabbix..." />
        ) : isError || !data ? (
          <ErrorState error={error} title="Não foi possível ler o Zabbix" onRetry={() => refetch()} />
        ) : aba === 'equipamentos' ? (
          <ListaEquipamentos
            equipamentos={data.equipamentos}
            tipo={tipo}
            local={local}
            onFiltrar={(novoTipo, novoLocal) => abrir('equipamentos', novoTipo, novoLocal)}
          />
        ) : aba === 'problemas' ? (
          <ListaProblemas problemas={data.problemas} />
        ) : (
          <VisaoGeral
            dados={data}
            onSelect={(novoTipo, novoLocal) => abrir('equipamentos', novoTipo, novoLocal ?? SEM_LOCAL)}
            onVerProblemas={() => abrir('problemas')}
            onVerLimites={() => abrir('alertas')}
          />
        )}
      </DetailTabs>
    </div>
  )
}
