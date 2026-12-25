import { useQuery } from '@tanstack/react-query'
import { RefreshCw } from 'lucide-react'
import { useSearchParams } from 'react-router-dom'
import { getResumoZabbix } from '@/api/zabbix'
import { PageHeader } from '@/components/layout/PageHeader'
import { Button } from '@/components/ui/button'
import { DetailTabs } from '@/components/ui/DetailTabs'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { useAuth } from '@/contexts/AuthContext'
import { ConferenciaInventario } from '@/features/monitoramento/ConferenciaInventario'
import { ListaEquipamentos } from '@/features/monitoramento/ListaEquipamentos'
import { ListaProblemas } from '@/features/monitoramento/ListaProblemas'
import { NiveisFalha } from '@/features/monitoramento/NiveisFalha'
import { SegurancaMaquinas } from '@/features/monitoramento/SegurancaMaquinas'
import { SituacaoPorTipo } from '@/features/monitoramento/SituacaoPorTipo'
import { CHAVE_RESUMO, INTERVALO_LEITURA } from '@/features/monitoramento/monitoramento'
import { formatDateTime } from '@/lib/utils'

/** O que o Zabbix diz agora: problemas, equipamentos com IP e os níveis de falha da empresa. */
export default function MonitoramentoPage() {
  const { hasRole } = useAuth()
  const [params, setParams] = useSearchParams()
  const aba = ['equipamentos', 'seguranca', 'conferencia', 'niveis'].includes(params.get('aba') ?? '') ? params.get('aba')! : 'problemas'
  const tipo = params.get('tipo') ?? ''

  const { data, isLoading, isError, error, isFetching, refetch } = useQuery({
    queryKey: CHAVE_RESUMO,
    queryFn: getResumoZabbix,
    refetchInterval: INTERVALO_LEITURA,
    retry: false,
  })

  function abrir(novaAba: string, novoTipo = '') {
    setParams({ aba: novaAba, ...(novoTipo && { tipo: novoTipo }) }, { replace: true })
  }

  const total = (n?: number) => (n === undefined ? '' : ` (${n})`)
  return (
    <div className="space-y-6">
      <PageHeader
        eyebrow="Infraestrutura"
        title="Monitoramento"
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
          { id: 'problemas', label: `Problemas${total(data?.problemas.length)}` },
          { id: 'equipamentos', label: `Equipamentos${total(data?.equipamentos.length)}` },
          { id: 'seguranca', label: 'Segurança dos PCs' },
          { id: 'conferencia', label: 'Conferência' },
          { id: 'niveis', label: 'Níveis de falha' },
        ]}
      >
        {aba === 'niveis' ? (
          <NiveisFalha podeEditar={hasRole('Gestor')} />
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
            onTipoChange={(novo) => abrir('equipamentos', novo)}
          />
        ) : (
          <ListaProblemas problemas={data.problemas} />
        )}
      </DetailTabs>
    </div>
  )
}
