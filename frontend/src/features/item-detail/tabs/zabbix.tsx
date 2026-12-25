import type { ReactNode } from 'react'
import { useQuery } from '@tanstack/react-query'
import type { Item } from '@/api/items'
import { getFichaZabbix, type LeituraMaquina } from '@/api/zabbix'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { GraficosDoItem } from '@/features/monitoramento/GraficosDoItem'
import { Pendencias } from '@/features/monitoramento/SegurancaMaquinas'
import {
  SEM_NIVEL,
  formatarResposta,
  haQuanto,
  rotuloSituacao,
  simNao,
  textoAntivirus,
  textoAtualizacao,
} from '@/features/monitoramento/monitoramento'
import { formatDateTime } from '@/lib/utils'
import type { ItemDetailTab } from '../types'

function Campo({ rotulo, children }: { rotulo: string; children: ReactNode }) {
  return (
    <div className="space-y-0.5">
      <dt className="text-caption text-muted-foreground">{rotulo}</dt>
      <dd className="text-sm font-medium text-foreground">{children}</dd>
    </div>
  )
}

function disco(m: LeituraMaquina): string {
  if (m.disco_total_gb === null) return '—'
  return `${m.disco_total_gb} GB${m.disco_usado_pct === null ? '' : `, ${m.disco_usado_pct}% usado`}`
}

function ZabbixTab({ item }: { item: Item }) {
  const { data, isLoading, isError, error, refetch } = useQuery({
    queryKey: ['zabbix', 'item', item.id],
    queryFn: () => getFichaZabbix(item.id),
    refetchInterval: 60_000,
    retry: false,
  })
  if (isLoading) return <LoadingState label="Lendo o Zabbix..." />
  if (isError || !data) {
    return <ErrorState error={error} title="Não foi possível ler o Zabbix" onRetry={() => refetch()} />
  }
  if (!data.equipamento) {
    return (
      <p className="text-sm text-muted-foreground">
        {item.host
          ? `O Zabbix não tem um equipamento com o Host "${item.host}". Confira se o nome no cadastro é igual ao da máquina.`
          : 'Para ver este equipamento no Zabbix, preencha no cadastro o Host (nome da máquina) ou, em impressoras e access points, o IP.'}
      </p>
    )
  }

  const { equipamento: e, maquina: m, problemas } = data
  const situacao = rotuloSituacao(e)
  return (
    <div className="space-y-6">
      <dl className="grid grid-cols-2 gap-4 sm:grid-cols-3 lg:grid-cols-4">
        <Campo rotulo="Agora">
          <StatusPill status={situacao.texto} tone={situacao.tom} />
        </Campo>
        <Campo rotulo="No Zabbix">{e.nome}</Campo>
        <Campo rotulo="IP">
          <span className="font-mono">{e.ip ?? '—'}</span>
        </Campo>
        {m ? (
          <>
            <Campo rotulo="Sistema">{m.sistema ?? '—'}</Campo>
            <Campo rotulo="Memória">{m.memoria_gb === null ? '—' : `${m.memoria_gb} GB`}</Campo>
            <Campo rotulo="Disco C:">{disco(m)}</Campo>
            <Campo rotulo="Antivírus">{textoAntivirus(m)}</Campo>
            <Campo rotulo="Última atualização de segurança">{textoAtualizacao(m.dias_sem_atualizacao)}</Campo>
            <Campo rotulo="BitLocker ativo">{simNao(m.bitlocker)}</Campo>
            <Campo rotulo="Windows ativado">{simNao(m.ativado)}</Campo>
            <Campo rotulo="Ligado desde">{m.ligado_desde ? formatDateTime(m.ligado_desde) : '—'}</Campo>
            <Campo rotulo="Pendências">
              <Pendencias codigos={m.pendencias} />
            </Campo>
          </>
        ) : (
          <Campo rotulo="Resposta">{formatarResposta(e.latencia_ms)}</Campo>
        )}
      </dl>
      {m && (
        <p className="text-xs text-muted-foreground">
          {m.lido_em
            ? `Última leitura da máquina: ${formatDateTime(m.lido_em)}.`
            : 'Sem leitura nas últimas 24 horas: a máquina está desligada ou fora da rede.'}
        </p>
      )}

      <GraficosDoItem itemId={item.id} />

      <section className="space-y-2">
        <h3 className="text-heading-sm text-foreground">Problemas abertos no Zabbix</h3>
        {problemas.length === 0 ? (
          <p className="text-sm text-muted-foreground">Nenhum problema aberto.</p>
        ) : (
          <ul className="divide-y divide-border">
            {problemas.map((p) => (
              <li key={p.id} className="flex items-center justify-between gap-3 py-2">
                <span className="min-w-0 text-sm">
                  {p.nome}
                  {p.outro_antivirus && (
                    <span className="block text-xs text-muted-foreground">
                      Protegido pelo {p.outro_antivirus}: não é falha.
                    </span>
                  )}
                </span>
                <span className="flex shrink-0 items-center gap-3">
                  <span className="text-xs text-muted-foreground">{haQuanto(p.desde)}</span>
                  <StatusPill status={p.nivel?.nome ?? SEM_NIVEL} tone={p.nivel?.tom ?? 'neutral'} />
                </span>
              </li>
            ))}
          </ul>
        )}
      </section>
    </div>
  )
}

const tab: ItemDetailTab = {
  id: 'zabbix',
  label: 'Zabbix',
  order: 15,
  roles: ['Gestor', 'Técnico'],
  Component: ZabbixTab,
}

export default tab
