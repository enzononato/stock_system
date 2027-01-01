import { useState } from 'react'
import { keepPreviousData, useQuery } from '@tanstack/react-query'
import { getGraficosDoItem, type Periodo } from '@/api/zabbix'
import { GraficoSeries, Legenda } from './GraficoSeries'
import { SeletorPeriodo } from './SeletorPeriodo'
import { PERIODOS, RESPOSTA, TRAFEGO, USO, semVazioInicial } from './graficos'

const BLOCOS = [
  { titulo: 'Processador e memória', series: USO, maximo: 100 },
  { titulo: 'Tráfego de rede (Mb/s)', series: TRAFEGO },
  { titulo: 'Latência (ms)', series: RESPOSTA },
]

/** Gráficos de um equipamento do cadastro. Só aparece o que o Zabbix mede nele. */
export function GraficosDoItem({ itemId }: { itemId: number }) {
  const [periodo, setPeriodo] = useState<Periodo>('24h')
  const { data, isLoading, isError } = useQuery({
    queryKey: ['zabbix', 'item', itemId, 'graficos', periodo],
    queryFn: () => getGraficosDoItem(itemId, periodo),
    placeholderData: keepPreviousData,
    refetchInterval: 60_000,
    retry: false,
  })
  const lido = data && semVazioInicial(data).dados
  const medidas = lido?.equipamentos[0]?.medidas ?? {}
  const blocos = BLOCOS.filter((b) => b.series.some((s) => medidas[s.medida]))

  return (
    <section aria-label="Gráficos" className="space-y-3">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <h3 className="text-heading-sm text-foreground">Ao longo do tempo</h3>
        <SeletorPeriodo opcoes={PERIODOS} valor={periodo} onChange={setPeriodo} />
      </div>
      {!lido || blocos.length === 0 ? (
        <p className="text-sm text-muted-foreground">
          {isLoading ? 'Lendo o Zabbix...' : isError ? 'Não foi possível ler os gráficos.' : 'Sem leituras neste período.'}
        </p>
      ) : (
        <div className="grid gap-x-6 gap-y-5 lg:grid-cols-2">
          {blocos.map((b) => (
            <div key={b.titulo} className="min-w-0 space-y-2">
              <h4 className="text-sm font-semibold">{b.titulo}</h4>
              {b.series.length > 1 && <Legenda series={b.series} />}
              <GraficoSeries
                nome={b.titulo}
                momentos={lido.momentos}
                passoMinutos={lido.passo_minutos}
                medidas={medidas}
                series={b.series}
                maximo={b.maximo}
                sincronia={`item-${itemId}`}
              />
            </div>
          ))}
        </div>
      )}
    </section>
  )
}
