import { useState } from 'react'
import { keepPreviousData, useQuery } from '@tanstack/react-query'
import { useSearchParams } from 'react-router-dom'
import { getGraficos, type Graficos, type MedidasEquipamento, type Periodo } from '@/api/zabbix'
import { Quadro } from '@/components/ui/Quadro'
import { ErrorState } from '@/components/ui/StateBlocks'
import { cn } from '@/lib/utils'
import { GraficoSeries, Legenda } from './GraficoSeries'
import { MaisQuedas, QuedasPorDia } from './MaisQuedas'
import { SeletorPeriodo } from './SeletorPeriodo'
import {
  PERIODOS,
  RESPOSTA,
  TRAFEGO,
  USO,
  formatarMedida,
  rotuloMomento,
  semVazioInicial,
  ultimoValor,
  type Serie,
} from './graficos'

/** O que aconteceu na rede ao longo do tempo, com o mesmo período em todos os quadros. */
export function AbaGraficos() {
  const [params, setParams] = useSearchParams()
  const periodo = PERIODOS.find((p) => p.valor === params.get('periodo'))?.valor ?? '24h'
  const [rede, setRede] = useState(false)
  const series = rede ? TRAFEGO : USO
  const dias = periodo === '30d' ? 30 : 7

  function mudarPeriodo(novo: Periodo) {
    const proximos = new URLSearchParams(params)
    proximos.set('periodo', novo)
    setParams(proximos, { replace: true })
  }

  return (
    <div className="space-y-4">
      <SeletorPeriodo valor={periodo} onChange={mudarPeriodo} />

      <QuadroDoGrupo
        titulo="Servidores e máquinas virtuais"
        grupo="servidores"
        periodo={periodo}
        series={series}
        maximo={rede ? undefined : 100}
        acao={
          <div role="group" aria-label="O que mostrar" className="flex gap-1 rounded-md border border-border p-1">
            {[
              { texto: 'Processador e memória', valor: false },
              { texto: 'Tráfego de rede', valor: true },
            ].map((o) => (
              <button
                key={o.texto}
                type="button"
                aria-pressed={rede === o.valor}
                onClick={() => setRede(o.valor)}
                className={cn(
                  'rounded px-2.5 py-1 text-body-sm focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
                  rede === o.valor ? 'bg-brand-soft font-semibold' : 'text-muted-foreground hover:bg-surface-alt'
                )}
              >
                {o.texto}
              </button>
            ))}
          </div>
        }
      />

      <QuadroDoGrupo titulo="Links de internet" grupo="links" periodo={periodo} series={RESPOSTA} />

      <div className="grid items-start gap-4 xl:grid-cols-2">
        <Quadro titulo="Quedas por dia" descricao={`Últimos ${dias} dias, sem contar computadores desligados.`}>
          <QuedasPorDia dias={dias} />
        </Quadro>
        <Quadro titulo="Quem mais caiu" descricao={`Últimos ${dias} dias, com o tempo somado fora do ar.`}>
          <MaisQuedas dias={dias} />
        </Quadro>
      </div>
    </div>
  )
}

interface QuadroDoGrupoProps {
  titulo: string
  grupo: 'servidores' | 'links'
  periodo: Periodo
  series: Serie[]
  maximo?: number
  acao?: React.ReactNode
}

function QuadroDoGrupo({ titulo, grupo, periodo, series, maximo, acao }: QuadroDoGrupoProps) {
  const consulta = useQuery({
    queryKey: ['zabbix', 'graficos', grupo, periodo],
    queryFn: () => getGraficos(grupo, periodo),
    placeholderData: keepPreviousData,
    refetchInterval: 60_000,
    retry: false,
  })
  const descricao = grupo === 'links' ? 'Tempo de resposta. O fundo vermelho marca quando faltou resposta.' : undefined
  return (
    <Quadro titulo={titulo} descricao={descricao} acao={acao}>
      {consulta.data ? (
        <div className={cn(consulta.isPlaceholderData && 'opacity-60')}>
          <Grade dados={consulta.data} series={series} maximo={maximo} sincronia={grupo} />
        </div>
      ) : consulta.isLoading ? (
        <p className="py-8 text-center text-body-sm text-muted-foreground">Lendo o Zabbix...</p>
      ) : (
        <ErrorState error={consulta.error} title="Não foi possível ler o Zabbix" onRetry={() => consulta.refetch()} className="py-8" />
      )}
    </Quadro>
  )
}

function Grade({ dados: lidos, series, maximo, sincronia }: { dados: Graficos; series: Serie[]; maximo?: number; sincronia: string }) {
  const { dados, desde } = semVazioInicial(lidos)
  const temLeitura = (e: MedidasEquipamento) => series.some((s) => e.medidas[s.medida])
  const com = dados.equipamentos.filter(temLeitura)
  const sem = dados.equipamentos.filter((e) => !temLeitura(e))
  return (
    <div className="space-y-4">
      {com.length > 0 && <Legenda series={series} comFalha={series === RESPOSTA} />}
      <ul className="grid gap-x-6 gap-y-5 md:grid-cols-2 xl:grid-cols-3">
        {com.map(({ equipamento, medidas }) => (
          <li key={equipamento.id} className="min-w-0">
            <div className="mb-1 flex items-baseline justify-between gap-3">
              <h3 className="truncate text-sm font-semibold" title={equipamento.nome}>
                {equipamento.nome}
              </h3>
              <span className="num shrink-0 text-body-sm text-muted-foreground">
                {series
                  .filter((s) => medidas[s.medida])
                  .map((s) => formatarMedida(s.medida, ultimoValor(medidas[s.medida])))
                  .join(' e ')}
              </span>
            </div>
            <GraficoSeries
              nome={equipamento.nome}
              momentos={dados.momentos}
              passoMinutos={dados.passo_minutos}
              medidas={medidas}
              series={series}
              maximo={maximo}
              sincronia={sincronia}
            />
          </li>
        ))}
      </ul>
      {sem.length > 0 && (
        <p className="text-body-sm text-muted-foreground">
          Sem leitura neste período: {sem.map((e) => e.equipamento.nome).join(', ')}.
        </p>
      )}
      {desde && (
        <p className="text-body-sm text-muted-foreground">
          O Zabbix tem dados desde {rotuloMomento(desde, dados.passo_minutos)}. O gráfico se completa com o passar dos dias.
        </p>
      )}
    </div>
  )
}
