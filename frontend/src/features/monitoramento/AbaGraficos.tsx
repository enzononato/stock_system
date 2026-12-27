import { useState } from 'react'
import { keepPreviousData, useQuery } from '@tanstack/react-query'
import { useSearchParams } from 'react-router-dom'
import { getGraficos, type Graficos, type Periodo } from '@/api/zabbix'
import { Quadro } from '@/components/ui/Quadro'
import { ErrorState } from '@/components/ui/StateBlocks'
import { limiteDe, useLimites } from '@/features/alertas/alertas'
import { cn } from '@/lib/utils'
import { GradeLinks } from './GradeLinks'
import { GraficoSeries, Legenda } from './GraficoSeries'
import { MaisQuedas, QuedasPorDia } from './MaisQuedas'
import { SeletorPeriodo } from './SeletorPeriodo'
import {
  PERIODOS,
  TRAFEGO,
  USO,
  formatarMedida,
  rotuloMomento,
  semVazioInicial,
  ultimoValor,
  type Serie,
} from './graficos'
import { doPeriodo } from './links'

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
      <SeletorPeriodo opcoes={PERIODOS} valor={periodo} onChange={mudarPeriodo} />

      <QuadroDoGrupo
        titulo="Links de internet"
        descricao="Latência. O fundo vermelho marca quando faltou resposta."
        grupo="links"
        periodo={periodo}
      >
        {(dados) => <GradeLinks links={doPeriodo(dados)} />}
      </QuadroDoGrupo>

      <QuadroDoGrupo
        titulo="Servidores e máquinas virtuais"
        grupo="servidores"
        periodo={periodo}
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
                  'rounded px-2.5 py-1 text-sm focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
                  rede === o.valor ? 'bg-brand-soft font-semibold' : 'text-muted-foreground hover:bg-surface-alt'
                )}
              >
                {o.texto}
              </button>
            ))}
          </div>
        }
      >
        {(dados) => <GradeServidores dados={dados} series={series} maximo={rede ? undefined : 100} />}
      </QuadroDoGrupo>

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
  descricao?: string
  grupo: 'servidores' | 'links'
  periodo: Periodo
  acao?: React.ReactNode
  children: (dados: Graficos) => React.ReactNode
}

function QuadroDoGrupo({ titulo, descricao, grupo, periodo, acao, children }: QuadroDoGrupoProps) {
  const consulta = useQuery({
    queryKey: ['zabbix', 'graficos', grupo, periodo],
    queryFn: () => getGraficos(grupo, periodo),
    placeholderData: keepPreviousData,
    refetchInterval: 60_000,
    retry: false,
  })
  const lido = consulta.data && semVazioInicial(consulta.data)
  return (
    <Quadro titulo={titulo} descricao={descricao} acao={acao}>
      {lido ? (
        <div className={cn('space-y-4', consulta.isPlaceholderData && 'opacity-60')}>
          {children(lido.dados)}
          {lido.desde && (
            <p className="text-body-sm text-muted-foreground">
              O Zabbix tem dados desde {rotuloMomento(lido.desde, lido.dados.passo_minutos)}. O gráfico se completa com o passar dos dias.
            </p>
          )}
        </div>
      ) : consulta.isLoading ? (
        <p className="py-8 text-center text-body-sm text-muted-foreground">Lendo o Zabbix...</p>
      ) : (
        <ErrorState error={consulta.error} title="Não foi possível ler o Zabbix" onRetry={() => consulta.refetch()} className="py-8" />
      )}
    </Quadro>
  )
}

function GradeServidores({ dados, series, maximo }: { dados: Graficos; series: Serie[]; maximo?: number }) {
  const { data: limites } = useLimites()
  const lidos = dados.equipamentos.map((e) => ({
    ...e,
    temLeitura: series.some((s) => e.medidas[s.medida]),
    // Processador e memória com o mesmo limite dividem a mesma linha.
    limites: [
      ...new Set(
        (['processador', 'memoria'] as const)
          .filter(() => series === USO)
          .map((medida) => limiteDe(limites, medida, e.equipamento.id))
          .filter((v): v is number => v !== null)
      ),
    ],
  }))
  const com = lidos.filter((e) => e.temLeitura)
  const sem = lidos.filter((e) => !e.temLeitura)
  return (
    <>
      {com.length > 0 && <Legenda series={series} comLimite={com.some((e) => e.limites.length > 0)} />}
      <ul className="grid gap-x-6 gap-y-5 md:grid-cols-2 xl:grid-cols-3">
        {com.map(({ equipamento, medidas, limites: linhas }) => (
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
              sincronia="servidores"
              limites={linhas}
            />
          </li>
        ))}
      </ul>
      {sem.length > 0 && (
        <p className="text-body-sm text-muted-foreground">
          Sem leitura neste período: {sem.map((e) => e.equipamento.nome).join(', ')}.
        </p>
      )}
    </>
  )
}
