import { useState } from 'react'
import { keepPreviousData, useQuery, type QueryKey } from '@tanstack/react-query'
import { Activity } from 'lucide-react'
import type { Historico as DadosHistorico } from '@/api/sites'
import { Button } from '@/components/ui/button'
import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { ErrorState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { formatarPct } from '@/features/sites/sites'
import type { StatusTone } from '@/lib/status'
import { cn } from '@/lib/utils'
import { GraficoSeries, Legenda } from './GraficoSeries'
import { ListaQuedas } from './ListaQuedas'
import { SeletorPeriodo } from './SeletorPeriodo'
import { LATENCIA, rotuloMomento } from './graficos'
import { corDaDisponibilidade } from './links'
import { formatarResposta } from './monitoramento'

interface HistoricoProps<P extends string> {
  /** Nome completo, para o leitor de tela. */
  nome: string
  titulo: string
  situacao: { texto: string; tom: StatusTone }
  endereco: string | null
  /** O que se mede: "Latência" nos links, "Resposta" nos sites. */
  medida: string
  periodos: { valor: P; rotulo: string }[]
  periodoInicial: P
  chave: QueryKey
  ler: (periodo: P) => Promise<DadosHistorico & { perda_pct?: number | null }>
  /** Aviso de que o período não está completo. */
  comecouEm: (quando: string) => string
}

/** Botão que abre o histórico de um site ou de um link de internet. */
export function BotaoHistorico<P extends string>({ className, ...historico }: HistoricoProps<P> & { className?: string }) {
  const [aberto, setAberto] = useState(false)
  return (
    <>
      <Button
        type="button"
        variant="outline"
        size="sm"
        className={className}
        aria-label={`Histórico de ${historico.nome}`}
        onClick={() => setAberto(true)}
      >
        <Activity aria-hidden="true" />
        Histórico
      </Button>
      <Dialog open={aberto} onOpenChange={setAberto}>
        <DialogContent className="max-w-xl">
          <Historico {...historico} />
        </DialogContent>
      </Dialog>
    </>
  )
}

function Historico<P extends string>(props: HistoricoProps<P>) {
  const { nome, titulo, situacao, endereco, medida, periodos, periodoInicial, chave, ler, comecouEm } = props
  const [periodo, setPeriodo] = useState<P>(periodoInicial)
  const consulta = useQuery({
    queryKey: [...chave, 'historico', periodo],
    queryFn: () => ler(periodo),
    placeholderData: keepPreviousData,
    refetchInterval: 60_000,
    retry: false,
  })
  return (
    <>
      <DialogHeader className="pr-8">
        <DialogTitle>{titulo}</DialogTitle>
        <DialogDescription className="flex min-w-0 flex-wrap items-center justify-center gap-2 sm:justify-start">
          <StatusPill status={situacao.texto} tone={situacao.tom} />
          <span className="num min-w-0 break-all">{endereco}</span>
        </DialogDescription>
      </DialogHeader>
      <div>
        <SeletorPeriodo opcoes={periodos} valor={periodo} onChange={setPeriodo} />
      </div>
      {consulta.data ? (
        <Numeros key={periodo} dados={consulta.data} nome={nome} medida={medida} comecouEm={comecouEm} atualizando={consulta.isPlaceholderData} />
      ) : consulta.isLoading ? (
        <p className="py-16 text-center text-body-sm text-muted-foreground">Lendo o histórico...</p>
      ) : (
        <ErrorState error={consulta.error} title="Não foi possível ler o histórico" onRetry={() => consulta.refetch()} className="py-8" />
      )}
    </>
  )
}

interface NumerosProps extends Pick<HistoricoProps<string>, 'nome' | 'medida' | 'comecouEm'> {
  dados: DadosHistorico & { perda_pct?: number | null }
  atualizando: boolean
}

function Numeros({ dados, nome, medida, comecouEm, atualizando }: NumerosProps) {
  const { serie, passo_minutos, disponibilidade_pct, perda_pct, media_ms, menor_ms, maior_ms, leituras_desde, quedas } = dados
  const comFalha = serie.some((p) => p.falhas > 0)
  const comLeitura = serie.some((p) => p.visitas > 0)
  return (
    <div className={cn('min-w-0 space-y-4', atualizando && 'opacity-60')}>
      <dl className="grid grid-cols-2 gap-3 sm:grid-cols-6">
        <Numero rotulo="Disponibilidade" valor={formatarPct(disponibilidade_pct)} cor={corDaDisponibilidade(disponibilidade_pct)} className="sm:col-span-3" />
        {perda_pct === undefined ? (
          <Numero rotulo="Quedas" valor={comLeitura ? String(quedas.length) : '—'} className="sm:col-span-3" />
        ) : (
          <Numero
            rotulo="Perda de testes"
            valor={formatarPct(perda_pct)}
            cor={corDaDisponibilidade(perda_pct === null ? null : 100 - perda_pct)}
            className="sm:col-span-3"
          />
        )}
        <Numero rotulo={`${medida} média`} valor={formatarResposta(media_ms)} className="col-span-2" />
        <Numero rotulo="Menor" valor={formatarResposta(menor_ms)} className="sm:col-span-2" />
        <Numero rotulo="Maior" valor={formatarResposta(maior_ms)} className="sm:col-span-2" />
      </dl>
      <div className="space-y-3 rounded-md border border-border p-3 sm:p-4">
        <div className="flex flex-wrap items-center justify-between gap-x-4 gap-y-1">
          <h3 className="text-sm font-semibold">{medida}</h3>
          <Legenda series={LATENCIA} comFalha={comFalha} />
        </div>
        <GraficoSeries
          nome={nome}
          momentos={serie.map((p) => p.inicio)}
          passoMinutos={passo_minutos}
          medidas={{
            resposta_ms: serie.map((p) => p.tempo_ms),
            pico_ms: serie.map((p) => p.pico_ms),
            sem_resposta_pct: serie.map((p) => (p.visitas ? (100 * p.falhas) / p.visitas : null)),
          }}
          series={LATENCIA}
          altura="h-52"
        />
      </div>
      {comLeitura && <ListaQuedas quedas={quedas} />}
      {leituras_desde && (
        <p className="text-body-sm text-muted-foreground">{comecouEm(rotuloMomento(leituras_desde, passo_minutos, true))}</p>
      )}
    </div>
  )
}

function Numero({ rotulo, valor, cor, className }: { rotulo: string; valor: string; cor?: string; className?: string }) {
  return (
    <div className={cn('rounded-md border border-border px-3 py-2.5', className)}>
      <dt className="text-caption text-muted-foreground">{rotulo}</dt>
      <dd className="num text-heading-lg font-semibold tracking-tight" style={{ color: cor }}>
        {valor}
      </dd>
    </div>
  )
}
