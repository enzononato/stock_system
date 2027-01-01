import { useId, useMemo, useState } from 'react'
import {
  Area,
  CartesianGrid,
  ComposedChart,
  Line,
  ReferenceArea,
  ReferenceLine,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts'
import type { Medida } from '@/api/zabbix'
import { corDoToken, useTheme } from '@/lib/theme'
import { cn } from '@/lib/utils'
import { formatarMedida, inicioDosDias, rotuloMomento, trechosSemResposta, ultimoValor, type Serie } from './graficos'

interface Props {
  /** De quem é o gráfico, para o leitor de tela. */
  nome: string
  momentos: string[]
  passoMinutos: number
  medidas: Partial<Record<Medida, (number | null)[]>>
  series: Serie[]
  /** Topo fixo do eixo (100 nas porcentagens); sem ele, o eixo acompanha os valores. */
  maximo?: number
  /** Gráficos com o mesmo nome mostram o mesmo instante juntos ao passar o mouse. */
  sincronia?: string
  /** Limites cadastrados, marcados com linha tracejada. */
  limites?: number[]
  /** Pinta de leve embaixo da linha: bom quando há uma medida só. */
  preenchido?: boolean
  altura?: string
}

/** Uma ou duas medidas de mesma unidade ao longo do tempo. O fundo vermelho marca falta de resposta. */
export function GraficoSeries({
  nome,
  momentos,
  passoMinutos,
  medidas,
  series,
  maximo,
  sincronia,
  limites = [],
  preenchido,
  altura = 'h-36',
}: Props) {
  // Assina o tema para redesenhar com as cores certas quando ele muda.
  useTheme()
  // Os gráficos sincronizados mostram a linha do instante; a caixa com os valores, só o que está sob o mouse.
  const [comMouse, setComMouse] = useState(false)
  // Os dois-pontos do useId não valem dentro de url(#...).
  const degrade = useId().replace(/:/g, '')
  const presentes = series.filter((s) => medidas[s.medida])
  const falhas = medidas.sem_resposta_pct
  const pontos = useMemo(
    () =>
      momentos.map((_, i) => ({
        i,
        falha: falhas?.[i] ?? null,
        ...Object.fromEntries(series.map((s) => [s.medida, medidas[s.medida]?.[i] ?? null])),
      })),
    [momentos, medidas, series, falhas]
  )
  const eixo = { fontSize: 11, fill: corDoToken('--text-secondary') }
  const resumo = presentes.map((s) => `${s.nome} ${formatarMedida(s.medida, ultimoValor(medidas[s.medida]))}`).join(', ')
  const quedas = trechosSemResposta(falhas)

  return (
    <div
      role="img"
      aria-label={`${nome}: ${resumo || 'sem leitura'}${quedas.length ? `, ${quedas.length} trecho(s) com falta de resposta` : ''}`}
      className={cn('w-full', altura)}
      onMouseEnter={() => setComMouse(true)}
      onMouseLeave={() => setComMouse(false)}
    >
      <ResponsiveContainer width="100%" height="100%">
        <ComposedChart data={pontos} syncId={sincronia} margin={{ top: 6, right: 6, left: 0, bottom: 0 }}>
          {preenchido && (
            <defs>
              {presentes.map((s) => (
                <linearGradient key={s.medida} id={`${degrade}-${s.medida}`} x1="0" y1="0" x2="0" y2="1">
                  <stop offset="0%" stopColor={corDoToken(s.cor)} stopOpacity={0.28} />
                  <stop offset="100%" stopColor={corDoToken(s.cor)} stopOpacity={0.03} />
                </linearGradient>
              ))}
            </defs>
          )}
          <CartesianGrid stroke={corDoToken('--border')} vertical={false} />
          {quedas.map(({ de, ate, pct }) => (
            <ReferenceArea
              key={de}
              x1={de - 0.5}
              x2={ate + 0.5}
              fill={corDoToken('--status-danger')}
              fillOpacity={0.08 + (0.24 * pct) / 100}
              ifOverflow="hidden"
            />
          ))}
          <XAxis
            dataKey="i"
            type="number"
            domain={[0, Math.max(1, momentos.length - 1)]}
            tickFormatter={(i: number) => (momentos[i] ? rotuloMomento(momentos[i], passoMinutos) : '')}
            ticks={passoMinutos >= 60 ? inicioDosDias(momentos) : undefined}
            tick={eixo}
            axisLine={false}
            tickLine={false}
            minTickGap={passoMinutos >= 60 ? 4 : 36}
            allowDecimals={false}
          />
          <YAxis
            domain={[0, maximo ?? 'auto']}
            width={34}
            tickCount={3}
            tickFormatter={(v: number) => v.toLocaleString('pt-BR')}
            tick={eixo}
            axisLine={false}
            tickLine={false}
          />
          <Tooltip
            isAnimationActive={false}
            cursor={{ stroke: corDoToken('--text-secondary'), strokeWidth: 1 }}
            content={({ active, payload }) => {
              const i = payload?.[0]?.payload?.i as number | undefined
              if (!active || !comMouse || i === undefined) return null
              return (
                <div className="rounded-md border border-border bg-surface px-3 py-2 text-xs shadow-md">
                  <p className="mb-1 text-muted-foreground">{rotuloMomento(momentos[i], passoMinutos, true)}</p>
                  {presentes.map((s) => (
                    <p key={s.medida} className="flex items-center gap-2">
                      <span className="h-0.5 w-3 rounded-full" style={{ backgroundColor: `var(${s.cor})` }} />
                      <span className="num font-semibold">{formatarMedida(s.medida, medidas[s.medida]?.[i] ?? null)}</span>
                      <span className="text-muted-foreground">{s.nome}</span>
                    </p>
                  ))}
                  {!!falhas?.[i] && <p className="mt-1">{formatarMedida('sem_resposta_pct', falhas[i])} sem resposta</p>}
                </div>
              )
            }}
          />
          {limites.map((valor) => (
            <ReferenceLine
              key={valor}
              y={valor}
              stroke={corDoToken('--status-danger')}
              strokeDasharray="4 4"
              ifOverflow="extendDomain"
            />
          ))}
          {preenchido &&
            presentes.map((s) => (
              <Area
                key={`area-${s.medida}`}
                dataKey={s.medida}
                stroke="none"
                fill={`url(#${degrade}-${s.medida})`}
                activeDot={false}
                isAnimationActive={false}
                connectNulls={false}
              />
            ))}
          {presentes.map((s) => (
            <Line
              key={s.medida}
              dataKey={s.medida}
              name={s.nome}
              stroke={corDoToken(s.cor)}
              strokeWidth={2}
              // Leitura sozinha entre dois buracos não forma linha: sem o ponto, ela sumiria.
              dot={pontos.filter((p) => (p as Record<string, unknown>)[s.medida] !== null).length < 3 ? { r: 3 } : false}
              activeDot={{ r: 4, stroke: corDoToken('--surface'), strokeWidth: 2 }}
              isAnimationActive={false}
              connectNulls={false}
            />
          ))}
        </ComposedChart>
      </ResponsiveContainer>
    </div>
  )
}

export function Legenda({ series, comFalha, comLimite }: { series: Serie[]; comFalha?: boolean; comLimite?: boolean }) {
  return (
    <div className="flex flex-wrap gap-x-4 gap-y-1 text-body-sm">
      {series.map((s) => (
        <span key={s.medida} className="flex items-center gap-1.5">
          <span aria-hidden="true" className="h-0.5 w-4 rounded-full" style={{ backgroundColor: `var(${s.cor})` }} />
          {s.nome}
        </span>
      ))}
      {comFalha && (
        <span className="flex items-center gap-1.5">
          <span aria-hidden="true" className="h-3 w-4 rounded-[2px] opacity-30" style={{ backgroundColor: 'var(--status-danger)' }} />
          Sem resposta
        </span>
      )}
      {comLimite && (
        <span className="flex items-center gap-1.5">
          <span aria-hidden="true" className="w-4 border-t border-dashed" style={{ borderColor: 'var(--status-danger)' }} />
          Limite
        </span>
      )}
    </div>
  )
}
