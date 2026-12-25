import { useMemo } from 'react'
import { useQuery } from '@tanstack/react-query'
import { Bar, BarChart, CartesianGrid, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts'
import { getLoansChart } from '@/api/reports'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { useTheme } from '@/lib/theme'

const DIAS = 15

/** O recharts recebe cor por prop, não por classe: lê o valor do token no tema atual. */
function cor(token: string): string {
  return typeof window === 'undefined' ? '' : getComputedStyle(document.documentElement).getPropertyValue(token).trim()
}

/** Empréstimos e devoluções por dia, dos últimos 15 dias do mês até hoje. */
export function Movimentacao() {
  // Assina o tema para redesenhar com as cores certas quando ele muda.
  useTheme()
  const hoje = new Date()
  const ano = hoje.getFullYear()
  const mes = hoje.getMonth() + 1
  const dia = hoje.getDate()
  const { data, isLoading, isError, error, refetch } = useQuery({
    queryKey: ['painel', 'movimentacao', ano, mes],
    queryFn: () => getLoansChart(ano, mes),
  })

  const pontos = useMemo(() => {
    const dias = data?.days ?? []
    return dias
      .map((d, i) => ({ dia: String(d), Empréstimos: data?.values?.[i] ?? 0, Devoluções: data?.values2?.[i] ?? 0 }))
      // O servidor devolve o mês inteiro; dia que ainda não chegou não é dia parado.
      .filter((p) => Number(p.dia) <= dia)
      .slice(-DIAS)
  }, [data, dia])

  if (isLoading) return <LoadingState label="Carregando gráfico..." />
  if (isError) return <ErrorState error={error} onRetry={() => refetch()} className="py-8" />
  if (pontos.every((p) => p.Empréstimos + p.Devoluções === 0)) {
    return <p className="py-6 text-center text-body-sm text-muted-foreground">Nenhum empréstimo ou devolução nos últimos dias.</p>
  }

  const eixo = { fontSize: 12, fill: cor('--text-secondary') }
  return (
    <div className="space-y-3">
      <div className="flex gap-4 text-body-sm">
        {[
          ['Empréstimos', '--serie-1'],
          ['Devoluções', '--serie-2'],
        ].map(([nome, token]) => (
          <span key={nome} className="flex items-center gap-1.5">
            <span className="size-2.5 rounded-[2px]" style={{ backgroundColor: `var(${token})` }} aria-hidden="true" />
            {nome}
          </span>
        ))}
      </div>
      <div className="h-56 w-full">
        <ResponsiveContainer width="100%" height="100%">
          <BarChart data={pontos} margin={{ top: 4, right: 4, left: -28, bottom: 0 }} barGap={2} barCategoryGap="28%">
            <CartesianGrid stroke={cor('--border')} vertical={false} />
            <XAxis dataKey="dia" tick={eixo} axisLine={false} tickLine={false} />
            <YAxis allowDecimals={false} tick={eixo} axisLine={false} tickLine={false} />
            <Tooltip
              cursor={{ fill: cor('--surface-alt') }}
              labelFormatter={(d) => `Dia ${d}`}
              contentStyle={{
                backgroundColor: cor('--surface'), borderColor: cor('--border'), borderRadius: 6, fontSize: 13, color: cor('--text-primary'),
              }}
              itemStyle={{ color: cor('--text-primary') }}
            />
            <Bar dataKey="Empréstimos" fill={cor('--serie-1')} radius={[4, 4, 0, 0]} maxBarSize={18} />
            <Bar dataKey="Devoluções" fill={cor('--serie-2')} radius={[4, 4, 0, 0]} maxBarSize={18} />
          </BarChart>
        </ResponsiveContainer>
      </div>
    </div>
  )
}
