import type { PontoHistorico } from '@/api/sites'
import { estadoPonto, type EstadoPonto } from '@/features/sites/sites'
import { cn } from '@/lib/utils'

const COR: Record<EstadoPonto, string> = {
  vazio: 'var(--border)',
  certo: 'var(--serie-1)',
  parcial: 'var(--status-maintenance)',
  falha: 'var(--status-danger)',
}

function textoPonto(p: PontoHistorico): string {
  const hora = new Date(p.inicio).toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })
  if (p.visitas === 0) return `${hora}: sem leitura`
  const tempo = p.tempo_ms === null ? '' : `, ${Math.round(p.tempo_ms)} ms`
  return p.falhas === 0 ? `${hora}: respondeu${tempo}` : `${hora}: ${p.falhas} de ${p.visitas} sem resposta${tempo}`
}

/**
 * Últimas 24 horas numa faixa: a altura é o tempo de resposta e a cor diz se houve falha.
 * Falha total ocupa a altura toda, para aparecer mesmo de longe.
 */
export function FaixaHistorico({ serie, nome, className }: { serie: PontoHistorico[]; nome: string; className?: string }) {
  const maior = Math.max(1, ...serie.map((p) => p.tempo_ms ?? 0))
  const comLeitura = serie.filter((p) => p.visitas > 0)
  const comFalha = comLeitura.filter((p) => p.falhas > 0).length
  const resumo =
    comLeitura.length === 0
      ? 'sem leituras'
      : comFalha === 0
        ? 'sem falhas'
        : `falha em ${comFalha} de ${comLeitura.length} períodos`
  return (
    <div role="img" aria-label={`Últimas 24 horas de ${nome}: ${resumo}`} className={cn('flex h-9 items-end gap-px', className)}>
      {serie.map((p) => {
        const estado = estadoPonto(p)
        const altura = estado === 'falha' ? 100 : estado === 'vazio' ? 8 : 18 + 82 * ((p.tempo_ms ?? 0) / maior)
        return (
          // A coluna inteira recebe o mouse, não só a barra.
          <span key={p.inicio} title={textoPonto(p)} className="flex h-full min-w-0 flex-1 items-end">
            <span className="w-full rounded-t-[1px]" style={{ height: `${altura}%`, backgroundColor: COR[estado] }} />
          </span>
        )
      })}
    </div>
  )
}
