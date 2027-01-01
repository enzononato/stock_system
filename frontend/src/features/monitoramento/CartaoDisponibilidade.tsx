import type { ReactNode } from 'react'
import type { PontoHistorico } from '@/api/sites'
import { FaixaHistorico } from '@/components/ui/FaixaHistorico'
import { StatusPill } from '@/components/ui/StatusPill'
import { formatarPct } from '@/features/sites/sites'
import type { StatusTone } from '@/lib/status'
import { corDaDisponibilidade } from './links'

interface CartaoDisponibilidadeProps {
  /** Nome completo, para o leitor de tela e a dica. */
  nome: string
  titulo: string
  situacao: { texto: string; tom: StatusTone }
  detalhe: string
  /** Tempo de resposta da última leitura. */
  resposta: string
  serie: PontoHistorico[]
  frase: string
  disponibilidade: number | null
  children?: ReactNode
  acoes: ReactNode
}

/** Um site ou link de internet nas últimas 24 horas. */
export function CartaoDisponibilidade(props: CartaoDisponibilidadeProps) {
  const { nome, titulo, situacao, detalhe, resposta, serie, frase, disponibilidade, children, acoes } = props
  return (
    <li className="flex min-w-0 flex-col gap-3 rounded-md border border-border p-4">
      <div className="flex items-start justify-between gap-3">
        <div className="min-w-0" title={nome}>
          <h3 className="flex flex-wrap items-center gap-x-2 gap-y-1">
            <span className="min-w-0 break-words text-sm font-semibold">{titulo}</span>
            <StatusPill status={situacao.texto} tone={situacao.tom} />
          </h3>
          <p className="num truncate text-body-sm text-muted-foreground">{detalhe}</p>
        </div>
        <p className="num shrink-0 text-heading-lg font-semibold tracking-tight" title="Resposta agora">
          {resposta}
        </p>
      </div>
      <div className="space-y-1.5">
        <FaixaHistorico serie={serie} nome={nome} />
        <p className="flex flex-wrap justify-between gap-x-3 text-body-sm text-muted-foreground">
          <span>{frase}</span>
          <span className="num">
            <strong className="font-semibold" style={{ color: corDaDisponibilidade(disponibilidade) }}>
              {formatarPct(disponibilidade)}
            </strong>{' '}
            em 24 h
          </span>
        </p>
      </div>
      {children}
      <div className="mt-auto flex gap-2">{acoes}</div>
    </li>
  )
}
