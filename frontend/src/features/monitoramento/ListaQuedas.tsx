import { useState } from 'react'
import type { Queda } from '@/api/sites'
import { Button } from '@/components/ui/button'
import { formatarDuracao } from '@/lib/format'
import { rotuloMomento } from './graficos'

const VISIVEIS = 5

/** Quando caiu, por quanto tempo e por quê, dentro do histórico de um site ou link. */
export function ListaQuedas({ quedas }: { quedas: Queda[] }) {
  const [todas, setTodas] = useState(false)
  return (
    <section aria-label="Quedas no período" className="space-y-2">
      <h3 className="text-sm font-semibold">Quedas no período</h3>
      {quedas.length === 0 ? (
        <p className="text-body-sm text-muted-foreground">Nenhuma. Uma falha sozinha, de um minuto, não conta como queda.</p>
      ) : (
        <ul className="divide-y divide-border rounded-md border border-border">
          {(todas ? quedas : quedas.slice(0, VISIVEIS)).map((q) => (
            <li key={q.inicio} className="flex items-baseline justify-between gap-4 px-3 py-2 text-body-sm">
              <span className="min-w-0">
                <span className="num font-medium">{rotuloMomento(q.inicio, 1, true)}</span>
                {q.motivo && <span className="block text-muted-foreground">{q.motivo}</span>}
              </span>
              <span className="num shrink-0 font-semibold" style={{ color: q.fim ? undefined : 'var(--status-danger)' }}>
                {q.fim ? formatarDuracao(q.minutos / 60) : `fora há ${formatarDuracao(q.minutos / 60)}`}
              </span>
            </li>
          ))}
        </ul>
      )}
      {!todas && quedas.length > VISIVEIS && (
        <Button type="button" variant="outline" size="sm" onClick={() => setTodas(true)}>
          Ver as {quedas.length} quedas
        </Button>
      )}
    </section>
  )
}
