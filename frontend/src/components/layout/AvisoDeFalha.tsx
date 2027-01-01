import { useCallback, useSyncExternalStore } from 'react'
import { useQueryClient } from '@tanstack/react-query'
import { RefreshCw, TriangleAlert } from 'lucide-react'
import { Button } from '@/components/ui/button'

/**
 * Aviso no topo quando uma consulta da tela falha. Vale para as consultas marcadas com
 * `meta: { avisarFalha: true }`: as que alimentam listas e seletores e que, sem o aviso,
 * mostrariam "nenhum registro" quando na verdade não carregaram.
 */
export function AvisoDeFalha() {
  const cache = useQueryClient().getQueryCache()
  const falhas = useCallback(
    () =>
      cache.findAll({
        type: 'active',
        predicate: (q) => q.state.status === 'error' && q.meta?.avisarFalha === true,
      }),
    [cache]
  )
  const total = useSyncExternalStore(
    useCallback((avisar) => cache.subscribe(avisar), [cache]),
    () => falhas().length
  )
  if (total === 0) return null
  return (
    <div
      role="alert"
      className="mb-4 flex flex-wrap items-center gap-3 rounded-md border border-border-strong bg-surface p-3 text-body-sm"
    >
      <TriangleAlert className="size-4 shrink-0 text-destructive" aria-hidden="true" />
      <p className="min-w-0 flex-1">Parte desta tela não carregou. O que aparece abaixo pode estar incompleto.</p>
      <Button size="sm" variant="outline" onClick={() => falhas().forEach((q) => void q.fetch())}>
        <RefreshCw aria-hidden="true" />
        Tentar novamente
      </Button>
    </div>
  )
}
