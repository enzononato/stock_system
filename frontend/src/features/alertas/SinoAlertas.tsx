import { Bell } from 'lucide-react'
import { Link } from 'react-router-dom'
import { useAuth } from '@/contexts/AuthContext'
import { ENDERECO_ALERTAS, useAlertas } from './alertas'

/** Quantos alertas há agora, visível de qualquer tela da TI. */
export function SinoAlertas() {
  const { hasRole } = useAuth()
  const daTi = hasRole('Gestor', 'Técnico')
  const { data } = useAlertas(daTi)
  if (!daTi) return null
  const total = data?.alertas.length ?? 0
  const critico = data?.alertas.some((a) => a.gravidade === 'critico')
  const texto = total === 0 ? 'Nenhum alerta agora' : total === 1 ? '1 alerta agora' : `${total} alertas agora`
  return (
    <Link
      to={ENDERECO_ALERTAS}
      aria-label={texto}
      title={texto}
      className="relative grid size-9 shrink-0 place-items-center rounded text-muted-foreground hover:bg-surface-alt hover:text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
    >
      <Bell size={16} aria-hidden="true" />
      {total > 0 && (
        <span
          aria-hidden="true"
          className="num absolute right-0 top-0 grid h-4 min-w-4 place-items-center rounded-full px-1 text-[10px] font-bold leading-none text-surface"
          style={{ backgroundColor: critico ? 'var(--status-danger)' : 'var(--status-maintenance)' }}
        >
          {total > 99 ? '99+' : total}
        </span>
      )}
    </Link>
  )
}
