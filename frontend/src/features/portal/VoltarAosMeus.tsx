import { Link } from 'react-router-dom'
import { ArrowLeft } from 'lucide-react'

export function VoltarAosMeus() {
  return (
    <Link
      to="/ajuda"
      className="inline-flex min-h-9 items-center gap-1.5 rounded-sm text-sm font-semibold text-brand-text hover:underline focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
    >
      <ArrowLeft className="size-4" aria-hidden="true" />
      Meus chamados
    </Link>
  )
}
