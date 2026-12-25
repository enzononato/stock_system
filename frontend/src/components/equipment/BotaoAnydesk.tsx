import { MonitorUp } from 'lucide-react'
import { Button } from '@/components/ui/button'
import { useAuth } from '@/contexts/AuthContext'

/** Abre o AnyDesk deste computador já apontado para a máquina. Só Gestor e Técnico. */
export function BotaoAnydesk({ anydesk }: { anydesk: string | null | undefined }) {
  const { hasRole } = useAuth()
  // O AnyDesk mostra o número em grupos ("123 456 789"); o link só aceita o endereço sem espaços.
  const endereco = (anydesk ?? '').replace(/\s/g, '')
  if (!/^(\d{9,10}|[\w.-]+@[\w.-]+)$/.test(endereco) || !hasRole('Gestor', 'Técnico')) return null
  return (
    <Button asChild size="sm" variant="outline">
      <a href={`anydesk:${endereco}`} title="Precisa do AnyDesk instalado neste computador">
        <MonitorUp aria-hidden="true" />
        Acessar com AnyDesk
      </a>
    </Button>
  )
}
