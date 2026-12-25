import { Link } from 'react-router-dom'
import { EmptyState } from '@/components/ui/StateBlocks'
import { Button } from '@/components/ui/button'

export function PaginaNaoEncontrada() {
  return (
    <EmptyState
      title="Página não encontrada"
      description="O endereço não existe ou mudou. Use o menu ou a busca (Ctrl+K) para achar a tela."
      action={
        <Button asChild variant="outline" size="sm">
          <Link to="/">Ir para o Painel</Link>
        </Button>
      }
    />
  )
}
