import { useState } from 'react'
import { useQuery } from '@tanstack/react-query'
import { Plus } from 'lucide-react'
import { listarChamados } from '@/api/chamados'
import { Button } from '@/components/ui/button'
import { ListaChamados } from './ListaChamados'
import { NovoChamadoDialog } from './NovoChamadoDialog'
import { CHAVE_CHAMADOS } from './rotulos'

const LIMITE = 50

type Props =
  | { colaboradorId: number; item?: undefined; vazio: string }
  | { item: { id: number; descricao: string }; colaboradorId?: undefined; vazio: string }

/** Aba com todos os chamados de uma pessoa ou de um equipamento, abertos e encerrados. */
export function ChamadosDe({ colaboradorId, item, vazio }: Props) {
  const [novo, setNovo] = useState(false)
  const filtros = { situacao: 'todos' as const, colaborador_id: colaboradorId, item_id: item?.id, limit: LIMITE }
  const { data, isLoading, isError } = useQuery({
    queryKey: [...CHAVE_CHAMADOS, 'lista', filtros],
    queryFn: () => listarChamados(filtros),
  })

  return (
    <div className="space-y-3">
      <div className="flex justify-end">
        <Button size="sm" onClick={() => setNovo(true)}>
          <Plus aria-hidden="true" />
          Abrir chamado
        </Button>
      </div>
      {isLoading ? (
        <p className="text-sm text-muted-foreground">Carregando chamados...</p>
      ) : isError || !data ? (
        <p className="text-sm text-muted-foreground">Não foi possível carregar os chamados.</p>
      ) : data.total === 0 ? (
        <p className="text-sm text-muted-foreground">{vazio}</p>
      ) : (
        <>
          <div className="overflow-hidden rounded-lg border border-border">
            <ListaChamados chamados={data.items} />
          </div>
          {data.total > LIMITE && (
            <p className="text-body-sm text-muted-foreground">Mostrando os {LIMITE} mais recentes de {data.total}.</p>
          )}
        </>
      )}
      <NovoChamadoDialog open={novo} onOpenChange={setNovo} colaboradorId={colaboradorId} item={item} />
    </div>
  )
}
