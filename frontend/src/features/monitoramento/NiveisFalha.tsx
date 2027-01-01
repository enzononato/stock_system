import { useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { Pencil, Plus, Trash2 } from 'lucide-react'
import { apagarNivel, listarNiveis, type NivelFalha } from '@/api/zabbix'
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from '@/components/ui/alert-dialog'
import { Button } from '@/components/ui/button'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import { NivelFormDialog } from './NivelFormDialog'
import { CHAVE_NIVEIS, GRAVIDADES } from './monitoramento'

/** Níveis de falha da empresa; só o Gestor altera. */
export function NiveisFalha({ podeEditar }: { podeEditar: boolean }) {
  const queryClient = useQueryClient()
  const [formAberto, setFormAberto] = useState(false)
  const [editando, setEditando] = useState<NivelFalha | null>(null)
  const [apagando, setApagando] = useState<NivelFalha | null>(null)
  const { data: niveis = [], isLoading, isError, error, refetch } = useQuery({
    queryKey: CHAVE_NIVEIS,
    queryFn: listarNiveis,
  })
  const apagar = useMutation({
    mutationFn: (id: number) => apagarNivel(id),
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ['zabbix'] })
      toast('Nível apagado.')
    },
    onError: (err: unknown) => toast(getErrorMessage(err, 'Erro ao apagar o nível.'), 'error'),
  })

  function abrir(nivel: NivelFalha | null) {
    setEditando(nivel)
    setFormAberto(true)
  }

  if (isLoading) return <LoadingState label="Carregando níveis..." />
  if (isError) return <ErrorState error={error} onRetry={() => refetch()} />

  const cabecalhos = ['Nível', 'Gravidade no Zabbix', 'O que fazer', ...(podeEditar ? ['Ações'] : [])]
  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <p className="text-body-sm text-muted-foreground">
          O nível dá nome, cor e orientação às gravidades que o Zabbix usa.
        </p>
        {podeEditar && (
          <Button size="sm" onClick={() => abrir(null)}>
            <Plus aria-hidden="true" />
            Novo nível
          </Button>
        )}
      </div>
      {niveis.length === 0 ? (
        <EmptyState title="Nenhum nível cadastrado" description="Sem níveis, os problemas aparecem como “Sem nível”." />
      ) : (
        <div className="relative surface-panel overflow-x-auto">
          <table className="w-full text-sm">
            <thead className="border-b border-border bg-surface-alt">
              <tr>
                {cabecalhos.map((c) => (
                  <th key={c} className="whitespace-nowrap px-4 py-2.5 text-left text-caption text-muted-foreground">
                    {c}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {niveis.map((n, i) => {
                // A lista vem do mais grave ao mais leve: o nível vai até logo abaixo do anterior.
                const ate = i === 0 ? 5 : niveis[i - 1].severidade_min - 1
                return (
                  <tr key={n.id} className="border-b border-border last:border-0">
                    <td className="px-4 py-2.5">
                      <StatusPill status={n.nome} tone={n.tom} />
                    </td>
                    <td className="whitespace-nowrap px-4 py-2.5 text-body-sm">
                      {ate === n.severidade_min
                        ? GRAVIDADES[ate]
                        : `${GRAVIDADES[n.severidade_min]} a ${GRAVIDADES[ate]}`}
                    </td>
                    <td className="px-4 py-2.5 text-body-sm text-muted-foreground">{n.descricao || '—'}</td>
                    {podeEditar && (
                      <td className="whitespace-nowrap px-4 py-2.5">
                        <Button size="sm" variant="ghost" aria-label={`Editar ${n.nome}`} onClick={() => abrir(n)}>
                          <Pencil size={14} />
                          Editar
                        </Button>
                        <Button size="sm" variant="ghost" aria-label={`Apagar ${n.nome}`} onClick={() => setApagando(n)}>
                          <Trash2 size={14} />
                          Apagar
                        </Button>
                      </td>
                    )}
                  </tr>
                )
              })}
            </tbody>
          </table>
        </div>
      )}

      <NivelFormDialog open={formAberto} onOpenChange={setFormAberto} nivel={editando} />
      <AlertDialog open={apagando !== null} onOpenChange={(aberto) => !aberto && setApagando(null)}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Apagar este nível?</AlertDialogTitle>
            <AlertDialogDescription>
              Os problemas dele passam para o nível logo abaixo. Nada muda no Zabbix.
            </AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Cancelar</AlertDialogCancel>
            <AlertDialogAction onClick={() => apagando && apagar.mutate(apagando.id)}>Apagar</AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </div>
  )
}
