import { useEffect } from 'react'
import { Navigate, Route, Routes } from 'react-router-dom'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { isAxiosError } from 'axios'
import { quemSou, sairDoPortal, setAoPerderEntrada, type PessoaPortal } from '@/api/portal'
import { Button } from '@/components/ui/button'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { toast } from '@/components/ui/toast'
import { CHAVE_EU, CHAVE_PORTAL } from '@/features/portal/chave'
import { Conversa } from '@/features/portal/Conversa'
import { EntradaPortal } from '@/features/portal/EntradaPortal'
import { MeusChamados } from '@/features/portal/MeusChamados'
import { NovoChamado } from '@/features/portal/NovoChamado'
import { getErrorMessage } from '@/lib/api-error'

/** Portal do colaborador: abre e acompanha os próprios chamados, sem conta no sistema. */
export default function PortalPage() {
  const queryClient = useQueryClient()
  const { data: pessoa, error, refetch } = useQuery({ queryKey: CHAVE_EU, queryFn: quemSou, retry: false, staleTime: Infinity })

  useEffect(() => {
    setAoPerderEntrada(() => queryClient.setQueryData(CHAVE_EU, null))
    return () => setAoPerderEntrada(null)
  }, [queryClient])

  /** Quem entra depois, no mesmo computador, não pode ver nem por um instante os chamados de quem saiu. */
  function trocarPessoa(nova: PessoaPortal | null) {
    queryClient.removeQueries({ queryKey: CHAVE_PORTAL, predicate: (q) => q.queryKey[1] !== CHAVE_EU[1] })
    queryClient.setQueryData(CHAVE_EU, nova)
  }
  const sair = useMutation({
    mutationFn: sairDoPortal,
    onSuccess: () => trocarPessoa(null),
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível sair. Tente de novo.'), 'error'),
  })

  return (
    <div className="min-h-[100dvh] bg-background text-foreground">
      <header className="border-b border-border bg-surface">
        <div className="mx-auto flex h-16 max-w-2xl items-center gap-3 px-4">
          <img src="/logo-revalle.jpg" alt="Revalle" className="size-9 rounded object-cover" />
          <span className="font-semibold">Ajuda da TI</span>
          {pessoa && (
            <Button variant="ghost" className="ml-auto" loading={sair.isPending} onClick={() => sair.mutate()}>
              Sair
            </Button>
          )}
        </div>
      </header>
      <main className={pessoa ? 'mx-auto max-w-2xl px-4 py-8' : 'mx-auto max-w-md px-4 py-12'}>
        {isAxiosError(error) && error.response?.status === 404 ? (
          <EmptyState title="Atendimento fechado" description={getErrorMessage(error)} />
        ) : error ? (
          <ErrorState error={error} onRetry={() => void refetch()} />
        ) : pessoa === undefined ? (
          <LoadingState />
        ) : pessoa === null ? (
          <EntradaPortal onEntrar={trocarPessoa} />
        ) : (
          <Routes>
            <Route index element={<MeusChamados pessoa={pessoa} />} />
            <Route path="novo" element={<NovoChamado pessoa={pessoa} />} />
            <Route path=":id" element={<Conversa />} />
            <Route path="*" element={<Navigate to="/ajuda" replace />} />
          </Routes>
        )}
      </main>
    </div>
  )
}
