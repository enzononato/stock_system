import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { devolverLinkALista, listarLinksForaDaLista, type LinkForaDaLista } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import { CHAVE_LINKS } from './links'

/** Links que a TI tirou da lista, com o botão para trazer de volta. Nenhum = não aparece nada. */
export function LinksForaDaLista() {
  const { data = [] } = useQuery({ queryKey: [...CHAVE_LINKS, 'fora-da-lista'], queryFn: listarLinksForaDaLista, retry: false })
  if (data.length === 0) return null
  return (
    <section aria-label="Fora da lista" className="mt-5 border-t border-border pt-4">
      <h3 className="text-sm font-semibold">Fora da lista</h3>
      <ul className="mt-2 space-y-2">
        {data.map((link) => (
          <Linha key={link.id} link={link} />
        ))}
      </ul>
    </section>
  )
}

function Linha({ link }: { link: LinkForaDaLista }) {
  const queryClient = useQueryClient()
  const devolver = useMutation({
    mutationFn: () => devolverLinkALista(link.id),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: ['zabbix'] })
      toast('Link de volta à lista.')
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível trazer o link de volta.'), 'error'),
  })
  return (
    <li className="flex flex-wrap items-center justify-between gap-x-4 gap-y-1 text-body-sm">
      <span className="min-w-0 break-words text-muted-foreground">{link.nome}</span>
      <Button
        type="button"
        variant="outline"
        size="sm"
        aria-label={`Trazer de volta ${link.nome}`}
        loading={devolver.isPending}
        onClick={() => devolver.mutate()}
      >
        Trazer de volta
      </Button>
    </li>
  )
}
