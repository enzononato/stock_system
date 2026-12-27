import { useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { Send, X } from 'lucide-react'
import { listarDestinatarios, salvarDestinatarios, testarDestinatarios } from '@/api/alertas'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'

const CHAVE = ['alertas', 'destinatarios'] as const

/** Quem recebe os avisos por e-mail. Cada inclusão ou retirada já fica salva. */
export function DestinatariosAlertas({ podeEditar }: { podeEditar: boolean }) {
  const queryClient = useQueryClient()
  const [novo, setNovo] = useState('')
  const { data: emails, isError, error } = useQuery({ queryKey: CHAVE, queryFn: listarDestinatarios, retry: false })
  const salvar = useMutation({
    mutationFn: salvarDestinatarios,
    onSuccess: (salvos) => {
      queryClient.setQueryData(CHAVE, salvos)
      setNovo('')
    },
    onError: (err: unknown) => toast(getErrorMessage(err, 'Erro ao salvar os e-mails.'), 'error'),
  })
  const testar = useMutation({
    mutationFn: testarDestinatarios,
    onSuccess: () => toast('E-mail de teste enviado. Confira a caixa de entrada e o spam.'),
    onError: (err: unknown) => toast(getErrorMessage(err, 'Erro ao enviar o teste.'), 'error'),
  })

  if (!emails) return <p className="text-body-sm text-muted-foreground">{isError ? getErrorMessage(error) : 'Carregando...'}</p>
  return (
    <div className="space-y-4">
      {emails.length === 0 ? (
        <p className="text-body-sm text-muted-foreground">Ninguém recebe por enquanto. Os alertas aparecem só aqui no sistema.</p>
      ) : (
        <ul className="flex flex-wrap gap-2">
          {emails.map((email) => (
            <li key={email} className="flex min-w-0 items-center gap-1 rounded-full border border-border bg-surface-alt py-1 pl-3 pr-1 text-sm">
              <span className="truncate">{email}</span>
              {podeEditar ? (
                <button
                  type="button"
                  aria-label={`Tirar ${email}`}
                  disabled={salvar.isPending}
                  onClick={() => salvar.mutate(emails.filter((e) => e !== email))}
                  className="grid size-6 shrink-0 place-items-center rounded-full text-muted-foreground hover:text-destructive focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                >
                  <X size={14} aria-hidden="true" />
                </button>
              ) : (
                <span className="w-2" />
              )}
            </li>
          ))}
        </ul>
      )}
      {podeEditar && (
        <form
          noValidate
          className="flex flex-wrap items-end gap-2"
          onSubmit={(e) => {
            e.preventDefault()
            if (novo.trim()) salvar.mutate([...emails, novo.trim()])
          }}
        >
          <div className="flex min-w-52 flex-1 flex-col gap-1.5">
            <Label htmlFor="alerta-email">Novo e-mail</Label>
            <Input id="alerta-email" type="email" value={novo} onChange={(e) => setNovo(e.target.value)} placeholder="nome@revalle.com.br" />
          </div>
          <Button type="submit" variant="outline" loading={salvar.isPending}>
            Incluir
          </Button>
          {emails.length > 0 && (
            <Button type="button" variant="ghost" loading={testar.isPending} onClick={() => testar.mutate()}>
              {!testar.isPending && <Send aria-hidden="true" />}
              Enviar teste
            </Button>
          )}
        </form>
      )}
    </div>
  )
}
