import { useEffect, useState, type FormEvent } from 'react'
import { useMutation } from '@tanstack/react-query'
import { entrarNoPortal, pedirCodigo, type PessoaPortal } from '@/api/portal'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { getErrorMessage } from '@/lib/api-error'

const ESPERA_SEGUNDOS = 60

/** E-mail da ficha e, depois, o código que chegou nele. */
export function EntradaPortal({ onEntrar }: { onEntrar: (pessoa: PessoaPortal) => void }) {
  const [email, setEmail] = useState('')
  const [codigo, setCodigo] = useState('')
  const [faltam, setFaltam] = useState(0)
  const pedir = useMutation({ mutationFn: () => pedirCodigo(email.trim()), onSuccess: () => setFaltam(ESPERA_SEGUNDOS) })
  const entrar = useMutation({ mutationFn: () => entrarNoPortal(email.trim(), codigo), onSuccess: onEntrar })

  useEffect(() => {
    if (faltam === 0) return
    const relogio = setTimeout(() => setFaltam(faltam - 1), 1000)
    return () => clearTimeout(relogio)
  }, [faltam])

  const enviar = (acao: () => void) => (e: FormEvent) => {
    e.preventDefault()
    acao()
  }

  if (!pedir.data) {
    return (
      <form className="space-y-5" onSubmit={enviar(() => pedir.mutate())}>
        <Titulo texto="Fale com a TI" apoio="Abra um chamado e acompanhe a resposta por aqui. Para saber que é você, mandamos um código por e-mail." />
        <div className="space-y-1.5">
          <Label htmlFor="portal-email">Seu e-mail</Label>
          <Input
            id="portal-email"
            type="email"
            autoComplete="email"
            className="h-11 text-base"
            autoFocus
            required
            maxLength={200}
            value={email}
            onChange={(e) => setEmail(e.target.value)}
          />
          <p className="text-sm text-muted-foreground">O mesmo que está na sua ficha da empresa.</p>
        </div>
        <Erro erro={pedir.error} />
        <Button type="submit" size="lg" className="w-full" loading={pedir.isPending} disabled={!email.trim()}>
          Receber código
        </Button>
      </form>
    )
  }

  return (
    <form className="space-y-5" onSubmit={enviar(() => entrar.mutate())}>
      <Titulo texto="Digite o código" apoio={pedir.data} />
      <div className="space-y-1.5">
        <Label htmlFor="portal-codigo">Código</Label>
        <Input
          id="portal-codigo"
          inputMode="numeric"
          autoComplete="one-time-code"
          className="num h-12 text-center text-2xl tracking-[0.35em]"
          autoFocus
          required
          value={codigo}
          onChange={(e) => setCodigo(e.target.value.replace(/\D/g, '').slice(0, 6))}
        />
        <p className="break-words text-sm text-muted-foreground">E-mail informado: {email.trim()}</p>
      </div>
      <Erro erro={entrar.error ?? pedir.error} />
      <Button type="submit" size="lg" className="w-full" loading={entrar.isPending} disabled={codigo.length !== 6}>
        Entrar
      </Button>
      <div className="flex flex-wrap justify-between gap-2">
        <Button type="button" variant="ghost" onClick={() => { pedir.reset(); entrar.reset(); setCodigo('') }}>
          Trocar o e-mail
        </Button>
        <Button type="button" variant="ghost" disabled={faltam > 0 || pedir.isPending} onClick={() => pedir.mutate()}>
          {faltam > 0 ? `Pedir outro em ${faltam} s` : 'Pedir outro código'}
        </Button>
      </div>
    </form>
  )
}

function Titulo({ texto, apoio }: { texto: string; apoio: string }) {
  return (
    <div className="space-y-2">
      <h1 className="text-heading-lg font-semibold tracking-tight">{texto}</h1>
      <p className="text-muted-foreground">{apoio}</p>
    </div>
  )
}

function Erro({ erro }: { erro: unknown }) {
  return erro ? (
    <p role="alert" className="text-sm text-destructive">
      {getErrorMessage(erro, 'Não deu certo. Tente de novo em instantes.')}
    </p>
  ) : null
}
