import { useState } from 'react'
import { useMutation, useQueryClient } from '@tanstack/react-query'
import { salvarOperadora, tirarLinkDaLista, type LinkInternet } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import { CHAVE_LINKS, nomeDoLink } from './links'

interface LinkFormDialogProps {
  link: LinkInternet
  open: boolean
  onOpenChange: (open: boolean) => void
}

/** Operadora, contato e endereço do roteador: o que o Zabbix não sabe do link. */
export function LinkFormDialog({ link, open, onOpenChange }: LinkFormDialogProps) {
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-md">
        <Formulario link={link} onClose={() => onOpenChange(false)} />
      </DialogContent>
    </Dialog>
  )
}

function Formulario({ link, onClose }: { link: LinkInternet; onClose: () => void }) {
  const queryClient = useQueryClient()
  const [operadora, setOperadora] = useState(link.operadora ?? '')
  const [contato, setContato] = useState(link.contato ?? '')
  const [endereco, setEndereco] = useState(link.endereco ?? '')
  const { ip, nome, id } = link.equipamento

  const salvar = useMutation({
    mutationFn: () => salvarOperadora(id, { operadora: operadora.trim(), contato: contato.trim(), endereco: endereco.trim() }),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: CHAVE_LINKS, exact: true })
      toast('Dados do link salvos.')
      onClose()
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível salvar os dados do link.'), 'error'),
  })

  const tirar = useMutation({
    mutationFn: () => tirarLinkDaLista(id),
    onSuccess: () => {
      // Sai também do mapa, dos gráficos, das quedas e dos alertas.
      void queryClient.invalidateQueries({ queryKey: ['zabbix'] })
      void queryClient.invalidateQueries({ queryKey: ['alertas'] })
      toast('Link fora da lista. Para trazer de volta, abra Sites e links.')
      onClose()
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível tirar o link da lista.'), 'error'),
  })

  return (
    <form
      noValidate
      className="space-y-4"
      onSubmit={(e) => {
        e.preventDefault()
        salvar.mutate()
      }}
    >
      <DialogHeader>
        <DialogTitle>Dados do link: {nomeDoLink(nome).lugar}</DialogTitle>
        <DialogDescription>Para saber com quem falar quando a internet cair.</DialogDescription>
      </DialogHeader>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="link-operadora">Operadora</Label>
        <Input id="link-operadora" value={operadora} maxLength={80} onChange={(e) => setOperadora(e.target.value)} placeholder="Ex.: NOC Sertão Fibra" />
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="link-contato">Contato da operadora</Label>
        <Input id="link-contato" value={contato} maxLength={120} onChange={(e) => setContato(e.target.value)} placeholder="Telefone, e-mail ou link do WhatsApp" />
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="link-endereco">Endereço do roteador</Label>
        <Input
          id="link-endereco"
          type="url"
          inputMode="url"
          value={endereco}
          maxLength={500}
          onChange={(e) => setEndereco(e.target.value)}
          placeholder="http://"
          aria-describedby="link-endereco-ajuda"
        />
        <p id="link-endereco-ajuda" className="text-xs text-muted-foreground">
          É o que o botão Abrir usa.{ip && ` Em branco, ele abre http://${ip}.`}
        </p>
      </div>
      <div className="space-y-2 border-t border-border pt-4">
        <p className="text-body-sm text-muted-foreground">
          Não quer acompanhar este link aqui? Ele sai das telas e dos alertas, mas continua no Zabbix.
        </p>
        <Button type="button" variant="outline" size="sm" loading={tirar.isPending} onClick={() => tirar.mutate()}>
          Tirar da lista
        </Button>
      </div>
      <DialogFooter>
        <Button type="button" variant="outline" onClick={onClose}>
          Cancelar
        </Button>
        <Button type="submit" loading={salvar.isPending}>
          Salvar
        </Button>
      </DialogFooter>
    </form>
  )
}
