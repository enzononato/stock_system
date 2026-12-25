import { useState } from 'react'
import { useMutation, useQueryClient } from '@tanstack/react-query'
import { salvarSite, type Site } from '@/api/sites'
import { Button } from '@/components/ui/button'
import { Checkbox } from '@/components/ui/checkbox'
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import { CHAVE_SITES } from './sites'

interface SiteFormDialogProps {
  open: boolean
  onOpenChange: (open: boolean) => void
  /** `null` = site novo; senão, edição. */
  site: Site | null
}

export function SiteFormDialog({ open, onOpenChange, site }: SiteFormDialogProps) {
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-md">
        <Formulario key={site?.id ?? 'novo'} site={site} onClose={() => onOpenChange(false)} />
      </DialogContent>
    </Dialog>
  )
}

function Formulario({ site, onClose }: { site: Site | null; onClose: () => void }) {
  const queryClient = useQueryClient()
  const [nome, setNome] = useState(site?.nome ?? '')
  const [url, setUrl] = useState(site?.url ?? '')
  const [ativo, setAtivo] = useState(site?.ativo ?? true)

  const salvar = useMutation({
    mutationFn: () => salvarSite(site?.id ?? null, { nome: nome.trim(), url: url.trim(), ativo }),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: CHAVE_SITES })
      toast(site ? 'Site atualizado.' : 'Site adicionado. A primeira visita sai em até um minuto.')
      onClose()
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível salvar o site.'), 'error'),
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
        <DialogTitle>{site ? `Editar ${site.nome}` : 'Adicionar site'}</DialogTitle>
        <DialogDescription>O sistema visita o endereço a cada minuto e avisa quando ele não abre.</DialogDescription>
      </DialogHeader>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="site-nome">Nome</Label>
        <Input id="site-nome" value={nome} maxLength={80} onChange={(e) => setNome(e.target.value)} placeholder="Ex.: Portal de vendas" />
      </div>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="site-url">Endereço</Label>
        <Input id="site-url" type="url" inputMode="url" value={url} maxLength={500} onChange={(e) => setUrl(e.target.value)} placeholder="https://" />
        {site && url.trim() !== site.url && (
          <p className="text-xs text-muted-foreground">Com outro endereço, o histórico deste site recomeça.</p>
        )}
      </div>
      <div className="flex items-center gap-2">
        <Checkbox id="site-ativo" checked={ativo} onCheckedChange={setAtivo} />
        <Label htmlFor="site-ativo" className="cursor-pointer">Visitar a cada minuto</Label>
      </div>
      <DialogFooter>
        <Button type="button" variant="outline" onClick={onClose}>
          Cancelar
        </Button>
        <Button type="submit" loading={salvar.isPending} disabled={!nome.trim() || !url.trim()}>
          Salvar
        </Button>
      </DialogFooter>
    </form>
  )
}
