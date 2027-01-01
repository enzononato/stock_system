import { useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { lerPrazos, salvarPrazos, type PrazosChamados } from '@/api/chamados'
import { Button } from '@/components/ui/button'
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import { cn } from '@/lib/utils'
import { CHAVE_CHAMADOS, PRIORIDADES } from './rotulos'

const DIAS = ['Seg', 'Ter', 'Qua', 'Qui', 'Sex', 'Sáb', 'Dom']

/** O que impede de salvar; `null` = pode. */
function falta(p: PrazosChamados): string | null {
  if (p.prazos.some((x) => !Number.isInteger(x.horas) || x.horas < 1 || x.horas > 720)) return 'Cada prazo vai de 1 a 720 horas.'
  if (p.expediente.dias.length === 0) return 'Marque pelo menos um dia de trabalho.'
  if (!p.expediente.inicio || p.expediente.inicio >= p.expediente.fim) return 'O fim do expediente precisa ser depois do início.'
  if (!Number.isInteger(p.avisar_antes_min) || p.avisar_antes_min < 0 || p.avisar_antes_min > 1440) return 'O aviso vai de 0 a 1440 minutos antes.'
  return null
}

/** Em quanto tempo cada prioridade precisa ser resolvida. Só o Gestor abre. */
export function PrazosDialog({ onClose }: { onClose: () => void }) {
  const consulta = useQuery({ queryKey: [...CHAVE_CHAMADOS, 'prazos'], queryFn: lerPrazos })
  return (
    <Dialog open onOpenChange={(aberto) => !aberto && onClose()}>
      <DialogContent className="max-w-xl">
        <DialogHeader>
          <DialogTitle>Prazos dos chamados</DialogTitle>
          <DialogDescription>O relógio para enquanto o chamado está aguardando. A mudança vale também para os que já estão em aberto.</DialogDescription>
        </DialogHeader>
        {consulta.isLoading && <LoadingState />}
        {consulta.isError && <ErrorState error={consulta.error} onRetry={() => consulta.refetch()} />}
        {consulta.data && <Formulario inicial={consulta.data} onClose={onClose} />}
      </DialogContent>
    </Dialog>
  )
}

function Formulario({ inicial, onClose }: { inicial: PrazosChamados; onClose: () => void }) {
  const queryClient = useQueryClient()
  const [dados, setDados] = useState(inicial)
  const salvar = useMutation({
    mutationFn: salvarPrazos,
    onSuccess: () => {
      toast('Prazos salvos.')
      void queryClient.invalidateQueries({ queryKey: CHAVE_CHAMADOS })
      onClose()
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível salvar os prazos.'), 'error'),
  })
  const aviso = falta(dados)
  const mudarPrazo = (i: number, mudanca: Partial<PrazosChamados['prazos'][number]>) =>
    setDados((d) => ({ ...d, prazos: d.prazos.map((p, n) => (n === i ? { ...p, ...mudanca } : p)) }))
  const mudarExpediente = (mudanca: Partial<PrazosChamados['expediente']>) =>
    setDados((d) => ({ ...d, expediente: { ...d.expediente, ...mudanca } }))

  return (
    <form
      className="space-y-5"
      onSubmit={(e) => {
        e.preventDefault()
        if (!aviso) salvar.mutate(dados)
      }}
    >
      <ul className="divide-y divide-border">
        {dados.prazos.map((p, i) => {
          const { rotulo } = PRIORIDADES[p.prioridade]
          return (
            <li key={p.prioridade} className="flex flex-wrap items-center gap-x-4 gap-y-2 py-2.5 first:pt-0">
              <Label htmlFor={`prazo-${p.prioridade}`} className="w-20">{rotulo}</Label>
              <div className="flex items-center gap-2 text-sm">
                <Input
                  id={`prazo-${p.prioridade}`}
                  type="number"
                  min={1}
                  max={720}
                  className="w-20"
                  value={Number.isNaN(p.horas) ? '' : p.horas}
                  onChange={(e) => mudarPrazo(i, { horas: e.target.valueAsNumber })}
                />
                horas
              </div>
              <label className="flex min-h-9 items-center gap-2 text-sm">
                <input
                  type="checkbox"
                  className="size-4 accent-[var(--ring)]"
                  checked={p.corrido}
                  aria-label={`${rotulo}: conta à noite e no fim de semana`}
                  onChange={(e) => mudarPrazo(i, { corrido: e.target.checked })}
                />
                Conta à noite e no fim de semana
              </label>
            </li>
          )
        })}
      </ul>

      <fieldset className="space-y-3">
        <legend className="text-sm font-semibold">Horário de trabalho da TI</legend>
        <div className="flex flex-wrap gap-1.5">
          {DIAS.map((nome, i) => {
            const marcado = dados.expediente.dias.includes(i + 1)
            return (
              <button
                key={nome}
                type="button"
                aria-pressed={marcado}
                onClick={() =>
                  mudarExpediente({
                    dias: marcado ? dados.expediente.dias.filter((d) => d !== i + 1) : [...dados.expediente.dias, i + 1].sort(),
                  })
                }
                className={cn(
                  'h-9 min-w-12 rounded border px-2 text-sm font-medium focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
                  marcado ? 'border-brand bg-brand-soft text-brand-text' : 'border-border text-muted-foreground hover:bg-surface-alt'
                )}
              >
                {nome}
              </button>
            )
          })}
        </div>
        <div className="flex flex-wrap gap-4">
          <div className="space-y-1.5">
            <Label htmlFor="expediente-inicio">Começa às</Label>
            <Input id="expediente-inicio" type="time" className="w-32" value={dados.expediente.inicio} onChange={(e) => mudarExpediente({ inicio: e.target.value })} />
          </div>
          <div className="space-y-1.5">
            <Label htmlFor="expediente-fim">Termina às</Label>
            <Input id="expediente-fim" type="time" className="w-32" value={dados.expediente.fim} onChange={(e) => mudarExpediente({ fim: e.target.value })} />
          </div>
          <div className="space-y-1.5">
            <Label htmlFor="avisar-antes">Avisar por e-mail (minutos antes)</Label>
            <Input
              id="avisar-antes"
              type="number"
              min={0}
              max={1440}
              className="w-32"
              value={Number.isNaN(dados.avisar_antes_min) ? '' : dados.avisar_antes_min}
              onChange={(e) => setDados((d) => ({ ...d, avisar_antes_min: e.target.valueAsNumber }))}
            />
          </div>
        </div>
        <p className="text-body-sm text-muted-foreground">O aviso vai para quem está cuidando do chamado. Sem responsável, vai para os e-mails dos alertas.</p>
      </fieldset>

      {aviso && <p role="alert" className="text-sm text-destructive">{aviso}</p>}
      <DialogFooter>
        <Button type="button" variant="outline" onClick={onClose}>Cancelar</Button>
        <Button type="submit" disabled={aviso !== null} loading={salvar.isPending}>Salvar prazos</Button>
      </DialogFooter>
    </form>
  )
}
