import { useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { salvarLimite, type DadosLimite, type GravidadeAlerta, type Limite, type MedidaAlerta } from '@/api/alertas'
import { listarSites } from '@/api/sites'
import { getResumoZabbix } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { Checkbox } from '@/components/ui/checkbox'
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { toast } from '@/components/ui/toast'
import { selectClass } from '@/features/monitoramento/FiltroSelect'
import { CHAVE_RESUMO } from '@/features/monitoramento/monitoramento'
import { CHAVE_SITES } from '@/features/sites/sites'
import { getErrorMessage } from '@/lib/api-error'
import { GRAVIDADES_ALERTA, MEDIDAS, ORDEM_MEDIDAS, alvosDe } from './alertas'

interface LimiteFormDialogProps {
  open: boolean
  onOpenChange: (open: boolean) => void
  /** `null` = limite novo; senão, edição. */
  limite: Limite | null
}

export function LimiteFormDialog({ open, onOpenChange, limite }: LimiteFormDialogProps) {
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-md">
        <Formulario key={limite?.id ?? 'novo'} limite={limite} onClose={() => onOpenChange(false)} />
      </DialogContent>
    </Dialog>
  )
}

const DURACAO_MAXIMA = 1440

function Formulario({ limite, onClose }: { limite: Limite | null; onClose: () => void }) {
  const queryClient = useQueryClient()
  const [medida, setMedida] = useState<MedidaAlerta>(limite?.medida ?? 'memoria')
  const [alvoId, setAlvoId] = useState(limite?.alvo_id ?? '')
  const [valor, setValor] = useState(String(limite?.valor ?? MEDIDAS[limite?.medida ?? 'memoria'].sugestao))
  const [minutos, setMinutos] = useState(String(limite?.duracao_min ?? 10))
  const [gravidade, setGravidade] = useState<GravidadeAlerta>(limite?.gravidade ?? 'atencao')
  const [avisos, setAvisos] = useState({
    ativo: limite?.ativo ?? true,
    avisar_email: limite?.avisar_email ?? true,
    abrir_chamado: limite?.abrir_chamado ?? false,
  })
  const [erro, setErro] = useState<string | null>(null)
  const info = MEDIDAS[medida]

  const { data: zabbix } = useQuery({ queryKey: CHAVE_RESUMO, queryFn: getResumoZabbix, retry: false })
  const { data: sites } = useQuery({ queryKey: CHAVE_SITES, queryFn: listarSites, enabled: medida.startsWith('site') })
  const alvos = alvosDe(medida, zabbix?.equipamentos ?? [], sites)
  // Quem já saiu do Zabbix ou dos sites (ou Zabbix fora do ar) continua escolhido na edição.
  if (limite?.alvo_id && limite.medida === medida && !alvos.some((a) => a.id === limite.alvo_id))
    alvos.unshift({ id: limite.alvo_id, nome: limite.alvo_nome ?? limite.alvo_id })

  const mutation = useMutation({
    mutationFn: (dados: DadosLimite) => salvarLimite(limite?.id ?? null, dados),
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ['alertas'] })
      toast(limite ? 'Limite atualizado.' : 'Limite cadastrado. A primeira conferência é no próximo minuto.')
      onClose()
    },
    onError: (err: unknown) => setErro(getErrorMessage(err, 'Erro ao salvar o limite.')),
  })

  function trocarMedida(nova: MedidaAlerta) {
    setMedida(nova)
    setAlvoId('')
    setValor(String(MEDIDAS[nova].sugestao))
    setErro(null)
  }

  function enviar(e: React.FormEvent) {
    e.preventDefault()
    const numero = Number(valor)
    // Vencimento é uma data: não há o que esperar para avisar.
    const tempo = info.unidade === 'dias' ? 0 : Number(minutos)
    if (info.unidade && !(Number.isInteger(numero) && numero >= 1 && numero <= info.maximo)) {
      setErro(`Digite um número de 1 a ${info.maximo.toLocaleString('pt-BR')}.`)
      return
    }
    if ((info.unidade !== 'dias' && minutos.trim() === '') || !Number.isInteger(tempo) || tempo < 0 || tempo > DURACAO_MAXIMA) {
      setErro('O tempo precisa ficar entre 0 e 1.440 minutos (um dia).')
      return
    }
    setErro(null)
    mutation.mutate({
      medida,
      alvo_id: alvoId || null,
      alvo_nome: alvos.find((a) => a.id === alvoId)?.nome ?? null,
      valor: info.unidade ? numero : null,
      duracao_min: tempo,
      gravidade,
      ...avisos,
    })
  }

  return (
    <form onSubmit={enviar} noValidate className="space-y-4">
      <DialogHeader>
        <DialogTitle>{limite ? 'Editar limite' : 'Novo limite'}</DialogTitle>
        <DialogDescription>O sistema confere a cada minuto e avisa quando o limite é ultrapassado.</DialogDescription>
      </DialogHeader>
      <div className="flex flex-col gap-1.5">
        <Label htmlFor="limite-medida">O que acompanhar</Label>
        <select
          id="limite-medida"
          className={selectClass}
          value={medida}
          onChange={(e) => trocarMedida(e.target.value as MedidaAlerta)}
        >
          {ORDEM_MEDIDAS.map((m) => (
            <option key={m} value={m}>
              {MEDIDAS[m].nome}
            </option>
          ))}
        </select>
        {info.explicacao && <p className="text-xs text-muted-foreground">{info.explicacao}</p>}
      </div>
      {medida !== 'zabbix_fora' && (
        <div className="flex flex-col gap-1.5">
          <Label htmlFor="limite-alvo">Vale para</Label>
          <select id="limite-alvo" className={selectClass} value={alvoId} onChange={(e) => setAlvoId(e.target.value)}>
            <option value="">{info.todos}</option>
            {alvos.map((a) => (
              <option key={a.id} value={a.id}>
                {a.nome}
              </option>
            ))}
          </select>
          {alvoId && <p className="text-xs text-muted-foreground">Para este, vale só este limite. O geral deixa de contar.</p>}
        </div>
      )}
      <div className="grid gap-4 sm:grid-cols-2">
        {info.unidade && (
          <div className="flex flex-col gap-1.5">
            <Label htmlFor="limite-valor">{info.unidade === 'dias' ? 'Avisar quantos dias antes' : `Avisar a partir de (${info.unidade})`}</Label>
            <Input id="limite-valor" type="number" inputMode="numeric" min={1} max={info.maximo} value={valor} onChange={(e) => setValor(e.target.value)} />
          </div>
        )}
        {info.unidade !== 'dias' && (
          <div className="flex flex-col gap-1.5">
            <Label htmlFor="limite-tempo">Por quantos minutos</Label>
            <Input id="limite-tempo" type="number" inputMode="numeric" min={0} max={DURACAO_MAXIMA} value={minutos} onChange={(e) => setMinutos(e.target.value)} />
          </div>
        )}
        <div className="flex flex-col gap-1.5">
          <Label htmlFor="limite-gravidade">Gravidade</Label>
          <select
            id="limite-gravidade"
            className={selectClass}
            value={gravidade}
            onChange={(e) => setGravidade(e.target.value as GravidadeAlerta)}
          >
            {(['atencao', 'critico'] as const).map((g) => (
              <option key={g} value={g}>
                {GRAVIDADES_ALERTA[g].texto}
              </option>
            ))}
          </select>
        </div>
      </div>
      <fieldset className="space-y-2.5">
        <legend className="sr-only">O que fazer quando passar do limite</legend>
        {(
          [
            ['avisar_email', 'Avisar por e-mail'],
            ['abrir_chamado', 'Abrir um chamado sozinho'],
            ['ativo', 'Limite ligado'],
          ] as const
        ).map(([campo, texto]) => (
          <div key={campo} className="flex items-center gap-2">
            <Checkbox
              id={`limite-${campo}`}
              checked={avisos[campo]}
              onCheckedChange={(marcado) => setAvisos((atual) => ({ ...atual, [campo]: marcado }))}
            />
            <Label htmlFor={`limite-${campo}`} className="text-sm font-normal">
              {texto}
            </Label>
          </div>
        ))}
      </fieldset>
      {erro && (
        <p role="alert" className="text-sm text-destructive">
          {erro}
        </p>
      )}
      <DialogFooter>
        <Button type="button" variant="outline" onClick={onClose}>
          Cancelar
        </Button>
        <Button type="submit" loading={mutation.isPending}>
          Salvar
        </Button>
      </DialogFooter>
    </form>
  )
}
