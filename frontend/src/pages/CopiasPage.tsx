import { useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { isAxiosError } from 'axios'
import { CircleCheck, DatabaseBackup, Download, TriangleAlert } from 'lucide-react'
import { CHAVE_COPIAS, baixarCopia, fazerCopia, listarCopias, type Copia } from '@/api/copias'
import { PageHeader } from '@/components/layout/PageHeader'
import { Button } from '@/components/ui/button'
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { Quadro } from '@/components/ui/Quadro'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { StatusPill } from '@/components/ui/StatusPill'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import { formatDateTime } from '@/lib/utils'

const numero = (v: number | null) => (v ?? 0).toLocaleString('pt-BR')

export function tamanho(bytes: number | null): string {
  if (bytes === null) return ''
  const mb = bytes / 1024 / 1024
  if (mb >= 1024) return `${(mb / 1024).toLocaleString('pt-BR', { maximumFractionDigits: 1 })} GB`
  return mb >= 1 ? `${mb.toLocaleString('pt-BR', { maximumFractionDigits: 1 })} MB` : `${Math.max(1, Math.round(bytes / 1024))} KB`
}

function situacao(c: Copia): { texto: string; tom: 'available' | 'danger' | 'maintenance' | 'neutral' } {
  if (c.status === 'em_andamento') return { texto: 'Em andamento', tom: 'neutral' }
  if (c.status === 'erro') return { texto: 'Falhou', tom: 'danger' }
  return c.fora_do_servidor === false ? { texto: 'Só no servidor', tom: 'maintenance' } : { texto: 'Certa', tom: 'available' }
}

/** Cópia de segurança do banco e dos arquivos: se está em dia, as últimas e uma agora. */
export default function CopiasPage() {
  const queryClient = useQueryClient()
  const [baixando, setBaixando] = useState<Copia | null>(null)
  const consulta = useQuery({
    queryKey: CHAVE_COPIAS,
    queryFn: listarCopias,
    refetchInterval: (q) => (q.state.data?.copias[0]?.status === 'em_andamento' ? 2_000 : 60_000),
  })
  const fazer = useMutation({
    mutationFn: fazerCopia,
    onSuccess: () => toast('Cópia começou. Ela aparece na lista quando terminar.'),
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível começar a cópia.'), 'error'),
    onSettled: () => queryClient.invalidateQueries({ queryKey: CHAVE_COPIAS }),
  })
  const dados = consulta.data
  const emAndamento = dados?.copias[0]?.status === 'em_andamento'

  return (
    <div className="space-y-5">
      <PageHeader
        title="Cópia de segurança"
        description="Uma cópia de tudo por dia: o banco de dados, os termos e os assinados."
        actions={
          <Button onClick={() => fazer.mutate()} loading={fazer.isPending || emAndamento} disabled={!dados}>
            <DatabaseBackup aria-hidden="true" />
            {emAndamento ? 'Copiando...' : 'Fazer cópia agora'}
          </Button>
        }
      />
      {consulta.isLoading && <LoadingState />}
      {consulta.isError && <ErrorState error={consulta.error} title="Não foi possível carregar as cópias" onRetry={() => consulta.refetch()} />}
      {dados && (
        <>
          <Situacao problema={dados.problema} temCopia={dados.copias.some((c) => c.status === 'ok')} horario={dados.horario} />
          {!dados.lugar_externo && (
            <p role="note" className="surface-panel flex items-start gap-3 px-4 py-3 text-sm">
              <TriangleAlert className="mt-0.5 size-4 shrink-0" style={{ color: 'var(--status-maintenance)' }} aria-hidden="true" />
              <span>
                <span className="font-semibold">As cópias ficam só no servidor.</span> Se ele quebrar, elas vão junto. Baixe uma por
                semana para outro computador, ou peça a quem cuida do servidor para configurar um lugar externo.
              </span>
            </p>
          )}
          <Quadro titulo="Últimas cópias" descricao={`O servidor guarda as ${dados.manter} mais novas.`}>
            {dados.copias.length === 0 ? (
              <EmptyState title="Nenhuma cópia ainda" description={`A primeira é feita às ${dados.horario}, ou agora, pelo botão.`} />
            ) : (
              <ul className="divide-y divide-border">
                {dados.copias.map((c) => (
                  <LinhaCopia key={c.id} copia={c} aoBaixar={() => setBaixando(c)} />
                ))}
              </ul>
            )}
          </Quadro>
        </>
      )}
      {baixando && <BaixarDialog copia={baixando} aoFechar={() => setBaixando(null)} />}
    </div>
  )
}

function Situacao({ problema, temCopia, horario }: { problema: string | null; temCopia: boolean; horario: string }) {
  const Icone = problema ? TriangleAlert : CircleCheck
  return (
    <p role={problema ? 'alert' : 'status'} className="surface-panel flex items-center gap-3 px-4 py-3 text-sm font-semibold">
      <Icone className="size-5 shrink-0" style={{ color: `var(--status-${problema ? 'danger' : 'available'})` }} aria-hidden="true" />
      {problema ?? (temCopia ? `Em dia. A próxima é feita às ${horario}.` : `A primeira cópia é feita às ${horario}.`)}
    </p>
  )
}

function LinhaCopia({ copia: c, aoBaixar }: { copia: Copia; aoBaixar: () => void }) {
  const { texto, tom } = situacao(c)
  const quando = formatDateTime(c.iniciada_em)
  return (
    <li className="flex flex-wrap items-center gap-x-4 gap-y-1.5 py-3">
      <div className="min-w-0 flex-1 basis-60">
        <p className="flex flex-wrap items-center gap-2 text-sm font-semibold">
          <span className="num">{quando}</span>
          <StatusPill status={texto} tone={tom} />
        </p>
        <p className="mt-0.5 text-body-sm text-muted-foreground">
          {c.status === 'ok' && `${numero(c.registros)} registros e ${numero(c.anexos)} arquivos, ${tamanho(c.tamanho_bytes)}. `}
          {c.erro && `${c.erro} `}
          {c.pedida_por ? `Pedida por ${c.pedida_por}.` : 'Automática.'}
        </p>
      </div>
      {c.disponivel && (
        <Button type="button" variant="outline" size="sm" onClick={aoBaixar} aria-label={`Baixar a cópia de ${quando}`}>
          <Download aria-hidden="true" />
          Baixar
        </Button>
      )}
    </li>
  )
}

/** O servidor responde o erro dentro de um arquivo, por isso a mensagem vem do código. */
function motivoDaFalha(erro: unknown): string {
  const codigo = isAxiosError(erro) ? erro.response?.status : undefined
  if (codigo === 403) return 'Senha incorreta.'
  if (codigo === 404) return 'O arquivo desta cópia não está mais no servidor.'
  if (codigo === 429) return 'Muitas tentativas. Espere um minuto.'
  return 'Não foi possível baixar a cópia.'
}

function BaixarDialog({ copia, aoFechar }: { copia: Copia; aoFechar: () => void }) {
  const [senha, setSenha] = useState('')
  const baixar = useMutation({ mutationFn: baixarCopia, onSuccess: aoFechar })
  return (
    <Dialog open onOpenChange={(aberto) => !aberto && aoFechar()}>
      <DialogContent>
        <DialogHeader>
          <DialogTitle>Baixar a cópia de {formatDateTime(copia.iniciada_em)}</DialogTitle>
          <DialogDescription>
            O arquivo tem todos os dados do sistema, inclusive CPF. Guarde em um lugar que só a TI acesse.
          </DialogDescription>
        </DialogHeader>
        <form
          id="form-baixar-copia"
          className="space-y-2"
          onSubmit={(e) => {
            e.preventDefault()
            if (senha) baixar.mutate({ id: copia.id, senha })
          }}
        >
          <Label htmlFor="senha-copia">Confirme sua senha</Label>
          <Input
            id="senha-copia"
            type="password"
            autoComplete="current-password"
            value={senha}
            onChange={(e) => {
              setSenha(e.target.value)
              baixar.reset()
            }}
            autoFocus
          />
          {baixar.isError && <p role="alert" className="text-body-sm text-destructive">{motivoDaFalha(baixar.error)}</p>}
        </form>
        <DialogFooter>
          <Button type="button" variant="outline" onClick={aoFechar}>Cancelar</Button>
          <Button type="submit" form="form-baixar-copia" disabled={!senha} loading={baixar.isPending}>Baixar</Button>
        </DialogFooter>
      </DialogContent>
    </Dialog>
  )
}
