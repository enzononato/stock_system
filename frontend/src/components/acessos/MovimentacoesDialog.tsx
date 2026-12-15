import { useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import api from '@/api/client'
import { listSistemas } from '@/api/acessos'
import type { Colaborador } from '@/api/colaboradores'
import { ColaboradorSelect } from '@/components/colaboradores/ColaboradorSelect'
import { Button } from '@/components/ui/button'
import { Dialog, DialogContent, DialogTitle } from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { getErrorMessage } from '@/lib/api-error'

type Tarefa = {
  id: number
  colaborador_nome: string
  sistema_nome: string
  acao: 'bloquear' | 'liberar'
  rotina: string | null
  prazo: string
}

const endpoint = '/acessos/movimentacoes'
const selectClass = 'h-9 rounded border border-input bg-background px-2'
const pageSize = 50

export function MovimentacoesDialog({ open, onOpenChange }: { open: boolean; onOpenChange: (open: boolean) => void }) {
  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-h-[90vh] max-w-2xl overflow-y-auto">
        <DialogTitle>Movimentações de acesso</DialogTitle>
        {open && <Movimentacoes />}
      </DialogContent>
    </Dialog>
  )
}

function Movimentacoes() {
  const queryClient = useQueryClient()
  const hoje = new Intl.DateTimeFormat('sv-SE', { timeZone: 'America/Sao_Paulo' }).format(new Date())
  const [colaborador, setColaborador] = useState<Colaborador | null>(null)
  const [sistema, setSistema] = useState('')
  const [tipo, setTipo] = useState('ferias')
  const [inicio, setInicio] = useState(hoje)
  const [retorno, setRetorno] = useState('')
  const [rotina, setRotina] = useState('')
  const [acao, setAcao] = useState('bloquear')
  const [ate, setAte] = useState(hoje)
  const [pagina, setPagina] = useState(0)
  const sistemas = useQuery({ queryKey: ['acessos', 'sistemas', 'movimentacoes'], queryFn: () => listSistemas() })
  const tarefas = useQuery({
    queryKey: ['acessos', 'movimentacoes', ate, pagina],
    queryFn: async () => (await api.get<Tarefa[]>(endpoint, { params: { ate, offset: pagina * pageSize } })).data,
    enabled: Boolean(ate),
  })
  const promax = tipo === 'rotina_promax'
  const salvar = useMutation({
    mutationFn: () => api.post(endpoint, {
      colaborador_id: colaborador?.id,
      sistema_id: Number(sistema),
      tipo,
      inicio,
      retorno: promax ? null : retorno || null,
      rotina: promax ? rotina.trim() : null,
      acao: promax ? acao : 'bloquear',
    }),
    onSuccess: () => {
      setColaborador(null)
      setPagina(0)
      void queryClient.invalidateQueries({ queryKey: ['acessos', 'movimentacoes'] })
    },
  })
  const concluir = useMutation({
    mutationFn: (id: number) => api.patch(endpoint + '/' + id + '/concluir'),
    onSuccess: () => {
      setPagina(0)
      void queryClient.invalidateQueries({ queryKey: ['acessos', 'movimentacoes'] })
    },
  })
  return (
    <>
      <form className="grid gap-3" onSubmit={(e) => { e.preventDefault(); salvar.mutate() }}>
        <ColaboradorSelect value={colaborador?.id ?? null} onChange={setColaborador} />
        <label className="grid gap-1">Tipo de movimentação
          <select className={selectClass} value={tipo} onChange={(e) => { setTipo(e.target.value); setSistema('') }}>
            <option value="ferias">Férias</option><option value="afastamento">Afastamento</option>
            <option value="bloqueio_temporario">Bloqueio temporário</option><option value="rotina_promax">Rotina no Promax</option>
          </select>
        </label>
        <label className="grid gap-1">Sistema
          <select className={selectClass} value={sistema} onChange={(e) => setSistema(e.target.value)} required>
            <option value="">Selecione</option>
            {sistemas.data?.filter((s) => !promax || s.nome.trim().toLowerCase() === 'promax').map((s) => (
              <option key={s.id} value={s.id}>{s.nome}</option>
            ))}
          </select>
        </label>
        {sistemas.isError && <p role="alert">Não foi possível carregar os sistemas.</p>}
        <label className="grid gap-1">Data da ação<Input type="date" value={inicio} onChange={(e) => setInicio(e.target.value)} required /></label>
        {promax ? (
          <>
            <label className="grid gap-1">Rotina<Input value={rotina} onChange={(e) => setRotina(e.target.value)} maxLength={150} required /></label>
            <label className="grid gap-1">Ação
              <select className={selectClass} value={acao} onChange={(e) => setAcao(e.target.value)}>
                <option value="bloquear">Bloquear</option><option value="liberar">Liberar</option>
              </select>
            </label>
          </>
        ) : (
          <label className="grid gap-1">Retorno<Input type="date" value={retorno} onChange={(e) => setRetorno(e.target.value)} required={tipo !== 'afastamento'} /></label>
        )}
        <Button type="submit" disabled={!colaborador || !sistema} loading={salvar.isPending}>Criar tarefas</Button>
        {salvar.isSuccess && <p role="status">Tarefas registradas.</p>}
        {salvar.isError && <p role="alert">{getErrorMessage(salvar.error, 'Não foi possível registrar as tarefas.')}</p>}
      </form>
      <section className="grid gap-3 border-t pt-4" aria-label="Pendências de acesso">
        <label className="grid gap-1">Pendências até
          <Input type="date" value={ate} onChange={(e) => { setAte(e.target.value); setPagina(0) }} />
        </label>
        {tarefas.isError && <p role="alert">Não foi possível carregar as pendências.</p>}
        {tarefas.data?.length === 0 && <p>Nenhuma pendência no período.</p>}
        {tarefas.data?.map((t) => (
          <div key={t.id} className="flex flex-wrap items-center justify-between gap-2 border-b pb-2">
            <span>{t.colaborador_nome} · {t.acao === 'bloquear' ? 'Bloquear' : 'Liberar'} {t.sistema_nome}{t.rotina && ' · ' + t.rotina} · {t.prazo.split('-').reverse().join('/')}</span>
            <Button size="sm" variant="outline" disabled={concluir.isPending} onClick={() => concluir.mutate(t.id)}>Marcar como feito</Button>
          </div>
        ))}
        {concluir.isError && <p role="alert">{getErrorMessage(concluir.error, 'Não foi possível concluir a tarefa.')}</p>}
        {(pagina > 0 || tarefas.data?.length === pageSize) && <div className="flex gap-2">
          <Button variant="outline" disabled={!pagina} onClick={() => setPagina(pagina - 1)}>Anterior</Button>
          <Button variant="outline" disabled={tarefas.data?.length !== pageSize} onClick={() => setPagina(pagina + 1)}>Próxima</Button>
        </div>}
      </section>
    </>
  )
}
