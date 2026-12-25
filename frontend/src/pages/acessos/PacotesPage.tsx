import { useMemo, useState } from 'react'
import { Link } from 'react-router-dom'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { listFuncoes, listPacotes, listSistemas, savePacote, type Funcao, type Pacote, type Sistema } from '@/api/acessos'
import { listCargos } from '@/api/colaboradores'
import { PageHeader } from '@/components/layout/PageHeader'
import { Button } from '@/components/ui/button'
import { Checkbox } from '@/components/ui/checkbox'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select'
import { ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { toast } from '@/components/ui/toast'
import { getErrorMessage } from '@/lib/api-error'
import { cn } from '@/lib/utils'

/** Chave de comparação do cargo: sem acento, sem caixa e sem espaços repetidos. */
function chave(cargo: string): string {
  return cargo
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase()
}

function resumo(pacote: Pacote | undefined): string {
  const n = pacote?.sistemas.length ?? 0
  if (n === 0) return 'Sem pacote'
  return n === 1 ? '1 sistema' : `${n} sistemas`
}

const LIMITE_PESSOAS = 8

function pessoas(n: number): string {
  return n === 1 ? '1 pessoa' : `${n} pessoas`
}

/** Pacotes de sistemas por cargo (só Gestor): o que cada função recebe numa admissão. */
export default function PacotesPage() {
  const [busca, setBusca] = useState('')
  const [escolhido, setEscolhido] = useState<string | null>(null)

  const cargosQuery = useQuery({ queryKey: ['colaboradores', 'cargos'], queryFn: listCargos })
  const pacotesQuery = useQuery({ queryKey: ['acessos', 'pacotes'], queryFn: listPacotes })
  const sistemasQuery = useQuery({
    queryKey: ['acessos', 'sistemas', { include_inactive: false }],
    queryFn: () => listSistemas(),
  })

  // Complemento da lista: se falhar, os pacotes continuam editáveis.
  const funcoesQuery = useQuery({ queryKey: ['acessos', 'funcoes'], queryFn: listFuncoes })
  const funcoes = useMemo(
    () => new Map((funcoesQuery.data ?? []).map((f) => [chave(f.cargo), f])),
    [funcoesQuery.data]
  )

  const pacotes = pacotesQuery.data
  const linhas = useMemo(() => {
    const porChave = new Map<string, { cargo: string; semColaboradores: boolean; pacote?: Pacote }>()
    for (const cargo of cargosQuery.data ?? []) {
      if (!porChave.has(chave(cargo))) porChave.set(chave(cargo), { cargo, semColaboradores: false })
    }
    for (const pacote of pacotes ?? []) {
      const atual = porChave.get(chave(pacote.cargo))
      if (atual) atual.pacote = pacote
      else porChave.set(chave(pacote.cargo), { cargo: pacote.cargo, semColaboradores: true, pacote })
    }
    return [...porChave.values()].sort((a, b) => a.cargo.localeCompare(b.cargo, 'pt-BR'))
  }, [cargosQuery.data, pacotes])

  const visiveis = linhas.filter((l) => chave(l.cargo).includes(chave(busca)))
  const linhaEscolhida = linhas.find((l) => l.cargo === escolhido)

  if (cargosQuery.isLoading || pacotesQuery.isLoading || sistemasQuery.isLoading) {
    return <LoadingState label="Carregando pacotes..." />
  }
  const erro = cargosQuery.error ?? pacotesQuery.error ?? sistemasQuery.error
  if (erro) {
    return (
      <ErrorState
        error={erro}
        onRetry={() => {
          cargosQuery.refetch()
          pacotesQuery.refetch()
          sistemasQuery.refetch()
        }}
      />
    )
  }

  return (
    <div className="space-y-6">
      <PageHeader
        title="Acessos por função"
        description="O que cada cargo recebe ao entrar na empresa ou mudar de função, e quem ainda não recebeu."
      />

      <div className="grid gap-4 md:grid-cols-2">
        <section aria-label="Cargos" className="surface-panel space-y-3 p-4">
          <div className="flex flex-col gap-1.5">
            <Label htmlFor="busca-cargo">Buscar cargo</Label>
            <Input
              id="busca-cargo"
              aria-label="Buscar cargo"
              value={busca}
              onChange={(e) => setBusca(e.target.value)}
              placeholder="Digite parte do cargo"
            />
          </div>
          <ul className="space-y-1">
            {linhas.length === 0 && (
              <li className="text-sm text-muted-foreground">
                Nenhum cargo ainda. Eles aparecem aqui quando os colaboradores são sincronizados.
              </li>
            )}
            {visiveis.map((l) => {
              const funcao = funcoes.get(chave(l.cargo))
              return (
              <li key={l.cargo}>
                <button
                  type="button"
                  aria-pressed={l.cargo === escolhido}
                  onClick={() => setEscolhido(l.cargo)}
                  className={cn(
                    'flex w-full flex-col rounded border px-3 py-2 text-left text-sm transition-colors focus-visible:ring-1 focus-visible:ring-ring',
                    l.cargo === escolhido
                      ? 'border-border-strong bg-surface-alt'
                      : 'border-border hover:bg-surface-alt'
                  )}
                >
                  <span className="font-medium">{l.cargo}</span>
                  <span className="text-xs text-muted-foreground">
                    {resumo(l.pacote)}
                    {l.semColaboradores
                      ? ', sem colaboradores com este cargo'
                      : funcao && `, ${pessoas(funcao.pessoas)}`}
                  </span>
                  {funcao && funcao.sem_acesso.length > 0 && (
                    <span className="text-xs font-medium text-foreground">
                      Falta acesso para {pessoas(funcao.sem_acesso.length)}
                    </span>
                  )}
                </button>
              </li>
              )
            })}
          </ul>
        </section>

        <section aria-label="Pacote do cargo" className="surface-panel p-4 md:sticky md:top-0 md:max-h-[calc(100dvh-8rem)] md:self-start md:overflow-y-auto">
          {linhaEscolhida ? (
            <PacoteEditor
              key={linhaEscolhida.cargo}
              cargo={linhaEscolhida.cargo}
              pacote={linhaEscolhida.pacote}
              sistemasAtivos={sistemasQuery.data ?? []}
              funcao={funcoes.get(chave(linhaEscolhida.cargo))}
              outros={(pacotes ?? []).filter((p) => p.sistemas.length > 0 && chave(p.cargo) !== chave(linhaEscolhida.cargo))}
            />
          ) : (
            <p className="text-sm text-muted-foreground">Selecione um cargo para definir os sistemas padrão.</p>
          )}
        </section>
      </div>
    </div>
  )
}

function PacoteEditor({
  cargo,
  pacote,
  sistemasAtivos,
  funcao,
  outros,
}: {
  cargo: string
  pacote: Pacote | undefined
  sistemasAtivos: Sistema[]
  funcao: Funcao | undefined
  /** Pacotes de outros cargos, para copiar. */
  outros: Pacote[]
}) {
  const queryClient = useQueryClient()
  const idsAtivos = new Set(sistemasAtivos.map((s) => s.id))
  const [marcados, setMarcados] = useState<Set<number>>(
    () => new Set((pacote?.sistemas ?? []).filter((s) => idsAtivos.has(s.id)).map((s) => s.id))
  )
  const desativados = (pacote?.sistemas ?? []).filter((s) => !idsAtivos.has(s.id))

  const salvar = useMutation({
    mutationFn: () => savePacote({ cargo, sistema_ids: [...marcados].sort((a, b) => a - b) }),
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ['acessos'] })
      toast('Pacote salvo.')
    },
    onError: (err: unknown) => toast(getErrorMessage(err, 'Erro ao salvar pacote.'), 'error'),
  })

  function alternar(id: number, marcado: boolean) {
    setMarcados((atual) => {
      const novo = new Set(atual)
      if (marcado) novo.add(id)
      else novo.delete(id)
      return novo
    })
  }

  return (
    <div className="space-y-4">
      <h2 className="text-base font-semibold">{cargo}</h2>
      {outros.length > 0 && (
        <div className="flex flex-col gap-1.5">
          <Label htmlFor="copiar-de">Copiar de outro cargo</Label>
          <Select
            value=""
            onValueChange={(origem) => {
              const ids = outros.find((p) => p.cargo === origem)?.sistemas.map((s) => s.id) ?? []
              setMarcados(new Set(ids.filter((id) => idsAtivos.has(id))))
            }}
          >
            <SelectTrigger id="copiar-de">
              <SelectValue placeholder="Escolha o cargo" />
            </SelectTrigger>
            <SelectContent>
              {outros.map((p) => (
                <SelectItem key={p.cargo} value={p.cargo}>
                  {p.cargo}
                </SelectItem>
              ))}
            </SelectContent>
          </Select>
        </div>
      )}
      <ul className="space-y-2">
        {sistemasAtivos.map((s) => (
          <li key={s.id} className="flex items-center gap-2">
            <Checkbox
              id={`pacote-sistema-${s.id}`}
              aria-label={s.nome}
              checked={marcados.has(s.id)}
              onCheckedChange={(v) => alternar(s.id, v)}
            />
            <Label htmlFor={`pacote-sistema-${s.id}`} className="cursor-pointer">
              {s.nome}
            </Label>
          </li>
        ))}
      </ul>
      {desativados.length > 0 && (
        <p className="text-sm text-muted-foreground">
          Sistemas desativados neste pacote (não geram tarefas): {desativados.map((s) => s.nome).join(', ')}
        </p>
      )}
      <Button onClick={() => salvar.mutate()} loading={salvar.isPending}>
        Salvar pacote
      </Button>
      {funcao && funcao.sem_acesso.length > 0 && <QuemFalta funcao={funcao} />}
    </div>
  )
}

function QuemFalta({ funcao }: { funcao: Funcao }) {
  const [todos, setTodos] = useState(false)
  const lista = todos ? funcao.sem_acesso : funcao.sem_acesso.slice(0, LIMITE_PESSOAS)
  return (
    <div className="border-t border-border pt-4">
      <h3 className="text-sm font-semibold">Quem ainda não tem tudo</h3>
      <p className="mt-0.5 text-xs text-muted-foreground">
        Pela ficha de acessos. Quem já usa o sistema mas não está na ficha também aparece aqui.
      </p>
      <ul className="mt-2 divide-y divide-border">
        {lista.map((p) => (
          <li key={p.colaborador_id} className="py-2">
            <Link
              to={`/colaboradores/${p.colaborador_id}?aba=acessos`}
              className="text-sm font-medium text-brand-text hover:underline"
            >
              {p.nome}
            </Link>
            <p className="text-xs text-muted-foreground">Falta {p.faltam.join(', ')}</p>
          </li>
        ))}
      </ul>
      {!todos && funcao.sem_acesso.length > LIMITE_PESSOAS && (
        <Button variant="ghost" size="sm" onClick={() => setTodos(true)}>
          Ver todos ({funcao.sem_acesso.length})
        </Button>
      )}
    </div>
  )
}
