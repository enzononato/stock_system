import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { ArrowLeft, Maximize, Minimize, Save, Trash2 } from 'lucide-react'
import {
  apagarTela,
  atualizarTela,
  criarTela,
  listarCameras,
  listarTelas,
  type Camera,
  type TelaCameras,
} from '@/api/cameras'
import { PageHeader } from '@/components/layout/PageHeader'
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from '@/components/ui/alert-dialog'
import { Button } from '@/components/ui/button'
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from '@/components/ui/dialog'
import { Input } from '@/components/ui/input'
import { Label } from '@/components/ui/label'
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select'
import { EmptyState, ErrorState, LoadingState } from '@/components/ui/StateBlocks'
import { toast } from '@/components/ui/toast'
import { useAuth } from '@/contexts/AuthContext'
import { QuadroCamera } from '@/features/cameras/QuadroCamera'
import { SeletorCameras } from '@/features/cameras/SeletorCameras'
import { DIVISOES, colunas, divisaoAutomatica, type Divisao } from '@/features/cameras/layout'
import { getErrorMessage } from '@/lib/api-error'
import { cn } from '@/lib/utils'

/** Começo sem tela salva: as primeiras câmeras da primeira cidade, até 4. */
const INICIAIS = 4
const TELA_LIVRE = 'livre'

function chaveUltimaTela(usuarioId: number | undefined): string {
  return `cameras.ultimaTela.${usuarioId ?? 0}`
}

/** Divisão pedida, mas nunca menor do que a quantidade de câmeras. */
function paraDivisao(valor: number, quantidade: number): Divisao {
  const pedida = DIVISOES.find((d) => d === valor) ?? 1
  return pedida >= quantidade ? pedida : divisaoAutomatica(quantidade)
}

export default function CamerasPage() {
  const { user, hasRole } = useAuth()
  const porteiro = hasRole('Portaria')
  const queryClient = useQueryClient()

  const consulta = useQuery({ queryKey: ['cameras'], queryFn: listarCameras, staleTime: 5 * 60_000 })
  const consultaTelas = useQuery({ queryKey: ['cameras', 'telas'], queryFn: listarTelas })
  const cameras = useMemo(() => consulta.data ?? [], [consulta.data])
  const telas = useMemo(() => consultaTelas.data ?? [], [consultaTelas.data])
  const porId = useMemo(() => new Map(cameras.map((c) => [c.id, c])), [cameras])

  const [selecionadas, setSelecionadas] = useState<string[]>([])
  const [divisao, setDivisao] = useState<Divisao>(1)
  const [telaAberta, setTelaAberta] = useState<TelaCameras | null>(null)
  const [sozinha, setSozinha] = useState<Camera | null>(null)
  const [iniciada, setIniciada] = useState(false)
  const [salvando, setSalvando] = useState(false)
  const [nomeNovo, setNomeNovo] = useState('')
  const [confirmarApagar, setConfirmarApagar] = useState(false)

  const grade = useRef<HTMLDivElement>(null)
  const [telaCheia, setTelaCheia] = useState(false)
  const podeTelaCheia = typeof document !== 'undefined' && !!document.fullscreenEnabled

  const mudarSelecao = useCallback((ids: string[]) => {
    setSelecionadas(ids)
    setDivisao(divisaoAutomatica(ids.length))
  }, [])

  const abrirTela = useCallback(
    (tela: TelaCameras) => {
      // Câmeras que saíram da lista (ou deixaram de ser liberadas) são ignoradas.
      const ids = tela.cameras.filter((id) => porId.has(id))
      setSelecionadas(ids)
      setDivisao(paraDivisao(tela.divisao, ids.length))
      setTelaAberta(tela)
      setSozinha(null)
      localStorage.setItem(chaveUltimaTela(user?.id), String(tela.id))
    },
    [porId, user?.id]
  )

  // Primeira montagem: a última tela usada neste computador, ou as primeiras câmeras.
  useEffect(() => {
    if (iniciada || !consulta.isSuccess || consultaTelas.isLoading) return
    const ultima = Number(localStorage.getItem(chaveUltimaTela(user?.id)))
    const tela = telas.find((t) => t.id === ultima)
    if (tela) abrirTela(tela)
    else if (cameras.length > 0) {
      const primeiras = cameras.filter((c) => c.grupo === cameras[0].grupo).slice(0, INICIAIS)
      mudarSelecao(primeiras.map((c) => c.id))
    }
    setIniciada(true)
  }, [iniciada, consulta.isSuccess, consultaTelas.isLoading, telas, cameras, user?.id, abrirTela, mudarSelecao])

  useEffect(() => {
    const aoMudar = () => setTelaCheia(!!grade.current && document.fullscreenElement === grade.current)
    document.addEventListener('fullscreenchange', aoMudar)
    return () => document.removeEventListener('fullscreenchange', aoMudar)
  }, [])

  useEffect(() => {
    if (!sozinha) return
    const aoTeclar = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setSozinha(null)
    }
    document.addEventListener('keydown', aoTeclar)
    return () => document.removeEventListener('keydown', aoTeclar)
  }, [sozinha])

  const alternarTelaCheia = () => {
    if (document.fullscreenElement) void document.exitFullscreen()
    else void grade.current?.requestFullscreen()
  }

  const salvar = useMutation({
    mutationFn: async (nome: string) => {
      const dados = { nome, divisao, cameras: selecionadas }
      const mesmaTela = telaAberta && telaAberta.nome.toLowerCase() === nome.toLowerCase()
      return mesmaTela ? atualizarTela(telaAberta.id, dados) : criarTela(dados)
    },
    onSuccess: (tela) => {
      void queryClient.invalidateQueries({ queryKey: ['cameras', 'telas'] })
      setTelaAberta(tela)
      localStorage.setItem(chaveUltimaTela(user?.id), String(tela.id))
      setSalvando(false)
      toast(`Tela "${tela.nome}" salva.`)
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível salvar a tela.'), 'error'),
  })

  const apagar = useMutation({
    mutationFn: (tela: TelaCameras) => apagarTela(tela.id),
    onSuccess: (_, tela) => {
      void queryClient.invalidateQueries({ queryKey: ['cameras', 'telas'] })
      toast(`Tela "${tela.nome}" apagada.`)
      setTelaAberta(null)
      localStorage.removeItem(chaveUltimaTela(user?.id))
    },
    onError: (erro) => toast(getErrorMessage(erro, 'Não foi possível apagar a tela.'), 'error'),
  })

  const quadros = Array.from({ length: divisao }, (_, i) => porId.get(selecionadas[i] ?? ''))
  const n = colunas(divisao)

  return (
    <div className="space-y-5">
      <PageHeader
        eyebrow="Segurança"
        eyebrowDetail="Ao vivo"
        title="Câmeras"
        description="Marque as câmeras que quer ver e salve a tela. Gire a roda do mouse sobre uma câmera para dar zoom; dois cliques mostram só ela."
      />

      {consulta.isLoading && <LoadingState />}
      {consulta.isError && <ErrorState error={consulta.error} onRetry={() => consulta.refetch()} />}
      {consulta.isSuccess && cameras.length === 0 && (
        <EmptyState
          title="Nenhuma câmera disponível"
          description={
            porteiro
              ? 'Peça ao Gestor para liberar as câmeras da sua cidade.'
              : 'A lista vem do computador das câmeras, no CPD.'
          }
        />
      )}

      {consulta.isSuccess && cameras.length > 0 && (
        <div className="grid gap-4 lg:grid-cols-[16rem_minmax(0,1fr)]">
          <aside className="surface-panel flex max-h-[75vh] flex-col p-3" aria-label="Escolher câmeras">
            <SeletorCameras cameras={cameras} selecionadas={selecionadas} aoMudar={mudarSelecao} />
          </aside>

          <section className="min-w-0 space-y-3" aria-label="Central de câmeras">
            <div className="flex flex-wrap items-center gap-2">
              <Select
                value={telaAberta ? String(telaAberta.id) : TELA_LIVRE}
                onValueChange={(v) => {
                  if (v === TELA_LIVRE) {
                    setTelaAberta(null)
                    localStorage.removeItem(chaveUltimaTela(user?.id))
                    return
                  }
                  const tela = telas.find((t) => String(t.id) === v)
                  if (tela) abrirTela(tela)
                }}
              >
                <SelectTrigger className="h-9 w-56" aria-label="Tela salva">
                  <SelectValue placeholder="Tela salva" />
                </SelectTrigger>
                <SelectContent>
                  <SelectItem value={TELA_LIVRE}>Tela sem nome</SelectItem>
                  {telas.map((t) => (
                    <SelectItem key={t.id} value={String(t.id)}>
                      {t.nome}
                    </SelectItem>
                  ))}
                </SelectContent>
              </Select>
              <Button
                type="button"
                variant="outline"
                size="sm"
                disabled={selecionadas.length === 0}
                onClick={() => {
                  setNomeNovo(telaAberta?.nome ?? '')
                  setSalvando(true)
                }}
              >
                <Save className="size-4" aria-hidden="true" />
                Salvar tela
              </Button>
              {telaAberta && (
                <Button type="button" variant="ghost" size="sm" onClick={() => setConfirmarApagar(true)}>
                  <Trash2 className="size-4" aria-hidden="true" />
                  Apagar tela
                </Button>
              )}

              <div role="group" aria-label="Divisão da tela" className="ml-auto flex items-center gap-1">
                {DIVISOES.map((d) => (
                  <button
                    key={d}
                    type="button"
                    aria-pressed={d === divisao}
                    aria-label={`Dividir em ${d}`}
                    disabled={d < selecionadas.length}
                    onClick={() => setDivisao(d)}
                    title={d < selecionadas.length ? `Há mais de ${d} câmeras marcadas` : `Dividir em ${d}`}
                    className={cn(
                      'h-8 min-w-8 rounded-sm border px-2 text-sm font-medium transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring disabled:cursor-not-allowed disabled:opacity-40',
                      d === divisao
                        ? 'border-primary bg-primary text-primary-foreground'
                        : 'border-border bg-surface-alt text-foreground hover:bg-muted'
                    )}
                  >
                    {d}
                  </button>
                ))}
                {podeTelaCheia && (
                  <Button type="button" variant="outline" size="sm" onClick={alternarTelaCheia} className="ml-1">
                    {telaCheia ? (
                      <Minimize className="size-4" aria-hidden="true" />
                    ) : (
                      <Maximize className="size-4" aria-hidden="true" />
                    )}
                    {telaCheia ? 'Sair da tela cheia' : 'Tela cheia'}
                  </Button>
                )}
              </div>
            </div>

            <div ref={grade} className={cn('relative bg-black', telaCheia ? 'h-screen w-screen' : 'rounded-sm')}>
              {sozinha ? (
                <div className={cn('relative', telaCheia ? 'h-full' : 'aspect-video')}>
                  <QuadroCamera
                    src={`${sozinha.id}_hd`}
                    nome={sozinha.nome}
                    permiteSom={!porteiro}
                    aoDuploClique={() => setSozinha(null)}
                    className="h-full w-full"
                  />
                  <button
                    type="button"
                    onClick={() => setSozinha(null)}
                    className="absolute left-1.5 top-1.5 flex items-center gap-1 rounded-sm bg-black/70 px-2 py-1 text-xs font-medium text-white hover:bg-black/85 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                  >
                    <ArrowLeft className="size-3.5" aria-hidden="true" />
                    Voltar à grade
                  </button>
                </div>
              ) : (
                <ul
                  role="list"
                  aria-label="Grade de câmeras"
                  className={cn('grid gap-0.5', telaCheia && 'h-full')}
                  style={{
                    gridTemplateColumns: `repeat(${n}, minmax(0, 1fr))`,
                    ...(telaCheia ? { gridTemplateRows: `repeat(${n}, minmax(0, 1fr))` } : {}),
                  }}
                >
                  {quadros.map((camera, i) => (
                    <li key={camera ? camera.id : `vazio-${i}`} className={cn('min-h-0', !telaCheia && 'aspect-video')}>
                      {camera ? (
                        <QuadroCamera
                          src={camera.id}
                          nome={camera.nome}
                          aoDuploClique={() => setSozinha(camera)}
                          className="h-full w-full"
                        />
                      ) : (
                        <div className="grid h-full place-items-center text-xs text-white/40">Quadro vazio</div>
                      )}
                    </li>
                  ))}
                </ul>
              )}
            </div>
          </section>
        </div>
      )}

      <Dialog open={salvando} onOpenChange={setSalvando}>
        <DialogContent>
          <DialogHeader>
            <DialogTitle>Salvar tela</DialogTitle>
            <DialogDescription>
              Com o mesmo nome, a tela aberta é atualizada; com outro nome, vira uma tela nova.
            </DialogDescription>
          </DialogHeader>
          <form
            id="form-salvar-tela"
            onSubmit={(e) => {
              e.preventDefault()
              if (nomeNovo.trim()) salvar.mutate(nomeNovo.trim())
            }}
            className="space-y-2"
          >
            <Label htmlFor="nome-tela">Nome da tela</Label>
            <Input
              id="nome-tela"
              value={nomeNovo}
              maxLength={60}
              onChange={(e) => setNomeNovo(e.target.value)}
              placeholder="Ex.: Portaria Juazeiro"
              autoFocus
            />
          </form>
          <DialogFooter>
            <Button type="button" variant="outline" onClick={() => setSalvando(false)}>
              Cancelar
            </Button>
            <Button type="submit" form="form-salvar-tela" disabled={!nomeNovo.trim()} loading={salvar.isPending}>
              Salvar
            </Button>
          </DialogFooter>
        </DialogContent>
      </Dialog>

      <AlertDialog open={confirmarApagar} onOpenChange={setConfirmarApagar}>
        <AlertDialogContent>
          <AlertDialogHeader>
            <AlertDialogTitle>Apagar a tela "{telaAberta?.nome}"?</AlertDialogTitle>
            <AlertDialogDescription>As câmeras continuam na tela até você trocar a seleção.</AlertDialogDescription>
          </AlertDialogHeader>
          <AlertDialogFooter>
            <AlertDialogCancel>Cancelar</AlertDialogCancel>
            <AlertDialogAction onClick={() => telaAberta && apagar.mutate(telaAberta)}>Apagar</AlertDialogAction>
          </AlertDialogFooter>
        </AlertDialogContent>
      </AlertDialog>
    </div>
  )
}
