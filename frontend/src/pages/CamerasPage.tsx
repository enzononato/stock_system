import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { useMutation, useQuery, useQueryClient } from '@tanstack/react-query'
import { ArrowLeft, ChevronLeft, ChevronRight, Maximize, Minimize, PanelLeftClose, PanelLeftOpen, Pencil, Save, Trash2 } from 'lucide-react'
import {
  apagarTela,
  atualizarTela,
  criarTela,
  listarCameras,
  listarTelas,
  type Camera,
  type TelaCameras,
} from '@/api/cameras'
import { getResumoZabbix } from '@/api/zabbix'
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
import { RenomearCameraDialog } from '@/features/cameras/RenomearCameraDialog'
import { camerasNaRede, onlineNaRede } from '@/features/cameras/naRede'
import { SeletorCameras, TIPO_ARRASTO, iniciarArrasto } from '@/features/cameras/SeletorCameras'
import { DIVISOES, colocarNoQuadro, divisaoSalva, montarGrade, paginas, quantosQuadros, type Divisao } from '@/features/cameras/layout'
import { CHAVE_RESUMO, INTERVALO_LEITURA } from '@/features/monitoramento/monitoramento'
import { getErrorMessage } from '@/lib/api-error'
import { cn } from '@/lib/utils'

const TELA_LIVRE = 'livre'

const classeBarra =
  'flex h-8 items-center gap-1.5 rounded-sm px-2 text-xs font-medium text-white hover:bg-white/15 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring'

function chaveUltimaTela(usuarioId: number | undefined): string {
  return `cameras.ultimaTela.${usuarioId ?? 0}`
}

/** Em tela pequena a lista ocuparia tudo antes do vídeo: com uma tela salva, começa fechada. */
function cabeALista(): boolean {
  return typeof window.matchMedia !== 'function' || !window.matchMedia('(max-width: 1023px)').matches
}

export default function CamerasPage() {
  const { user, hasRole } = useAuth()
  const porteiro = hasRole('Portaria')
  const queryClient = useQueryClient()

  const consulta = useQuery({ queryKey: ['cameras'], queryFn: listarCameras, staleTime: 5 * 60_000 })
  const consultaTelas = useQuery({ queryKey: ['cameras', 'telas'], queryFn: listarTelas })
  // O Zabbix diz quais câmeras respondem na rede. Sem o vídeo, também dá a lista para marcar e salvar a tela.
  const consultaRede = useQuery({
    queryKey: CHAVE_RESUMO,
    queryFn: getResumoZabbix,
    enabled: !porteiro,
    refetchInterval: INTERVALO_LEITURA,
    retry: false,
  })
  const naRede = useMemo(
    () => (consulta.isError ? camerasNaRede(consultaRede.data?.equipamentos ?? []) : []),
    [consulta.isError, consultaRede.data]
  )
  const semVideo = naRede.length > 0
  const respondem = useMemo(() => onlineNaRede(consultaRede.data?.equipamentos ?? []), [consultaRede.data])
  /** O que o vídeo contou de cada câmera aberta; vale mais que o Zabbix, que lê de tempos em tempos. */
  const [sinais, setSinais] = useState<Record<string, boolean | undefined>>({})
  const onlineDe = (id: string) => sinais[id] ?? respondem.get(id)
  const mudarSinal = (id: string) => (online: boolean | undefined) =>
    setSinais((atuais) => (atuais[id] === online ? atuais : { ...atuais, [id]: online }))
  const avisoSemVideo = (id: string) => {
    if (!semVideo) return undefined
    const responde = respondem.get(id)
    if (responde === undefined) return 'Sem vídeo agora.'
    return `Sem vídeo agora. A câmera ${responde ? 'responde' : 'também não responde'} na rede.`
  }
  const cameras = useMemo<Camera[]>(() => (semVideo ? naRede : consulta.data ?? []), [semVideo, naRede, consulta.data])
  const listaPronta = consulta.isSuccess || semVideo
  const telas = useMemo(() => consultaTelas.data ?? [], [consultaTelas.data])
  const porId = useMemo(() => new Map(cameras.map((c) => [c.id, c])), [cameras])

  const [selecionadas, setSelecionadas] = useState<string[]>([])
  const [divisao, setDivisao] = useState<Divisao>('todas')
  const [telaAberta, setTelaAberta] = useState<TelaCameras | null>(null)
  const [sozinhaId, setSozinhaId] = useState<string | null>(null)
  const [renomeando, setRenomeando] = useState<Camera | null>(null)
  /** Câmera que está trocando de lugar pelo botão: o próximo quadro clicado é o novo lugar. */
  const [movendoId, setMovendoId] = useState<string | null>(null)
  const [quadroSobre, setQuadroSobre] = useState<number | null>(null)
  const [listaAberta, setListaAberta] = useState(true)
  const [paginaPedida, setPagina] = useState(0)
  const [iniciada, setIniciada] = useState(false)
  const [salvando, setSalvando] = useState(false)
  const [nomeNovo, setNomeNovo] = useState('')
  const [confirmarApagar, setConfirmarApagar] = useState(false)

  const grade = useRef<HTMLDivElement>(null)
  const [telaCheia, setTelaCheia] = useState(false)
  const podeTelaCheia = typeof document !== 'undefined' && !!document.fullscreenEnabled

  const mudarSelecao = useCallback((ids: string[]) => {
    setSelecionadas(ids)
    setMovendoId(null)
  }, [])

  const abrirTela = useCallback(
    (tela: TelaCameras) => {
      // Câmeras que saíram da lista (ou deixaram de ser liberadas) são ignoradas.
      const ids = tela.cameras.filter((id) => porId.has(id))
      setSelecionadas(ids)
      setDivisao(divisaoSalva(tela.divisao, tela.cameras.length))
      setTelaAberta(tela)
      setSozinhaId(null)
      setMovendoId(null)
      localStorage.setItem(chaveUltimaTela(user?.id), String(tela.id))
    },
    [porId, user?.id]
  )

  // Primeira montagem: a última tela usada neste computador. Sem ela, nada vem marcado.
  useEffect(() => {
    if (iniciada || !listaPronta || consultaTelas.isLoading) return
    const ultima = Number(localStorage.getItem(chaveUltimaTela(user?.id)))
    const tela = telas.find((t) => t.id === ultima)
    if (tela) {
      abrirTela(tela)
      setListaAberta(cabeALista())
    }
    setIniciada(true)
  }, [iniciada, listaPronta, consultaTelas.isLoading, telas, user?.id, abrirTela])

  useEffect(() => {
    const aoMudar = () => setTelaCheia(!!grade.current && document.fullscreenElement === grade.current)
    document.addEventListener('fullscreenchange', aoMudar)
    return () => document.removeEventListener('fullscreenchange', aoMudar)
  }, [])

  // Câmera aberta sozinha; vem de `porId` para acompanhar uma troca de nome.
  const sozinha = sozinhaId ? porId.get(sozinhaId) : undefined

  const passarCamera = useCallback(
    (passo: 1 | -1) =>
      setSozinhaId((atual) => {
        if (!atual) return atual
        // Aberta pela lista sem estar na tela (-1): a próxima é a primeira da tela.
        const i = selecionadas.indexOf(atual)
        if (i < 0) return selecionadas[passo > 0 ? 0 : selecionadas.length - 1] ?? atual
        return selecionadas[(i + passo + selecionadas.length) % selecionadas.length]
      }),
    [selecionadas]
  )

  useEffect(() => {
    // Com o diálogo de nome aberto, as teclas são dele.
    if (!sozinha || renomeando) return
    const aoTeclar = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setSozinhaId(null)
      else if (e.key === 'ArrowRight') passarCamera(1)
      else if (e.key === 'ArrowLeft') passarCamera(-1)
    }
    document.addEventListener('keydown', aoTeclar)
    return () => document.removeEventListener('keydown', aoTeclar)
  }, [sozinha, renomeando, passarCamera])

  useEffect(() => {
    if (!movendoId) return
    const aoTeclar = (e: KeyboardEvent) => e.key === 'Escape' && setMovendoId(null)
    document.addEventListener('keydown', aoTeclar)
    return () => document.removeEventListener('keydown', aoTeclar)
  }, [movendoId])

  const porNoQuadro = (id: string, quadro: number) => {
    setSelecionadas((atuais) => colocarNoQuadro(atuais, id, quadro))
    setMovendoId(null)
  }

  const alternarTelaCheia = () => {
    if (document.fullscreenElement) void document.exitFullscreen()
    else void grade.current?.requestFullscreen()
  }

  const totalQuadros = quantosQuadros(divisao, selecionadas.length)

  const salvar = useMutation({
    mutationFn: async (nome: string) => {
      const dados = { nome, divisao: totalQuadros, cameras: selecionadas }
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

  const totalPaginas = paginas(selecionadas.length, totalQuadros)
  const pagina = Math.min(paginaPedida, totalPaginas - 1)
  const primeiro = pagina * totalQuadros
  const quadros = Array.from({ length: totalQuadros }, (_, i) => porId.get(selecionadas[primeiro + i] ?? ''))
  const medidas = montarGrade(totalQuadros)

  return (
    <div className="space-y-5">
      <PageHeader
        title="Câmeras"
        description="Marque as câmeras que quer ver e salve a tela. Clique em uma câmera para abrir só ela; arraste para mudar de lugar."
      />

      {(consulta.isLoading || (consulta.isError && consultaRede.isLoading)) && <LoadingState />}
      {consulta.isError && !semVideo && !consultaRede.isLoading && (
        <ErrorState
          error={consulta.error}
          title="O vídeo das câmeras não está disponível"
          onRetry={() => consulta.refetch()}
          className="min-h-[50vh]"
        />
      )}
      {semVideo && (
        <div role="alert" className="surface-panel flex flex-wrap items-center gap-x-4 gap-y-2 px-4 py-3 text-sm">
          <p className="min-w-0 flex-1 basis-72">
            <span className="font-semibold">O vídeo das câmeras não está disponível.</span>{' '}
            {getErrorMessage(consulta.error, '')} Você já pode marcar as câmeras e salvar a tela.
          </p>
          <Button type="button" variant="outline" size="sm" loading={consulta.isFetching} onClick={() => consulta.refetch()}>
            Tentar de novo
          </Button>
        </div>
      )}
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

      {cameras.length > 0 && (
        <div className={cn('grid gap-4', listaAberta && 'lg:grid-cols-[16rem_minmax(0,1fr)]')}>
          {listaAberta && (
            <aside className="surface-panel flex max-h-[75vh] flex-col p-3" aria-label="Escolher câmeras">
              <SeletorCameras
                cameras={cameras}
                selecionadas={selecionadas}
                aoMudar={mudarSelecao}
                aoExpandir={(c) => setSozinhaId(c.id)}
                onlineDe={onlineDe}
                aoRenomear={porteiro || semVideo ? undefined : setRenomeando}
              />
            </aside>
          )}

          <section className="min-w-0 space-y-3" aria-label="Central de câmeras">
            <div className="flex flex-wrap items-center gap-2">
              <Button type="button" variant="ghost" size="sm" className="lg:hidden" onClick={() => setListaAberta((aberta) => !aberta)}>
                {listaAberta ? (
                  <PanelLeftClose className="size-4" aria-hidden="true" />
                ) : (
                  <PanelLeftOpen className="size-4" aria-hidden="true" />
                )}
                {listaAberta ? 'Esconder lista' : 'Mostrar lista'}
              </Button>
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

              <div role="group" aria-label="Quantidade de câmeras" className="flex flex-wrap items-center gap-1 sm:ml-auto">
                {(['todas', ...DIVISOES] as const).map((d) => (
                  <button
                    key={d}
                    type="button"
                    aria-pressed={d === divisao}
                    aria-label={d === 'todas' ? 'Mostrar todas as marcadas' : d === 1 ? 'Mostrar 1 câmera' : `Mostrar ${d} câmeras`}
                    title={d === 'todas' ? 'Um quadro para cada câmera marcada, sem sobrar espaço' : undefined}
                    onClick={() => {
                      setDivisao(d)
                      setPagina(0)
                      setSozinhaId(null)
                      setMovendoId(null)
                    }}
                    className={cn(
                      'h-8 min-w-8 rounded-sm border px-2 text-sm font-medium transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring',
                      d === divisao
                        ? 'border-primary bg-primary text-primary-foreground'
                        : 'border-border bg-surface-alt text-foreground hover:bg-muted'
                    )}
                  >
                    {d === 'todas' ? 'Todas' : d}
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

            {movendoId && !sozinha && (
              <p role="status" className="flex flex-wrap items-center gap-2 text-sm">
                Clique no novo lugar de {porId.get(movendoId)?.nome}.
                <Button type="button" variant="ghost" size="sm" onClick={() => setMovendoId(null)}>
                  Cancelar
                </Button>
              </p>
            )}

            <div ref={grade} className={cn('relative bg-black', telaCheia ? 'h-screen w-screen' : 'rounded-sm')}>
              {sozinha ? (
                <div className={cn('flex flex-col', telaCheia && 'h-full')}>
                  <div className="flex flex-wrap items-center gap-1 px-1.5 py-1 text-white">
                    <button type="button" onClick={() => setSozinhaId(null)} className={classeBarra}>
                      <ArrowLeft className="size-4" aria-hidden="true" />
                      Voltar à grade
                    </button>
                    <span className="min-w-0 flex-1 truncate px-2 text-sm font-semibold">{sozinha.nome}</span>
                    {/* Em tela cheia o diálogo ficaria atrás do vídeo. */}
                    {!porteiro && !semVideo && !telaCheia && (
                      <button type="button" onClick={() => setRenomeando(sozinha)} className={classeBarra}>
                        <Pencil className="size-4" aria-hidden="true" />
                        Renomear
                      </button>
                    )}
                    {selecionadas.length > 1 && (
                      <>
                        <button
                          type="button"
                          onClick={() => passarCamera(-1)}
                          aria-label="Câmera anterior"
                          title="Câmera anterior"
                          className={classeBarra}
                        >
                          <ChevronLeft className="size-4" aria-hidden="true" />
                        </button>
                        <button
                          type="button"
                          onClick={() => passarCamera(1)}
                          aria-label="Próxima câmera"
                          title="Próxima câmera"
                          className={classeBarra}
                        >
                          <ChevronRight className="size-4" aria-hidden="true" />
                        </button>
                      </>
                    )}
                  </div>
                  <div className={telaCheia ? 'min-h-0 flex-1' : 'aspect-video'}>
                    <QuadroCamera
                      src={`${sozinha.id}_hd`}
                      nome={sozinha.nome}
                      permiteSom={!porteiro}
                      semVideo={avisoSemVideo(sozinha.id)}
                      online={onlineDe(sozinha.id)}
                      aoMudarSinal={mudarSinal(sozinha.id)}
                      className="h-full w-full"
                    />
                  </div>
                </div>
              ) : (
                <ul
                  role="list"
                  aria-label="Grade de câmeras"
                  className={cn('grid gap-0.5', telaCheia && 'h-full')}
                  style={{
                    gridTemplateColumns: `repeat(${medidas.faixas}, minmax(0, 1fr))`,
                    gridTemplateRows: `repeat(${medidas.linhas}, minmax(0, 1fr))`,
                    ...(telaCheia ? {} : { aspectRatio: `${16 * medidas.colunas} / ${9 * medidas.linhas}` }),
                  }}
                >
                  {quadros.map((camera, i) => (
                    <li
                      key={camera ? camera.id : `vazio-${i}`}
                      className="relative min-h-0 min-w-0"
                      style={{ gridColumn: `span ${medidas.larguras[i]}` }}
                      onDragOver={(e) => {
                        if (!e.dataTransfer.types.includes(TIPO_ARRASTO)) return
                        e.preventDefault()
                        setQuadroSobre(i)
                      }}
                      onDragLeave={() => setQuadroSobre((atual) => (atual === i ? null : atual))}
                      onDrop={(e) => {
                        setQuadroSobre(null)
                        const id = e.dataTransfer.getData(TIPO_ARRASTO)
                        if (!porId.has(id)) return
                        e.preventDefault()
                        porNoQuadro(id, primeiro + i)
                      }}
                    >
                      {camera ? (
                        <QuadroCamera
                          src={camera.id}
                          nome={camera.nome}
                          semVideo={avisoSemVideo(camera.id)}
                          online={onlineDe(camera.id)}
                          aoMudarSinal={mudarSinal(camera.id)}
                          aoClicar={() => setSozinhaId(camera.id)}
                          aoArrastar={(e) => iniciarArrasto(e, camera.id)}
                          aoMover={() => setMovendoId(camera.id)}
                          className="h-full w-full"
                        />
                      ) : (
                        <div className="grid h-full place-items-center text-xs text-white/40">Quadro vazio</div>
                      )}
                      {quadroSobre === i && (
                        <div className="pointer-events-none absolute inset-0 border-4 border-primary" aria-hidden="true">
                          <div className="h-full bg-primary opacity-30" />
                        </div>
                      )}
                      {movendoId && (
                        <button
                          type="button"
                          onClick={() => porNoQuadro(movendoId, primeiro + i)}
                          aria-label={`Colocar no quadro ${primeiro + i + 1}`}
                          className="absolute inset-0 grid place-items-center border border-white/40 bg-black/50 text-sm font-semibold text-white hover:bg-primary hover:text-primary-foreground focus-visible:outline-none focus-visible:ring-4 focus-visible:ring-inset focus-visible:ring-ring"
                        >
                          {camera?.id === movendoId ? 'Deixar aqui' : 'Colocar aqui'}
                        </button>
                      )}
                    </li>
                  ))}
                </ul>
              )}
              {!sozinha && selecionadas.length === 0 && (
                <p className="pointer-events-none absolute inset-0 grid place-items-center px-4 text-center">
                  <span className="rounded-sm bg-white px-4 py-2 text-sm font-medium text-black">
                    Marque na lista as câmeras que quer ver.
                  </span>
                </p>
              )}
            </div>

            {!sozinha && totalPaginas > 1 && (
              <div className="flex items-center justify-center gap-2">
                <Button type="button" variant="outline" size="sm" aria-label="Página anterior" disabled={pagina === 0} onClick={() => setPagina(pagina - 1)}>
                  <ChevronLeft className="size-4" aria-hidden="true" />
                </Button>
                <span className="text-sm text-muted-foreground">Página {pagina + 1} de {totalPaginas}</span>
                <Button type="button" variant="outline" size="sm" aria-label="Próxima página" disabled={pagina + 1 >= totalPaginas} onClick={() => setPagina(pagina + 1)}>
                  <ChevronRight className="size-4" aria-hidden="true" />
                </Button>
              </div>
            )}
          </section>
        </div>
      )}

      <RenomearCameraDialog camera={renomeando} aoFechar={() => setRenomeando(null)} />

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
