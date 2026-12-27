import { Suspense, useCallback, useEffect, useRef, useState } from 'react'
import { Outlet, Navigate, useLocation } from 'react-router-dom'
import { useAuth } from '@/contexts/AuthContext'
import Sidebar from './Sidebar'
import TopBar from './TopBar'
import { CommandPalette } from './CommandPalette'
import { PAPEL_PORTARIA, ROTAS_PORTARIA } from './navigation'
import { AvisoDeFalha } from './AvisoDeFalha'
import { FalhaDeTela } from './FalhaDeTela'
import { Button } from '@/components/ui/button'
import { LoadingState } from '@/components/ui/StateBlocks'
import { Loader2, X } from 'lucide-react'

export default function AppLayout() {
  const { user, isLoading } = useAuth()
  const location = useLocation()

  // Gaveta de navegação mobile (abaixo de `lg`) — acima de `lg` a sidebar
  // continua fixa e este estado não tem efeito nenhum (Task 8, Step 1).
  const [mobileNavOpen, setMobileNavOpen] = useState(false)
  const [commandPaletteOpen, setCommandPaletteOpen] = useState(false)

  // Foco da gaveta (aria-modal): ao abrir vai para "Fechar menu"; ao fechar (Escape, botão,
  // clique fora ou navegação) volta para quem abriu.
  const fecharMenuRef = useRef<HTMLButtonElement>(null)
  const focoAnteriorRef = useRef<HTMLElement | null>(null)
  const abrirGaveta = useCallback(() => {
    focoAnteriorRef.current = document.activeElement as HTMLElement | null
    setMobileNavOpen(true)
  }, [])
  useEffect(() => {
    if (!mobileNavOpen) return
    fecharMenuRef.current?.focus()
    return () => {
      focoAnteriorRef.current?.focus()
    }
  }, [mobileNavOpen])

  // Quem rola é o <main>, não a janela: ao trocar de tela, ela abre do começo.
  const conteudoRef = useRef<HTMLElement>(null)
  useEffect(() => {
    conteudoRef.current?.scrollTo?.(0, 0)
  }, [location.pathname])

  // 1ª forma de fechar a gaveta: navegar para outra tela.
  useEffect(() => {
    setMobileNavOpen(false)
  }, [location.pathname])

  // 2ª forma de fechar a gaveta: Escape. (O clique fora é tratado pelo
  // próprio overlay escurecido, mais abaixo.)
  useEffect(() => {
    if (!mobileNavOpen) return
    function handleKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape') setMobileNavOpen(false)
    }
    window.addEventListener('keydown', handleKeyDown)
    return () => window.removeEventListener('keydown', handleKeyDown)
  }, [mobileNavOpen])

  // Com a gaveta aberta, o conteúdo atrás não deve rolar.
  useEffect(() => {
    if (!mobileNavOpen) return
    const overflowOriginal = document.body.style.overflow
    document.body.style.overflow = 'hidden'
    return () => {
      document.body.style.overflow = overflowOriginal
    }
  }, [mobileNavOpen])

  if (isLoading) {
    return (
      <div className="flex h-dvh items-center justify-center bg-background">
        <div className="flex flex-col items-center gap-4">
          <Loader2 className="h-8 w-8 animate-spin text-muted-foreground" />
          <p className="text-body-sm text-muted-foreground">Carregando sistema...</p>
        </div>
      </div>
    )
  }

  if (!user) return <Navigate to="/login" replace />

  // O Agente de portaria só vê as câmeras: qualquer outra tela (inclusive a inicial) leva a elas.
  if (user.role === PAPEL_PORTARIA && !ROTAS_PORTARIA.includes(location.pathname)) {
    return <Navigate to="/cameras" replace />
  }

  return (
    <div className="flex h-dvh bg-background text-foreground overflow-hidden font-sans">
      {/* Sidebar fixa — só a partir de `lg` */}
      <Sidebar className="hidden lg:flex" />

      {/* Gaveta mobile — some a partir de `lg`, sobre um overlay escurecido.
          O container precisa ser `flex`: um <div> em bloco comum ocuparia
          100% da largura mesmo só querendo abrigar a sidebar de w-64,
          ficando por cima do overlay (mesmo z-index) e roubando o clique
          que deveria fechar a gaveta na área escurecida ao lado dela. Como
          item de flex (sem flex-grow), o wrapper encolhe para a largura do
          conteúdo (a própria Sidebar), deixando o resto da área para o
          overlay clicável. */}
      {mobileNavOpen && (
        <div className="fixed inset-0 z-40 flex lg:hidden">
          <div
            className="absolute inset-0 bg-black/50"
            aria-hidden="true"
            onClick={() => setMobileNavOpen(false)}
          />
          <div
            role="dialog"
            aria-modal="true"
            aria-label="Menu de navegação"
            className="relative h-full"
          >
            <Sidebar onNavigate={() => setMobileNavOpen(false)} />
            <Button
              variant="ghost"
              size="icon"
              ref={fecharMenuRef}
              onClick={() => setMobileNavOpen(false)}
              aria-label="Fechar menu"
              className="absolute right-2 top-2 text-sidebar-muted hover:bg-sidebar-accent hover:text-sidebar-foreground"
            >
              <X size={18} />
            </Button>
          </div>
        </div>
      )}

      <div className="flex flex-col flex-1 min-w-0">
        <TopBar
          onOpenMobileNav={abrirGaveta}
          onOpenCommandPalette={() => setCommandPaletteOpen(true)}
        />
        <main ref={conteudoRef} className="relative min-w-0 flex-1 overflow-y-auto overflow-x-hidden p-4 sm:p-6 lg:p-8">
          <div className="page-container-dense">
            <AvisoDeFalha />
            <FalhaDeTela key={location.pathname}>
              <Suspense fallback={<LoadingState />}>
                <Outlet />
              </Suspense>
            </FalhaDeTela>
          </div>
        </main>
      </div>

      <CommandPalette open={commandPaletteOpen} onOpenChange={setCommandPaletteOpen} />
    </div>
  )
}
