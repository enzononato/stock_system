import { useState } from 'react'
import { useAuth } from '@/contexts/AuthContext'
import { Link, useNavigate, useLocation } from 'react-router-dom'
import { UserRound, LogOut, Menu, Moon, Search, Sun } from 'lucide-react'
import { Button } from '@/components/ui/button'
import { useTheme } from '@/lib/theme'
import { getVisibleNavGroups } from './navigation'

interface TopBarProps {
  /** Abre a gaveta de navegação mobile (abaixo do breakpoint `lg`). */
  onOpenMobileNav: () => void
  /** Abre a paleta de comandos (também acessível por Ctrl+K); é a única forma de busca no toque. */
  onOpenCommandPalette: () => void
}


export default function TopBar({ onOpenMobileNav, onOpenCommandPalette }: TopBarProps) {
  const { user, logout } = useAuth()
  const navigate = useNavigate()
  const { pathname } = useLocation()
  const destinos = getVisibleNavGroups(user?.role).flatMap((group) => group.items)
  const destinoAtual = destinos.find((item) => item.to === pathname)
    ?? destinos.filter((item) => item.to !== '/' && pathname.startsWith(item.to + '/'))
      .sort((a, b) => b.to.length - a.to.length)[0]
  const { theme, toggle } = useTheme()
  const [saindo, setSaindo] = useState(false)

  async function handleLogout() {
    if (saindo) return
    setSaindo(true)
    try {
      await logout()
      navigate('/login')
    } finally {
      setSaindo(false)
    }
  }

  return (
    <header className="workspace-topbar h-16 bg-surface border-b border-border px-4 sm:px-6 flex items-center justify-between gap-1 sm:gap-3 shrink-0 z-30">
      {/* Abre a gaveta de navegação — só existe abaixo de lg, onde a sidebar fixa some */}
      <Button
        variant="ghost"
        size="icon"
        onClick={onOpenMobileNav}
        aria-label="Abrir menu de navegação"
        className="lg:hidden text-muted-foreground hover:text-foreground shrink-0"
      >
        <Menu size={18} />
      </Button>

      <div className="hidden min-w-0 items-center gap-2 text-sm lg:flex">
        <span className="text-muted-foreground">Patrimônio</span>
        {destinoAtual && <><span aria-hidden="true" className="text-muted-foreground">/</span><span className="truncate font-medium">{destinoAtual.label}</span></>}
      </div>
      {user && (
        <div className="flex flex-1 min-w-0 items-center justify-end gap-1 sm:gap-2">
          <Button
            variant="outline"
            onClick={onOpenCommandPalette}
            aria-label="Buscar tela (Ctrl+K)"
            title="Buscar tela (Ctrl+K)"
            className="mr-auto lg:mr-3 h-10 w-10 shrink-0 px-0 sm:w-56 sm:justify-start sm:px-3 lg:w-72 text-muted-foreground"
          >
            <Search aria-hidden />
            <span className="hidden sm:inline">Buscar tela</span>
            <kbd className="ml-auto hidden sm:inline rounded border border-border px-1.5 text-xs">Ctrl K</kbd>
          </Button>

          <Link to="/perfil" aria-label="Abrir meu perfil" title="Meu perfil"
            className="flex min-w-0 items-center gap-2 rounded-md p-1 hover:bg-surface-alt sm:mr-2 sm:pr-3">
            <UserRound aria-hidden className="size-8 shrink-0 rounded-full bg-surface-alt p-1.5 text-brand-text" />
            <span className="hidden min-w-0 sm:block">
              <span className="block truncate max-w-[22vw] text-body-sm font-semibold">{user.email ?? user.username}</span>
              <span className="block text-xs text-muted-foreground">{user.role}</span>
            </span>
          </Link>

          <Button
            variant="ghost"
            size="icon"
            onClick={toggle}
            aria-label={theme === 'dark' ? 'Ativar modo claro' : 'Ativar modo escuro'}
            title={theme === 'dark' ? 'Modo claro' : 'Modo escuro'}
            className="text-muted-foreground hover:text-foreground"
          >
            {theme === 'dark' ? <Sun size={16} /> : <Moon size={16} />}
          </Button>

          <Button
            variant="ghost"
            size="icon"
            onClick={handleLogout}
            loading={saindo}
            aria-label="Sair do sistema"
            title="Sair do sistema"
            className="text-muted-foreground hover:text-destructive"
          >
            {!saindo && <LogOut size={16} />}
          </Button>
        </div>
      )}
    </header>
  )
}
