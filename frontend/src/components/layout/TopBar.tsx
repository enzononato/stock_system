import { useState } from 'react'
import { useAuth } from '@/contexts/AuthContext'
import { Link, useLocation, useNavigate } from 'react-router-dom'
import { LogOut, Menu, Moon, Plus, Search, Sun } from 'lucide-react'
import { Button } from '@/components/ui/button'
import {
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuTrigger,
} from '@/components/ui/dropdown-menu'
import { SinoAlertas } from '@/features/alertas/SinoAlertas'
import { useTheme } from '@/lib/theme'
import { getVisibleAcoes, localizarRota } from './navigation'

interface TopBarProps {
  /** Abre a gaveta de navegação mobile (abaixo do breakpoint `lg`). */
  onOpenMobileNav: () => void
  /** Abre a paleta de comandos (também acessível por Ctrl+K); é a única forma de busca no toque. */
  onOpenCommandPalette: () => void
}

/** Onde a pessoa está, a busca, o que ela pode criar e a conta dela. */
export default function TopBar({ onOpenMobileNav, onOpenCommandPalette }: TopBarProps) {
  const { user, logout } = useAuth()
  const navigate = useNavigate()
  const { pathname } = useLocation()
  const { theme, toggle } = useTheme()
  const [saindo, setSaindo] = useState(false)
  const lugar = localizarRota(pathname)
  const acoes = getVisibleAcoes(user?.role)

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
    <header className="z-30 flex h-14 shrink-0 items-center gap-2 border-b border-border bg-surface px-4 sm:gap-3 sm:px-6 lg:px-8">
      {/* Abre a gaveta de navegação — só existe abaixo de lg, onde o menu fixo some */}
      <Button
        variant="ghost"
        size="icon"
        onClick={onOpenMobileNav}
        aria-label="Abrir menu de navegação"
        className="shrink-0 text-muted-foreground hover:text-foreground lg:hidden"
      >
        <Menu size={18} />
      </Button>

      {lugar && (
        <nav aria-label="Você está em" className="min-w-0 text-body text-muted-foreground">
          <ol className="flex items-center gap-2">
            {lugar.grupo.title !== lugar.item.label && (
              <li className="hidden shrink-0 items-center gap-2 sm:flex">
                {lugar.grupo.title}
                <span aria-hidden="true">/</span>
              </li>
            )}
            <li className="truncate font-medium text-foreground">
              {pathname === lugar.item.to ? (
                lugar.item.label
              ) : (
                <Link to={lugar.item.to} className="hover:underline">
                  {lugar.item.label}
                </Link>
              )}
            </li>
          </ol>
        </nav>
      )}

      {user && (
        <div className="ml-auto flex min-w-0 items-center gap-1 sm:gap-2">
          <button
            type="button"
            onClick={onOpenCommandPalette}
            aria-label="Buscar tela (Ctrl+K)"
            className="flex h-9 items-center gap-2 rounded px-2.5 text-body-sm text-muted-foreground transition-colors hover:text-foreground md:w-56 md:border md:border-input md:bg-canvas"
          >
            <Search size={16} aria-hidden="true" />
            <span className="hidden flex-1 text-left md:inline">Buscar tela ou ação</span>
            <kbd className="hidden text-xs md:inline">Ctrl K</kbd>
          </button>

          {acoes.length > 0 && (
            <DropdownMenu>
              <DropdownMenuTrigger asChild>
                <Button size="default" aria-label="Novo" className="px-2.5 sm:px-4">
                  <Plus aria-hidden="true" />
                  <span className="hidden sm:inline">Novo</span>
                </Button>
              </DropdownMenuTrigger>
              <DropdownMenuContent align="end">
                {acoes.map((a) => (
                  <DropdownMenuItem key={a.to} onSelect={() => navigate(a.to)}>
                    <a.icon aria-hidden="true" />
                    {a.label}
                  </DropdownMenuItem>
                ))}
              </DropdownMenuContent>
            </DropdownMenu>
          )}

          <SinoAlertas />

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

          <Link
            to="/perfil"
            title="Meu perfil"
            className="hidden min-w-0 flex-col rounded px-2 py-1 leading-tight hover:bg-surface-alt sm:flex"
          >
            <span className="max-w-44 truncate text-body-sm font-medium text-foreground">
              {user.email ?? user.username}
            </span>
            <span className="text-xs text-muted-foreground">{user.role}</span>
          </Link>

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
