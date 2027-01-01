import { useEffect, useState } from 'react'
import { Link, useLocation } from 'react-router-dom'
import { ChevronDown } from 'lucide-react'
import { useAuth } from '@/contexts/AuthContext'
import { cn } from '@/lib/utils'
import { getVisibleNavGroups, localizarRota } from './navigation'

interface SidebarProps {
  className?: string
  /** Chamado ao clicar em um item de navegação — usado pela gaveta mobile para fechar após navegar. */
  onNavigate?: () => void
}

const linha =
  'flex w-full items-center gap-3 rounded px-3 text-left text-body transition-colors duration-micro hover:bg-sidebar-accent hover:text-sidebar-foreground focus-visible:outline-[var(--lime)]'

/** Menu por área, com uma área aberta por vez: a da tela atual ou a que a pessoa abriu. */
export default function Sidebar({ className, onNavigate }: SidebarProps) {
  const { user } = useAuth()
  const { pathname } = useLocation()
  const atual = localizarRota(pathname)
  const areaAtual = atual?.grupo.title ?? null
  const [aberta, setAberta] = useState<string | null>(areaAtual)

  // Mudou de área: o menu acompanha.
  useEffect(() => setAberta(areaAtual), [areaAtual])

  return (
    <aside
      className={cn('flex h-full w-60 shrink-0 select-none flex-col bg-sidebar text-sidebar-muted', className)}
    >
      <Link
        to="/"
        onClick={onNavigate}
        title="Início"
        className="flex shrink-0 flex-col gap-1 px-6 pb-5 pt-6 focus-visible:outline-[var(--lime)]"
      >
        <img src="/logo-revalle.png" alt="Revalle" className="h-9 w-auto self-start object-contain" />
        <span className="text-body-sm">Gestão de TI</span>
      </Link>

      <nav aria-label="Principal" className="flex-1 space-y-1 overflow-y-auto px-3 pb-6">
        {getVisibleNavGroups(user?.role).map((grupo) => {
          const naArea = grupo.title === areaAtual
          const Icone = grupo.icon
          // Área de uma tela só é a própria tela: não há o que abrir.
          if (grupo.items.length === 1 && grupo.items[0].label === grupo.title) {
            return (
              <Link
                key={grupo.title}
                to={grupo.items[0].to}
                onClick={onNavigate}
                aria-current={naArea ? 'page' : undefined}
                className={cn(linha, 'relative h-10 font-medium', naArea && 'bg-sidebar-accent text-sidebar-foreground')}
              >
                {naArea && <MarcaAtual />}
                <Icone size={18} aria-hidden="true" />
                {grupo.title}
              </Link>
            )
          }
          const expandida = aberta === grupo.title
          return (
            <div key={grupo.title}>
              <button
                type="button"
                aria-expanded={expandida}
                onClick={() => setAberta(expandida ? null : grupo.title)}
                className={cn(linha, 'h-10 font-medium', naArea && 'text-sidebar-foreground')}
              >
                <Icone size={18} aria-hidden="true" />
                <span className="flex-1 truncate">{grupo.title}</span>
                <ChevronDown
                  size={14}
                  aria-hidden="true"
                  className={cn('transition-transform duration-micro', !expandida && '-rotate-90')}
                />
              </button>
              {expandida && (
                <ul className="mb-2 space-y-0.5">
                  {grupo.items.map((item) => {
                    const ativo = atual?.item.to === item.to
                    return (
                      <li key={item.to}>
                        <Link
                          to={item.to}
                          onClick={onNavigate}
                          aria-current={ativo ? 'page' : undefined}
                          className={cn(
                            linha,
                            'relative h-8 pl-[42px]',
                            ativo && 'bg-sidebar-accent font-medium text-sidebar-foreground'
                          )}
                        >
                          {ativo && <MarcaAtual />}
                          <span className="truncate">{item.label}</span>
                        </Link>
                      </li>
                    )
                  })}
                </ul>
              )}
            </div>
          )
        })}
      </nav>
    </aside>
  )
}

/** O verde-limão da marca aparece só aqui: "você está nesta tela". */
function MarcaAtual() {
  return <span aria-hidden="true" className="absolute inset-y-1.5 left-0 w-1 rounded-full bg-lime" />
}
