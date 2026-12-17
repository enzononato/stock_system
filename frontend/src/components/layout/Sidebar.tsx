import { useState } from 'react'
import { Link, NavLink } from 'react-router-dom'
import { cn } from '@/lib/utils'
import { useAuth } from '@/contexts/AuthContext'
import { ChevronRight } from 'lucide-react'
import { getVisibleNavGroups } from './navigation'

interface SidebarProps {
  className?: string
  /** Chamado ao clicar em um item de navegação — usado pela gaveta mobile para fechar após navegar. */
  onNavigate?: () => void
}

// Chave de persistência do estado de colapso dos grupos — um objeto
// `{ [título do grupo]: aberto }`. Grupo ausente do objeto salvo (primeira
// visita, ou grupo novo adicionado depois) é tratado como aberto por padrão.
const STORAGE_KEY = 'sidebar-groups-abertos'

function lerGruposAbertosSalvos(): Record<string, boolean> {
  try {
    const salvo = localStorage.getItem(STORAGE_KEY)
    if (salvo) return JSON.parse(salvo) as Record<string, boolean>
  } catch {
    // Storage indisponível (modo privado, quota etc.) — segue com tudo aberto.
  }
  return {}
}

export default function Sidebar({ className, onNavigate }: SidebarProps) {
  const { user } = useAuth()
  const visibleGroups = getVisibleNavGroups(user?.role)
  const [gruposAbertos, setGruposAbertos] = useState<Record<string, boolean>>(lerGruposAbertosSalvos)

  function alternarGrupo(titulo: string) {
    setGruposAbertos((prev) => {
      const aberto = prev[titulo] ?? true
      const atualizado = { ...prev, [titulo]: !aberto }
      try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(atualizado))
      } catch {
        // Ignora erro de storage — o colapso ainda funciona nesta sessão.
      }
      return atualizado
    })
  }

  return (
    <aside className={cn('flex flex-col w-64 h-full workspace-sidebar bg-sidebar border-r border-sidebar-border select-none shrink-0', className)}>
      <Link
        to="/"
        onClick={onNavigate}
        className="flex flex-col items-start justify-center py-5 px-4 border-b border-sidebar-border shrink-0 gap-2.5 transition-colors hover:bg-sidebar-accent group"
        title="Início - Revalle Controle de Patrimônio"
      >
        <div className="w-full flex items-center justify-start overflow-hidden">
          <img
            src="/logo-revalle.png"
            alt="Revalle"
            className="brightness-0 invert h-10 w-auto max-w-[205px] object-contain transition-transform duration-200 group-hover:scale-[1.02]"
          />
        </div>
        <div>
          <span className="text-caption text-sidebar-foreground">
            Controle de Patrimônio
          </span>
        </div>
      </Link>

      {/* Navigation Groups — colapsáveis, com o estado persistido em
          localStorage (T7). A LISTA em si vem inteira de `navigation.ts`
          (`getVisibleNavGroups`): nunca duplicar os destinos aqui, senão a
          paleta de comandos (Ctrl+K), que consome a mesma fonte, ficaria
          divergente da Sidebar. */}
      <nav aria-label="Navegação principal" className="flex-1 overflow-y-auto py-4 px-2.5 space-y-4">
        {visibleGroups.map((group) => {
          const aberto = gruposAbertos[group.title] ?? true
          return (
            <div key={group.title} className="space-y-1">
              <button
                type="button"
                onClick={() => alternarGrupo(group.title)}
                className="flex w-full items-center justify-between px-2.5 py-2 text-caption focus-visible:outline focus-visible:outline-2 focus-visible:outline-lime rounded-md text-sidebar-foreground hover:text-sidebar-accent-foreground transition-colors cursor-pointer group/hdr"
                aria-expanded={aberto}
              >
                <span className="font-medium tracking-normal">{group.title}</span>
                <ChevronRight
                  className={cn(
                    'size-3.5 text-sidebar-foreground transition-transform duration-micro group-hover/hdr:text-sidebar-accent-foreground',
                    aberto && 'rotate-90'
                  )}
                  aria-hidden="true"
                />
              </button>

              {aberto && (
                <div className="space-y-0.5">
                  {group.items.map((item) => (
                    <NavLink
                      key={item.to}
                      to={item.to}
                      // `end` nos itens cujo caminho é prefixo de outro item (/ e /register), para não ficarem ativos juntos.
                      end={item.to === '/' || item.to === '/register'}
                      onClick={onNavigate}
                      className={({ isActive }) =>
                        cn(
                          // `group`: permite que os ícones animados (ver
                          // animated-sidebar-icons.css) disparem a animação a
                          // partir do hover/focus do item inteiro, não só do SVG.
                          'group flex items-center gap-3 px-3 min-h-11 lg:min-h-9 focus-visible:outline focus-visible:outline-2 focus-visible:outline-lime rounded-md text-body-sm transition-colors duration-micro',
                          isActive
                            ? 'bg-sidebar-accent text-sidebar-accent-foreground ring-1 ring-inset ring-white/15 font-semibold'
                            : 'text-sidebar-foreground hover:text-sidebar-accent-foreground hover:bg-sidebar-accent'
                        )
                      }
                    >
                      <span aria-hidden="true" className="inline-flex shrink-0">
                        <item.icon size={18} />
                      </span>
                      <span className="truncate">{item.label}</span>
                    </NavLink>
                  ))}
                </div>
              )}
            </div>
          )
        })}
      </nav>
      {/* Sem bloco de usuário no rodapé: o perfil (nome e papel) aparece só
          no TopBar, para não repetir a mesma informação em dois lugares. */}
    </aside>
  )
}
