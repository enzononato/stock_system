import { useState } from 'react'
import { ChevronRight, CircleCheck, TriangleAlert } from 'lucide-react'
import { Link } from 'react-router-dom'
import { Button } from '@/components/ui/button'
import type { ItemAtencao } from './montarAtencao'

const VISIVEIS = 8

export function Atencao({ itens, lendo }: { itens: ItemAtencao[]; lendo: boolean }) {
  const [todos, setTodos] = useState(false)
  if (itens.length === 0) {
    return lendo ? (
      <p className="py-4 text-body-sm text-muted-foreground">Verificando...</p>
    ) : (
      <p className="flex items-center gap-2 py-4 text-sm">
        <CircleCheck className="size-5" style={{ color: 'var(--status-available)' }} aria-hidden="true" />
        Nada pedindo atenção agora.
      </p>
    )
  }
  return (
    <>
      <ul className="divide-y divide-border">
        {(todos ? itens : itens.slice(0, VISIVEIS)).map((i) => {
          const conteudo = (
            <>
              <TriangleAlert className="mt-0.5 size-4 shrink-0" style={{ color: `var(--status-${i.tom})` }} aria-hidden="true" />
              <span className="min-w-0 flex-1">
                <span className="block text-sm font-semibold">{i.texto}</span>
                {i.detalhe && <span className="block text-body-sm text-muted-foreground">{i.detalhe}</span>}
              </span>
              <ChevronRight className="mt-0.5 size-4 shrink-0 text-muted-foreground" aria-hidden="true" />
            </>
          )
          const classe =
            'flex items-start gap-3 rounded-sm py-2.5 hover:bg-surface-alt focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring'
          return (
            <li key={i.chave}>
              {i.link.startsWith('#') ? (
                <a href={i.link} className={classe}>{conteudo}</a>
              ) : (
                <Link to={i.link} className={classe}>{conteudo}</Link>
              )}
            </li>
          )
        })}
      </ul>
      {itens.length > VISIVEIS && (
        <Button type="button" variant="ghost" size="sm" className="mt-2" onClick={() => setTodos(!todos)}>
          {todos ? 'Mostrar menos' : `Mostrar todos (${itens.length})`}
        </Button>
      )}
    </>
  )
}
