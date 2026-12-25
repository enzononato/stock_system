import { useEffect, useRef } from 'react'

/**
 * Rola até o bloco quando ele abre ou troca de conteúdo. Para resultados que aparecem longe do
 * botão clicado (embaixo da lista, por exemplo). `chave` vazia = fechado.
 */
export function useTrazerParaVista<T extends HTMLElement>(chave: string | number | null | undefined) {
  const ref = useRef<T>(null)
  useEffect(() => {
    if (chave) ref.current?.scrollIntoView?.({ block: 'nearest' })
  }, [chave])
  return ref
}
