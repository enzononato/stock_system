import { lazy, type ComponentType } from 'react'

const JA_RECARREGOU = 'tela-recarregada'

/**
 * Baixa a tela só quando ela é aberta, em vez de baixar o sistema inteiro no login.
 *
 * Quem está com o sistema aberto durante uma publicação pede um arquivo da versão antiga, que
 * não existe mais: a página recarrega uma vez para pegar a nova. Se falhar de novo, a tela avisa.
 */
export function telaSobDemanda<P extends object>(
  importar: () => Promise<{ default: ComponentType<P> }>,
  recarregar: () => void = () => window.location.reload()
) {
  return lazy(async () => {
    try {
      const tela = await importar()
      sessionStorage.removeItem(JA_RECARREGOU)
      return tela
    } catch (erro) {
      if (sessionStorage.getItem(JA_RECARREGOU)) throw erro
      sessionStorage.setItem(JA_RECARREGOU, 'sim')
      recarregar()
      return new Promise<never>(() => {})
    }
  })
}
