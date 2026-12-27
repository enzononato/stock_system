const ESPERA_MAXIMA_MS = 10_000

/**
 * Renova a sessão, uma aba do navegador por vez.
 *
 * O cookie de renovação é o mesmo em todas as abas e o servidor cancela o anterior a cada uso:
 * se duas abas renovassem juntas, a segunda mandaria um cookie já cancelado e cairia no login.
 * Esperando a vez, ela já manda o cookie novo. Uma aba travada não segura as outras para sempre.
 */
export async function umaAbaPorVez<T>(renovar: () => Promise<T>): Promise<T> {
  if (!navigator.locks) return renovar()
  let comecou = false
  try {
    return await navigator.locks.request('renovar-sessao', { signal: AbortSignal.timeout(ESPERA_MAXIMA_MS) }, () => {
      comecou = true
      return renovar()
    })
  } catch (erro) {
    if (comecou) throw erro
    return renovar()
  }
}
