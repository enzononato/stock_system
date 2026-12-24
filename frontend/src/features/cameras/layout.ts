/** Divisões da grade de câmeras: 1, 4, 9 ou 16 quadros (no máximo 16 câmeras por tela). */
export const DIVISOES = [1, 4, 9, 16] as const
export type Divisao = (typeof DIVISOES)[number]
export const MAX_CAMERAS = 16

/** Menor divisão em que `quantidade` câmeras cabem. */
export function divisaoAutomatica(quantidade: number): Divisao {
  return DIVISOES.find((d) => d >= quantidade) ?? 16
}

export function colunas(divisao: Divisao): number {
  return Math.round(Math.sqrt(divisao))
}
