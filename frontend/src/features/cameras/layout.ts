/** Divisões da grade de câmeras (no máximo 32 câmeras por tela). */
export const DIVISOES = [1, 4, 9, 16, 25, 32] as const
export type Divisao = (typeof DIVISOES)[number]
export const MAX_CAMERAS = 32

/** Menor divisão em que `quantidade` câmeras cabem. */
export function divisaoAutomatica(quantidade: number): Divisao {
  return DIVISOES.find((d) => d >= quantidade) ?? MAX_CAMERAS
}

/** 32 usa 6 × 6: os quadros ficam maiores do que em 8 × 4 numa tela 16:9. */
export function colunas(divisao: Divisao): number {
  return Math.ceil(Math.sqrt(divisao))
}

export function linhas(divisao: Divisao): number {
  return Math.ceil(divisao / colunas(divisao))
}
