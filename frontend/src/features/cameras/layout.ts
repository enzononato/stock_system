/** Divisões da grade de câmeras (no máximo 32 câmeras por tela). */
export const DIVISOES = [1, 4, 6, 9, 12, 16, 25, 32] as const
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

/** Quantas páginas são precisas para mostrar todas as câmeras. */
export function paginas(quantidade: number, divisao: Divisao): number {
  return Math.max(1, Math.ceil(quantidade / divisao))
}

/** Põe a câmera no quadro: troca de lugar se já estava na tela, senão toma o lugar da que estava lá. */
export function colocarNoQuadro(selecionadas: string[], id: string, quadro: number): string[] {
  const nova = [...selecionadas]
  const antes = nova.indexOf(id)
  if (quadro >= nova.length) return antes >= 0 || nova.length >= MAX_CAMERAS ? nova : [...nova, id]
  if (antes >= 0) nova[antes] = nova[quadro]
  nova[quadro] = id
  return nova
}

export function linhas(divisao: Divisao): number {
  return Math.ceil(divisao / colunas(divisao))
}
