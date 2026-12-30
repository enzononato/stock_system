/** Máximo de câmeras na tela ao mesmo tempo (o backend valida o mesmo limite). */
export const MAX_CAMERAS = 32

export interface Grade {
  linhas: number
  /** Câmeras na linha mais cheia. */
  colunas: number
  /** Colunas do CSS grid: um múltiplo que deixa toda linha ser preenchida por inteiro. */
  faixas: number
  /** Quantas faixas cada câmera ocupa, na ordem. */
  larguras: number[]
}

/**
 * Grade com um quadro por câmera, sem quadro vazio. As linhas têm no máximo uma
 * câmera de diferença entre si (7 vira 3 + 2 + 2), e as de menos câmeras têm
 * quadros mais largos para ocupar a linha toda.
 */
export function montarGrade(quantidade: number): Grade {
  if (quantidade <= 0) return { linhas: 0, colunas: 0, faixas: 0, larguras: [] }
  const colunas = Math.ceil(Math.sqrt(quantidade))
  const linhas = Math.ceil(quantidade / colunas)
  const base = Math.floor(quantidade / linhas)
  const cheias = quantidade % linhas
  const faixas = cheias === 0 ? base : base * (base + 1)
  const larguras: number[] = []
  for (let linha = 0; linha < linhas; linha++) {
    const naLinha = linha < cheias ? base + 1 : base
    for (let i = 0; i < naLinha; i++) larguras.push(faixas / naLinha)
  }
  return { linhas, colunas, faixas, larguras }
}
