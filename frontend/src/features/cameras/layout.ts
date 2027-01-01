/** Máximo de câmeras na tela ao mesmo tempo (o backend valida o mesmo limite). */
export const MAX_CAMERAS = 32

/** Quantidades fixas de quadros; a tela também tem "Todas", com um quadro por câmera marcada. */
export const DIVISOES = [1, 4, 9, 16, 25, 32] as const

/** Quadros na tela: uma quantidade fixa, ou `todas` para ter exatamente um por câmera. */
export type Divisao = (typeof DIVISOES)[number] | 'todas'

/** A tela salva guarda um número: igual à quantidade de câmeras quer dizer "todas". */
export function divisaoSalva(quadros: number, cameras: number): Divisao {
  return quadros === cameras ? 'todas' : DIVISOES.find((d) => d === quadros) ?? 'todas'
}

/** Quantos quadros a tela tem. Sem nenhuma câmera, sobra um, para ter onde soltar a primeira. */
export function quantosQuadros(divisao: Divisao, cameras: number): number {
  return divisao === 'todas' ? Math.max(1, cameras) : divisao
}

/** Quantas páginas são precisas para mostrar todas as câmeras. */
export function paginas(cameras: number, quadros: number): number {
  return Math.max(1, Math.ceil(cameras / quadros))
}

/**
 * Põe a câmera no quadro: troca de lugar se já estava na tela, senão toma o lugar da que estava lá.
 * Num quadro vazio ela vai para o fim da fila, porque a tela não guarda buracos.
 */
export function colocarNoQuadro(selecionadas: string[], id: string, quadro: number): string[] {
  const nova = [...selecionadas]
  const antes = nova.indexOf(id)
  if (quadro >= nova.length) {
    if (antes >= 0) return [...nova.filter((c) => c !== id), id]
    return nova.length >= MAX_CAMERAS ? nova : [...nova, id]
  }
  if (antes >= 0) nova[antes] = nova[quadro]
  nova[quadro] = id
  return nova
}

export interface Grade {
  linhas: number
  /** Quadros na linha mais cheia. */
  colunas: number
  /** Colunas do CSS grid: um múltiplo que deixa toda linha ser preenchida por inteiro. */
  faixas: number
  /** Quantas faixas cada quadro ocupa, na ordem. */
  larguras: number[]
}

/**
 * Distribui os quadros sem deixar sobra. As linhas têm no máximo um quadro de diferença
 * entre si (7 vira 3 + 2 + 2), e as de menos quadros têm quadros mais largos.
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
