import { describe, expect, it } from 'vitest'
import { MAX_CAMERAS, montarGrade } from './layout'

/** Quantas câmeras ficam em cada linha, pela largura que cada quadro ocupa. */
function porLinha(quantidade: number): number[] {
  const { faixas, larguras } = montarGrade(quantidade)
  const linhas: number[] = []
  let ocupado = faixas
  for (const largura of larguras) {
    if (ocupado === faixas) {
      linhas.push(0)
      ocupado = 0
    }
    linhas[linhas.length - 1] += 1
    ocupado += largura
    expect(ocupado).toBeLessThanOrEqual(faixas)
  }
  expect(ocupado).toBe(faixas)
  return linhas
}

describe('grade de câmeras', () => {
  it('vai até 32 câmeras', () => {
    expect(MAX_CAMERAS).toBe(32)
  })

  it('distribui as câmeras pelas linhas', () => {
    expect(porLinha(1)).toEqual([1])
    expect(porLinha(2)).toEqual([2])
    expect(porLinha(3)).toEqual([2, 1])
    expect(porLinha(4)).toEqual([2, 2])
    expect(porLinha(5)).toEqual([3, 2])
    expect(porLinha(7)).toEqual([3, 2, 2])
    expect(porLinha(15)).toEqual([4, 4, 4, 3])
    expect(porLinha(32)).toEqual([6, 6, 5, 5, 5, 5])
  })

  it('de 1 a 32, tem um quadro por câmera e nenhuma linha com sobra', () => {
    for (let n = 1; n <= MAX_CAMERAS; n++) {
      const grade = montarGrade(n)
      expect(grade.larguras).toHaveLength(n)
      const linhas = porLinha(n)
      expect(linhas).toHaveLength(grade.linhas)
      expect(Math.max(...linhas)).toBe(grade.colunas)
    }
  })

  it('sem câmeras, não tem quadros', () => {
    expect(montarGrade(0).larguras).toEqual([])
  })
})
