import { describe, expect, it } from 'vitest'
import { DIVISOES, MAX_CAMERAS, colocarNoQuadro, divisaoSalva, montarGrade, paginas, quantosQuadros } from './layout'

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

describe('quantidade de quadros', () => {
  it('"todas" tem um quadro por câmera; sem nenhuma, sobra um para soltar a primeira', () => {
    expect([0, 1, 7, 32].map((n) => quantosQuadros('todas', n))).toEqual([1, 1, 7, 32])
    expect(quantosQuadros(9, 2)).toBe(9)
  })

  it('a tela salva volta como foi deixada', () => {
    expect(divisaoSalva(7, 7)).toBe('todas')
    expect(divisaoSalva(4, 3)).toBe(4)
    expect(divisaoSalva(4, 10)).toBe(4)
    // 6 e 12 existiam em telas antigas.
    expect(divisaoSalva(6, 5)).toBe('todas')
    expect(DIVISOES).toEqual([1, 4, 9, 16, 25, 32])
  })

  it('mais câmeras do que quadros viram páginas', () => {
    expect([0, 4, 5, 32].map((n) => paginas(n, 4))).toEqual([1, 1, 2, 8])
  })

  it('a câmera puxada para um quadro entra nele', () => {
    expect(colocarNoQuadro(['a', 'b'], 'c', 0)).toEqual(['c', 'b'])
    expect(colocarNoQuadro(['a', 'b'], 'b', 0)).toEqual(['b', 'a'])
    expect(colocarNoQuadro(['a', 'b'], 'c', 5)).toEqual(['a', 'b', 'c'])
    // Quadro vazio: a câmera que já está na tela vai para o fim.
    expect(colocarNoQuadro(['a', 'b', 'c'], 'a', 5)).toEqual(['b', 'c', 'a'])
  })
})
