import { describe, expect, it } from 'vitest'
import { DIVISOES, MAX_CAMERAS, colocarNoQuadro, colunas, divisaoAutomatica, linhas, paginas } from './layout'

describe('divisão da grade', () => {
  it('usa a menor divisão em que as câmeras cabem', () => {
    expect([0, 1, 2, 4, 5, 9, 10, 16, 17, 25, 26, 32].map(divisaoAutomatica)).toEqual([
      1, 1, 4, 4, 6, 9, 12, 16, 25, 25, 32, 32,
    ])
  })

  it('nunca passa de 32', () => {
    expect(divisaoAutomatica(40)).toBe(32)
    expect(MAX_CAMERAS).toBe(32)
    expect(DIVISOES).toEqual([1, 4, 6, 9, 12, 16, 25, 32])
  })

  it('mais câmeras do que quadros viram páginas', () => {
    expect([0, 6, 7, 32].map((n) => paginas(n, 6))).toEqual([1, 1, 2, 6])
  })

  it('a câmera puxada para um quadro entra nele', () => {
    expect(colocarNoQuadro(['a', 'b'], 'c', 0)).toEqual(['c', 'b'])
    expect(colocarNoQuadro(['a', 'b'], 'b', 0)).toEqual(['b', 'a'])
    expect(colocarNoQuadro(['a', 'b'], 'c', 5)).toEqual(['a', 'b', 'c'])
    expect(colocarNoQuadro(['a', 'b'], 'a', 5)).toEqual(['a', 'b'])
  })

  it('todos os quadros cabem em colunas × linhas', () => {
    expect(DIVISOES.map(colunas)).toEqual([1, 2, 3, 3, 4, 4, 5, 6])
    for (const d of DIVISOES) expect(colunas(d) * linhas(d)).toBeGreaterThanOrEqual(d)
  })
})
