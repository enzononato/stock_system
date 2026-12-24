import { describe, expect, it } from 'vitest'
import { DIVISOES, MAX_CAMERAS, colunas, divisaoAutomatica, linhas } from './layout'

describe('divisão da grade', () => {
  it('usa a menor divisão em que as câmeras cabem', () => {
    expect([0, 1, 2, 4, 5, 9, 10, 16, 17, 25, 26, 32].map(divisaoAutomatica)).toEqual([
      1, 1, 4, 4, 9, 9, 16, 16, 25, 25, 32, 32,
    ])
  })

  it('nunca passa de 32', () => {
    expect(divisaoAutomatica(40)).toBe(32)
    expect(MAX_CAMERAS).toBe(32)
    expect(DIVISOES).toEqual([1, 4, 9, 16, 25, 32])
  })

  it('todos os quadros cabem em colunas × linhas', () => {
    expect(DIVISOES.map(colunas)).toEqual([1, 2, 3, 4, 5, 6])
    for (const d of DIVISOES) expect(colunas(d) * linhas(d)).toBeGreaterThanOrEqual(d)
  })
})
