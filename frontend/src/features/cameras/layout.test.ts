import { describe, expect, it } from 'vitest'
import { DIVISOES, MAX_CAMERAS, colunas, divisaoAutomatica } from './layout'

describe('divisão da grade', () => {
  it('usa a menor divisão em que as câmeras cabem', () => {
    expect([0, 1, 2, 4, 5, 9, 10, 16].map(divisaoAutomatica)).toEqual([1, 1, 4, 4, 9, 9, 16, 16])
  })

  it('nunca passa de 16', () => {
    expect(divisaoAutomatica(40)).toBe(16)
    expect(MAX_CAMERAS).toBe(16)
    expect(DIVISOES).toEqual([1, 4, 9, 16])
  })

  it('colunas são a raiz da divisão', () => {
    expect(DIVISOES.map(colunas)).toEqual([1, 2, 3, 4])
  })
})
