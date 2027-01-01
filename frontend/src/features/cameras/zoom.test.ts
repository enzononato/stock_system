import { describe, expect, it } from 'vitest'
import { SEM_ZOOM, aplicarRoda, aplicarZoom, arrastar } from './zoom'

const tamanho = { largura: 400, altura: 300 }

describe('zoom com a roda do mouse', () => {
  it('girar para cima aproxima 1,2× mantendo o ponto do cursor no lugar', () => {
    const z = aplicarRoda(SEM_ZOOM, -100, { x: 200, y: 150 }, tamanho)
    expect(z.escala).toBeCloseTo(1.2)
    // o ponto (200,150) da imagem continua sob o cursor
    expect(200 * z.escala + z.x).toBeCloseTo(200)
    expect(150 * z.escala + z.y).toBeCloseTo(150)
  })

  it('não passa de 8× nem fica abaixo de 1×', () => {
    let z = SEM_ZOOM
    for (let i = 0; i < 30; i++) z = aplicarRoda(z, -100, { x: 10, y: 10 }, tamanho)
    expect(z.escala).toBe(8)
    for (let i = 0; i < 30; i++) z = aplicarRoda(z, 100, { x: 10, y: 10 }, tamanho)
    expect(z).toEqual(SEM_ZOOM)
  })

  it('ao voltar para 1× a imagem volta centralizada', () => {
    const perto = aplicarRoda(SEM_ZOOM, -100, { x: 390, y: 290 }, tamanho)
    expect(aplicarRoda(perto, 100, { x: 0, y: 0 }, tamanho)).toEqual(SEM_ZOOM)
  })
})

describe('arrastar a imagem ampliada', () => {
  it('move a imagem', () => {
    const z = { escala: 2, x: -200, y: -150 }
    expect(arrastar(z, 50, -20, tamanho)).toEqual({ escala: 2, x: -150, y: -170 })
  })

  it('não deixa a imagem sair do quadro', () => {
    const z = { escala: 2, x: -200, y: -150 }
    expect(arrastar(z, 1000, 1000, tamanho)).toEqual({ escala: 2, x: 0, y: 0 })
    expect(arrastar(z, -1000, -1000, tamanho)).toEqual({ escala: 2, x: -400, y: -300 })
  })

  it('sem zoom não move', () => {
    expect(arrastar(SEM_ZOOM, 30, 30, tamanho)).toEqual(SEM_ZOOM)
  })
})

describe('zoom pelos botões e pelo clique', () => {
  it('multiplica a escala mantendo o ponto no lugar', () => {
    const z = aplicarZoom(SEM_ZOOM, 2.5, { x: 100, y: 60 }, tamanho)
    expect(z.escala).toBeCloseTo(2.5)
    expect(100 * z.escala + z.x).toBeCloseTo(100)
    expect(60 * z.escala + z.y).toBeCloseTo(60)
  })

  it('respeita os limites', () => {
    expect(aplicarZoom(SEM_ZOOM, 100, { x: 0, y: 0 }, tamanho).escala).toBe(8)
    expect(aplicarZoom(SEM_ZOOM, 0.5, { x: 0, y: 0 }, tamanho)).toEqual(SEM_ZOOM)
  })
})
