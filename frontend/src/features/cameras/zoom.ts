/**
 * Zoom de um quadro de câmera: `transform: translate(x, y) scale(escala)` com origem
 * no canto superior esquerdo. O deslocamento fica entre `tamanho × (1 - escala)` e 0,
 * para a imagem ampliada sempre cobrir o quadro.
 */
export interface Zoom {
  escala: number
  x: number
  y: number
}

export interface Tamanho {
  largura: number
  altura: number
}

export const SEM_ZOOM: Zoom = { escala: 1, x: 0, y: 0 }
export const ZOOM_MAXIMO = 8
const PASSO = 1.2

function limitar(valor: number, minimo: number, maximo: number): number {
  return Math.min(maximo, Math.max(minimo, valor))
}

function encaixar(z: Zoom, tamanho: Tamanho): Zoom {
  if (z.escala <= 1.0001) return SEM_ZOOM
  return {
    escala: z.escala,
    x: limitar(z.x, tamanho.largura * (1 - z.escala), 0),
    y: limitar(z.y, tamanho.altura * (1 - z.escala), 0),
  }
}

/** Multiplica a escala por `fator` mantendo parado o ponto da imagem que está em `ponto`. */
export function aplicarZoom(z: Zoom, fator: number, ponto: { x: number; y: number }, tamanho: Tamanho): Zoom {
  const escala = limitar(z.escala * fator, 1, ZOOM_MAXIMO)
  const u = (ponto.x - z.x) / z.escala
  const v = (ponto.y - z.y) / z.escala
  return encaixar({ escala, x: ponto.x - u * escala, y: ponto.y - v * escala }, tamanho)
}

/** Um giro da roda: para cima (deltaY < 0) aproxima, para baixo afasta, em volta do cursor. */
export function aplicarRoda(z: Zoom, deltaY: number, ponto: { x: number; y: number }, tamanho: Tamanho): Zoom {
  if (deltaY === 0) return z
  return aplicarZoom(z, deltaY < 0 ? PASSO : 1 / PASSO, ponto, tamanho)
}

export function arrastar(z: Zoom, dx: number, dy: number, tamanho: Tamanho): Zoom {
  return encaixar({ escala: z.escala, x: z.x + dx, y: z.y + dy }, tamanho)
}
