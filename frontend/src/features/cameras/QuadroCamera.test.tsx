import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, fireEvent, render, screen } from '@testing-library/react'
import { QuadroCamera } from './QuadroCamera'

vi.mock('@/features/cameras/PlayerCamera', () => ({
  PlayerCamera: ({ estiloVideo }: { estiloVideo?: React.CSSProperties }) => (
    <video data-testid="video" style={estiloVideo} />
  ),
}))

let aoRedimensionar: (() => void) | null = null
let tamanho = { width: 1000, height: 500 }

beforeEach(() => {
  tamanho = { width: 1000, height: 500 }
  aoRedimensionar = null
  vi.stubGlobal(
    'ResizeObserver',
    class {
      constructor(cb: () => void) {
        aoRedimensionar = cb
      }
      observe() {}
      disconnect() {}
    }
  )
  // O jsdom não traz PointerEvent: sem ele o evento chega sem botão, id nem posição.
  vi.stubGlobal(
    'PointerEvent',
    class extends MouseEvent {
      pointerId: number
      constructor(tipo: string, init: PointerEventInit = {}) {
        super(tipo, init)
        this.pointerId = init.pointerId ?? 0
      }
    }
  )
  vi.spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(
    () => ({ left: 0, top: 0, width: tamanho.width, height: tamanho.height, right: 0, bottom: 0, x: 0, y: 0, toJSON() {} }) as DOMRect
  )
})

afterEach(() => {
  vi.unstubAllGlobals()
  vi.restoreAllMocks()
})

function deslocamento(): { x: number; y: number; escala: number } {
  const t = (screen.getByTestId('video') as HTMLVideoElement).style.transform
  const m = /translate\((-?[\d.]+)px, (-?[\d.]+)px\) scale\(([\d.]+)\)/.exec(t)!
  return { x: Number(m[1]), y: Number(m[2]), escala: Number(m[3]) }
}

describe('QuadroCamera', () => {
  it('sem zoom, rolar para baixo deixa a página rolar; para cima aproxima', () => {
    render(<QuadroCamera src="cam_10_0_0_1" nome="Portão" />)
    const quadro = screen.getByTestId('quadro-cam_10_0_0_1')
    expect(fireEvent.wheel(quadro, { deltaY: 100 })).toBe(true) // não bloqueado
    expect(fireEvent.wheel(quadro, { deltaY: -100, clientX: 900, clientY: 450 })).toBe(false)
    expect(deslocamento().escala).toBeCloseTo(1.2)
  })

  it('a imagem ampliada volta para dentro do quadro quando ele encolhe', () => {
    render(<QuadroCamera src="cam_10_0_0_1" nome="Portão" />)
    const quadro = screen.getByTestId('quadro-cam_10_0_0_1')
    for (let i = 0; i < 12; i++) fireEvent.wheel(quadro, { deltaY: -100, clientX: 990, clientY: 490 })
    const antes = deslocamento()
    expect(antes.x).toBeLessThan(-1000)

    tamanho = { width: 200, height: 100 }
    act(() => aoRedimensionar?.())
    const depois = deslocamento()
    expect(depois.x).toBeGreaterThanOrEqual(200 * (1 - depois.escala))
    expect(depois.y).toBeGreaterThanOrEqual(100 * (1 - depois.escala))
  })

  it('clicar chama a ação do quadro, mas arrastar a imagem ampliada não', () => {
    const aoClicar = vi.fn()
    render(<QuadroCamera src="cam_10_0_0_1" nome="Portão" aoClicar={aoClicar} />)
    const quadro = screen.getByTestId('quadro-cam_10_0_0_1')
    // Na grade a roda é da página; com Ctrl ela amplia.
    expect(fireEvent.wheel(quadro, { deltaY: -100 })).toBe(true)
    expect(deslocamento().escala).toBe(1)
    fireEvent.wheel(quadro, { deltaY: -100, ctrlKey: true, clientX: 500, clientY: 250 })
    fireEvent.pointerDown(quadro, { pointerId: 1, button: 0, clientX: 500, clientY: 250 })
    fireEvent.pointerMove(quadro, { pointerId: 1, clientX: 450, clientY: 250 })
    fireEvent.pointerUp(quadro, { pointerId: 1 })
    fireEvent.click(quadro)
    expect(aoClicar).not.toHaveBeenCalled()

    fireEvent.pointerDown(quadro, { pointerId: 1, button: 0, clientX: 500, clientY: 250 })
    fireEvent.pointerUp(quadro, { pointerId: 1 })
    fireEvent.click(quadro)
    expect(aoClicar).toHaveBeenCalledTimes(1)
  })

  it('sem ação própria, o clique aproxima no ponto e o clique seguinte volta ao normal', () => {
    render(<QuadroCamera src="cam_10_0_0_1" nome="Portão" />)
    const quadro = screen.getByTestId('quadro-cam_10_0_0_1')
    fireEvent.click(quadro, { clientX: 800, clientY: 100, detail: 1 })
    const z = deslocamento()
    expect(z.escala).toBeCloseTo(2.5)
    expect(800 * z.escala + z.x).toBeCloseTo(800)
    fireEvent.click(quadro, { clientX: 800, clientY: 100, detail: 1 })
    expect(deslocamento().escala).toBe(1)
  })

  it('o segundo clique de um clique duplo é ignorado', () => {
    render(<QuadroCamera src="cam_10_0_0_1" nome="Portão" />)
    fireEvent.click(screen.getByTestId('quadro-cam_10_0_0_1'), { detail: 2 })
    expect(deslocamento().escala).toBe(1)
  })

  it('os botões aproximam e afastam', () => {
    const aoClicar = vi.fn()
    render(<QuadroCamera src="cam_10_0_0_1" nome="Portão" aoClicar={aoClicar} />)
    fireEvent.click(screen.getByRole('button', { name: 'Aproximar Portão' }))
    expect(deslocamento().escala).toBeCloseTo(1.5)
    fireEvent.click(screen.getByRole('button', { name: 'Afastar Portão' }))
    expect(deslocamento().escala).toBe(1)
    expect(aoClicar).not.toHaveBeenCalled()
  })
})
