import '@testing-library/jest-dom/vitest'
import { afterAll, afterEach, beforeAll } from 'vitest'
import { cleanup, configure } from '@testing-library/react'
import { server } from './server'

// Limite de espera folgado: a tela é baixada na hora e a máquina pode estar ocupada. Quem passa não demora mais.
configure({ asyncUtilTimeout: 5000 })

// jsdom não implementa a Pointer Events API que o Select (Radix) usa.
Element.prototype.hasPointerCapture ??= () => false
Element.prototype.setPointerCapture ??= () => {}
Element.prototype.releasePointerCapture ??= () => {}
Element.prototype.scrollIntoView ??= () => {}

// Nenhuma requisição não-mockada deve escapar para a rede de verdade: um
// handler ausente é um erro de teste (rota que o teste esqueceu de simular),
// não uma chamada real.
beforeAll(() => server.listen({ onUnhandledRequest: 'error' }))

afterEach(() => {
  cleanup()
  server.resetHandlers()
})

afterAll(() => server.close())
