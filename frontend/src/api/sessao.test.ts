import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { delay, http, HttpResponse } from 'msw'
import { server } from '@/test/server'
import { umaAbaPorVez } from '@/api/sessao'

/** Trava do navegador, igual para todas as abas (o jsdom não tem). */
function travaDoNavegador() {
  let fila: Promise<unknown> = Promise.resolve()
  return {
    request: vi.fn((_nome: string, _opcoes: unknown, fn: () => Promise<unknown>) => {
      const vez = fila.then(fn)
      fila = vez.catch(() => {})
      return vez
    }),
  }
}

/** Cada importação é uma aba: tem o próprio token e o próprio axios. */
async function abrirAba() {
  vi.resetModules()
  return (await import('@/api/client')).default
}

describe('renovar a sessão com várias abas', () => {
  beforeEach(() => vi.stubGlobal('navigator', { ...navigator, locks: travaDoNavegador() }))
  afterEach(() => vi.unstubAllGlobals())

  it('duas abas ao mesmo tempo continuam logadas', async () => {
    // O cookie é um só para o navegador; o servidor cancela o anterior a cada renovação.
    let cookie = 1
    const cancelados = new Set<number>()
    server.use(
      http.post('/api/auth/refresh', async () => {
        const enviado = cookie
        await delay(20)
        if (cancelados.has(enviado)) return new HttpResponse(null, { status: 401 })
        cancelados.add(enviado)
        cookie = enviado + 1
        return HttpResponse.json({ access_token: 'novo' })
      }),
      http.get('/api/recurso', ({ request }) =>
        request.headers.get('Authorization') === 'Bearer novo'
          ? HttpResponse.json({ ok: true })
          : new HttpResponse(null, { status: 401 })
      )
    )
    const abas = [await abrirAba(), await abrirAba()]

    const respostas = await Promise.all(abas.map((aba) => aba.get('/recurso')))

    expect(respostas.map((r) => r.data)).toEqual([{ ok: true }, { ok: true }])
  })

  it('se outra aba travar, não espera para sempre', async () => {
    const locks = { request: vi.fn().mockRejectedValue(new DOMException('demorou', 'TimeoutError')) }
    vi.stubGlobal('navigator', { ...navigator, locks })
    await expect(umaAbaPorVez(async () => 'renovou')).resolves.toBe('renovou')
  })

  it('a falha da própria renovação chega a quem chamou, sem repetir', async () => {
    const renovar = vi.fn().mockRejectedValue(new Error('recusada'))
    await expect(umaAbaPorVez(renovar)).rejects.toThrow('recusada')
    expect(renovar).toHaveBeenCalledTimes(1)
  })

  it('funciona em navegador sem a trava', async () => {
    vi.stubGlobal('navigator', { ...navigator, locks: undefined })
    await expect(umaAbaPorVez(async () => 'renovou')).resolves.toBe('renovou')
  })
})
