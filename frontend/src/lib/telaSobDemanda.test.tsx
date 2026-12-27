import { Suspense } from 'react'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { render, screen, waitFor } from '@testing-library/react'
import { FalhaDeTela } from '@/components/layout/FalhaDeTela'
import { telaSobDemanda } from './telaSobDemanda'

const recarregar = vi.fn()

function abrir(importar: () => Promise<{ default: () => JSX.Element }>) {
  const Tela = telaSobDemanda(importar, recarregar)
  return render(<FalhaDeTela><Suspense fallback="Carregando"><Tela /></Suspense></FalhaDeTela>)
}

beforeEach(() => {
  sessionStorage.clear()
  recarregar.mockClear()
  vi.spyOn(console, 'error').mockImplementation(() => {})
})
afterEach(() => vi.restoreAllMocks())

it('mostra a tela quando ela termina de carregar', async () => {
  abrir(async () => ({ default: () => <p>Estoque</p> }))
  expect(await screen.findByText('Estoque')).toBeInTheDocument()
})

it('arquivo que sumiu numa publicação: recarrega uma vez; se repetir, avisa', async () => {
  const sumiu = () => Promise.reject(new TypeError('Failed to fetch dynamically imported module'))
  const { unmount } = abrir(sumiu)
  await waitFor(() => expect(recarregar).toHaveBeenCalledTimes(1))
  expect(screen.getByText('Carregando')).toBeInTheDocument()
  unmount()

  // Depois de recarregar, a página monta tudo de novo.
  abrir(sumiu)
  expect(await screen.findByText('Esta tela parou de funcionar')).toBeInTheDocument()
  expect(recarregar).toHaveBeenCalledTimes(1)
})
