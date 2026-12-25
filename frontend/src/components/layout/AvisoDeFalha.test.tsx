import { describe, expect, it } from 'vitest'
import { screen, waitFor } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { useQuery } from '@tanstack/react-query'
import { renderWithClient } from '@/test/render'
import { AvisoDeFalha } from './AvisoDeFalha'

function Tela({ buscar, avisar }: { buscar: () => Promise<string>; avisar: boolean }) {
  const { data, isError } = useQuery({ queryKey: ['x'], queryFn: buscar, meta: { avisarFalha: avisar } })
  return (
    <>
      <AvisoDeFalha />
      <p>{data ?? (isError ? 'falhou' : 'vazio')}</p>
    </>
  )
}

describe('AvisoDeFalha', () => {
  it('avisa que não carregou e tenta de novo', async () => {
    let falhar = true
    renderWithClient(<Tela avisar buscar={() => (falhar ? Promise.reject(new Error('x')) : Promise.resolve('pronto'))} />)
    expect(await screen.findByRole('alert')).toHaveTextContent('Parte desta tela não carregou')
    falhar = false
    await userEvent.click(screen.getByRole('button', { name: 'Tentar novamente' }))
    expect(await screen.findByText('pronto')).toBeInTheDocument()
    await waitFor(() => expect(screen.queryByRole('alert')).not.toBeInTheDocument())
  })

  it('não aparece nas consultas que já têm o próprio aviso', async () => {
    renderWithClient(<Tela avisar={false} buscar={() => Promise.reject(new Error('x'))} />)
    expect(await screen.findByText('falhou')).toBeInTheDocument()
    expect(screen.queryByRole('alert')).not.toBeInTheDocument()
  })
})
