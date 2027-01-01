import { useState } from 'react'
import { describe, expect, it } from 'vitest'
import { fireEvent, render, screen } from '@testing-library/react'
import { SeletorCameras } from './SeletorCameras'

const cameras = [
  ...Array.from({ length: 3 }, (_, i) => ({ id: `cam_10_0_5_${i}`, nome: `Doca ${i}`, grupo: 'Doca' })),
  ...Array.from({ length: 40 }, (_, i) => ({ id: `cam_10_0_6_${i}`, nome: `C${i}`, grupo: 'Pátio' })),
]

function Tela() {
  const [ids, setIds] = useState<string[]>([])
  return <SeletorCameras cameras={cameras} selecionadas={ids} aoMudar={setIds} aoExpandir={() => {}} />
}

describe('SeletorCameras', () => {
  it('marca a cidade inteira até completar 32 e desmarca só aquela cidade', () => {
    // Pelo atributo: getByLabelText leva mais de 1 s por busca em 43 linhas.
    const { container } = render(<Tela />)
    const caixa = (id: string) => container.querySelector(`#selecionar-cam_10_0_${id}`)
    const clicar = (rotulo: string) => fireEvent.click(container.querySelector(`button[aria-label="${rotulo}"]`)!)
    clicar('Marcar todas de Doca')
    clicar('Marcar todas de Pátio')
    expect(screen.getByText(/32 de 32 câmeras na tela/)).toBeInTheDocument()
    expect(caixa('6_28')).toBeChecked()
    expect(caixa('6_29')).toBeDisabled()

    clicar('Desmarcar todas de Pátio')
    expect(screen.getByText(/^3 de 32 câmeras na tela/)).toBeInTheDocument()
    expect(caixa('5_0')).toBeChecked()
  })
})
