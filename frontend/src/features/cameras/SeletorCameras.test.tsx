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
    render(<Tela />)
    fireEvent.click(screen.getByLabelText('Marcar todas de Doca'))
    fireEvent.click(screen.getByLabelText('Marcar todas de Pátio'))
    expect(screen.getByText(/32 de 32 câmeras na tela/)).toBeInTheDocument()
    expect(screen.getByLabelText('C28')).toBeChecked()
    expect(screen.getByLabelText('C29')).toBeDisabled()

    fireEvent.click(screen.getByLabelText('Desmarcar todas de Pátio'))
    expect(screen.getByText(/^3 de 32 câmeras na tela/)).toBeInTheDocument()
    expect(screen.getByLabelText('Doca 0')).toBeChecked()
  })
})
