import { describe, expect, it } from 'vitest'
import { validades } from './sites'

const agora = new Date('2027-01-01T22:30:00')

describe('validades', () => {
  it('só chama a atenção quando falta um mês ou menos', () => {
    expect(validades({ certificado_ate: '2027-02-01', dominio_ate: '2027-01-31' }, agora)).toEqual([
      { texto: 'Certificado até 01/02/2027', logo: false },
      { texto: 'Domínio vence em 30 dias, 31/01/2027', logo: true },
    ])
  })

  it('conta por dia, não por hora, e diz quando já venceu', () => {
    const textos = (certificado_ate: string) => validades({ certificado_ate, dominio_ate: null }, agora).map((v) => v.texto)
    expect(textos('2027-01-02')).toEqual(['Certificado vence em 1 dia, 02/01/2027'])
    expect(textos('2027-01-01')).toEqual(['Certificado vence hoje'])
    expect(textos('2026-12-30')).toEqual(['Certificado venceu em 30/12/2026'])
  })

  it('não diz nada do que não se sabe', () => {
    expect(validades({ certificado_ate: null, dominio_ate: null }, agora)).toEqual([])
  })
})
