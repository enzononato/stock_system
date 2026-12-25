import { Component, type ErrorInfo, type ReactNode } from 'react'
import { ErrorState } from '@/components/ui/StateBlocks'

/** Um erro numa tela não derruba o sistema: o menu continua e a pessoa sabe o que fazer. */
export class FalhaDeTela extends Component<{ children: ReactNode }, { falhou: boolean }> {
  state = { falhou: false }

  static getDerivedStateFromError() {
    return { falhou: true }
  }

  componentDidCatch(erro: Error, info: ErrorInfo) {
    console.error('Falha ao montar a tela', erro, info.componentStack)
  }

  render() {
    if (!this.state.falhou) return this.props.children
    return (
      <ErrorState
        title="Esta tela parou de funcionar"
        message="Tente de novo. Se continuar, avise a TI dizendo em qual tela aconteceu. O resto do sistema segue normal."
        onRetry={() => this.setState({ falhou: false })}
      />
    )
  }
}
