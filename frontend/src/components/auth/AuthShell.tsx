import type { ReactNode } from 'react'
import { LockKeyhole } from 'lucide-react'
import './auth.css'

interface AuthShellProps {
  titulo: string
  descricao?: string
  children: ReactNode
}

export default function AuthShell({ titulo, descricao, children }: AuthShellProps) {
  return (
    <main className="auth-layout bg-background text-foreground">
      <div className="auth-brand">
        <img src="/logo-revalle.png" width="148" height="52" alt="Revalle" />
        <img className="auth-drawing" src="/patrimonio.svg" alt="" width="640" height="408" />
        <p>Estoque <span>&amp;</span><br /> patrimônio</p>
      </div>
      <section className="auth-entry" aria-labelledby="auth-title">
        <div className="w-full min-w-0 max-w-sm mx-auto my-auto">
          <p className="flex items-center gap-2 text-sm font-medium text-brand-text">
            <LockKeyhole size={16} aria-hidden /> Acesso restrito
          </p>
          <h1 id="auth-title" className="mt-4 text-3xl sm:text-4xl font-semibold tracking-tight text-balance">{titulo}</h1>
          {descricao && <p className="mt-3 text-sm text-muted-foreground leading-relaxed">{descricao}</p>}
          <div className="mt-7 border-t border-border pt-7">{children}</div>
        </div>
      </section>
    </main>
  )
}
