import { Label } from '@/components/ui/label'

export const selectClass =
  'flex h-9 w-full rounded border border-input bg-surface-alt px-3 py-2 text-sm text-foreground focus-visible:ring-1 focus-visible:ring-ring disabled:cursor-not-allowed disabled:opacity-40'

export const textareaClass =
  'w-full rounded border border-input bg-surface-alt px-3 py-2 text-sm text-foreground placeholder:text-muted-foreground focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-ring'

interface FiltroSelectProps {
  id: string
  rotulo: string
  valor: string
  onChange: (valor: string) => void
  opcoes: { valor: string; texto: string }[]
}

export function FiltroSelect({ id, rotulo, valor, onChange, opcoes }: FiltroSelectProps) {
  return (
    <div className="flex min-w-44 flex-col gap-1.5">
      <Label htmlFor={id}>{rotulo}</Label>
      <select id={id} className={selectClass} value={valor} onChange={(e) => onChange(e.target.value)}>
        <option value="">Todos</option>
        {opcoes.map((o) => (
          <option key={o.valor} value={o.valor}>
            {o.texto}
          </option>
        ))}
      </select>
    </div>
  )
}
