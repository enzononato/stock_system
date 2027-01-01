import { cn } from '@/lib/utils'

/** Verde = online, vermelha = offline, vazia = ninguém informou. O texto acompanha para quem não vê a cor. */
export function BolinhaOnline({ online, className }: { online: boolean | undefined; className?: string }) {
  const texto = online === undefined ? 'Sem informação' : online ? 'Online' : 'Offline'
  return (
    <span className={cn('inline-flex shrink-0', className)} title={texto}>
      <span
        aria-hidden="true"
        className={cn(
          'size-2.5 rounded-full',
          online === undefined ? 'border-2 border-gray-400' : online ? 'bg-green-500' : 'bg-red-600'
        )}
      />
      <span className="sr-only">{texto}</span>
    </span>
  )
}
