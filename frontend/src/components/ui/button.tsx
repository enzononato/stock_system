import * as React from 'react'
import { Slot } from '@radix-ui/react-slot'
import { cva, type VariantProps } from 'class-variance-authority'
import { Loader2 } from 'lucide-react'
import { cn } from '@/lib/utils'

const buttonVariants = cva(
  'inline-flex items-center justify-center gap-2 ui-action whitespace-nowrap rounded-md text-sm font-semibold transition-colors duration-micro focus-visible:ring-1 focus-visible:ring-ring disabled:pointer-events-none disabled:opacity-40 select-none [&_svg]:pointer-events-none [&_svg]:size-4 [&_svg]:shrink-0',
  {
    variants: {
      variant: {
        default: 'bg-primary text-primary-foreground hover:bg-[#23558F] active:bg-[#001D42] dark:ring-1 dark:ring-inset dark:ring-border-strong',
        // Mantida por compatibilidade: várias páginas pedem "gradient".
        // No design monocromático não há gradiente, então renderiza como default.
        gradient: 'bg-primary text-primary-foreground hover:bg-[#23558F] active:bg-[#001D42] dark:ring-1 dark:ring-inset dark:ring-border-strong',
        destructive: 'bg-destructive text-destructive-foreground hover:opacity-90',
        outline: 'border border-border bg-surface text-foreground hover:border-border-strong hover:bg-surface-alt',
        secondary: 'bg-surface-alt text-foreground border border-border hover:border-border-strong',
        ghost: 'text-foreground hover:bg-surface-alt',
        link: 'text-foreground underline-offset-4 hover:underline',
      },
      size: {
        default: 'h-10 px-4 py-2',
        sm: 'h-8 px-3 text-xs',
        lg: 'h-11 px-6 text-sm',
        icon: 'ui-icon h-10 w-10',
      },
    },
    defaultVariants: { variant: 'default', size: 'default' },
  }
)

export interface ButtonProps
  extends React.ButtonHTMLAttributes<HTMLButtonElement>,
    VariantProps<typeof buttonVariants> {
  asChild?: boolean
  /** Mostra spinner, desabilita e ignora cliques enquanto a ação está em andamento. */
  loading?: boolean
}

const Button = React.forwardRef<HTMLButtonElement, ButtonProps>(
  ({ className, variant, size, asChild = false, loading = false, disabled, onClick, children, 'aria-busy': ariaBusy, ...props }, ref) => {
    const Comp = asChild ? Slot : 'button'
    const handleClick = (e: React.MouseEvent<HTMLButtonElement>) => {
      if (loading) {
        e.preventDefault()
        return
      }
      onClick?.(e)
    }
    return (
      <Comp
        className={cn(buttonVariants({ variant, size, className }))}
        ref={ref}
        disabled={disabled || loading}
        onClick={handleClick}
        {...props}
        aria-busy={loading ? true : ariaBusy}
      >
        {asChild ? (
          // Slot exige um único filho: o spinner só entra no <button> real.
          children
        ) : (
          <>
            {loading && <Loader2 aria-hidden="true" className="animate-spin motion-reduce:animate-none" />}
            {children}
          </>
        )}
      </Comp>
    )
  }
)
Button.displayName = 'Button'

export { Button, buttonVariants }

