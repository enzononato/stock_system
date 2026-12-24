import { useMemo } from 'react'
import { useQuery } from '@tanstack/react-query'
import { listarCameras } from '@/api/cameras'
import { Checkbox } from '@/components/ui/checkbox'

interface CidadesCamerasProps {
  value: string[]
  onChange: (grupos: string[]) => void
  idPrefixo: string
}

/** Caixas de marcar com as cidades (grupos) da lista de câmeras, para liberar ao Agente de portaria. */
export function CidadesCameras({ value, onChange, idPrefixo }: CidadesCamerasProps) {
  const consulta = useQuery({ queryKey: ['cameras'], queryFn: listarCameras, staleTime: 5 * 60_000 })
  // Cidades da ponte e as já marcadas (mesmo que a ponte esteja fora do ar).
  const cidades = useMemo(
    () => [...new Set([...(consulta.data ?? []).map((c) => c.grupo), ...value])].sort((a, b) => a.localeCompare(b)),
    [consulta.data, value]
  )

  if (consulta.isLoading) return <p className="text-caption text-muted-foreground">Carregando cidades…</p>
  return (
    <fieldset className="space-y-1.5">
      <legend className="mb-1 text-body-sm font-medium text-foreground">Cidades das câmeras</legend>
      {consulta.isError && (
        <p className="text-caption text-muted-foreground">
          Não foi possível falar com o computador das câmeras agora. Você pode marcar as cidades depois.
        </p>
      )}
      {cidades.map((cidade) => {
        const id = `${idPrefixo}-${cidade}`
        const marcada = value.includes(cidade)
        return (
          <div key={cidade} className="flex items-center gap-2">
            <Checkbox
              id={id}
              checked={marcada}
              onCheckedChange={(v) => onChange(v ? [...value, cidade].sort() : value.filter((c) => c !== cidade))}
            />
            <label htmlFor={id} className="cursor-pointer text-body-sm text-foreground">
              {cidade}
            </label>
          </div>
        )
      })}
      {!consulta.isError && cidades.length === 0 && (
        <p className="text-caption text-muted-foreground">Nenhuma câmera cadastrada na ponte.</p>
      )}
    </fieldset>
  )
}
