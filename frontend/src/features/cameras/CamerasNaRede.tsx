import { useQuery } from '@tanstack/react-query'
import { getResumoZabbix } from '@/api/zabbix'
import { StatusPill } from '@/components/ui/StatusPill'
import { CHAVE_RESUMO, INTERVALO_LEITURA, rotuloSituacao } from '@/features/monitoramento/monitoramento'

/** Sem o vídeo, o Zabbix ainda diz quais câmeras respondem na rede. Sem o Zabbix, não mostra nada. */
export function CamerasNaRede() {
  const { data } = useQuery({
    queryKey: CHAVE_RESUMO,
    queryFn: getResumoZabbix,
    refetchInterval: INTERVALO_LEITURA,
    retry: false,
  })
  const cameras = (data?.equipamentos ?? [])
    .filter((e) => e.tipo === 'Cameras')
    .sort((a, b) => Number(b.situacao === 'fora') - Number(a.situacao === 'fora') || a.nome.localeCompare(b.nome, 'pt-BR'))
  if (cameras.length === 0) return null

  return (
    <section aria-label="Câmeras na rede" className="surface-panel p-5">
      <div className="mb-3 flex flex-wrap items-baseline justify-between gap-2">
        <h2 className="text-heading-sm font-semibold">Câmeras na rede</h2>
        <p className="text-body-sm text-muted-foreground">
          {cameras.filter((c) => c.situacao === 'no_ar').length} de {cameras.length} respondendo
        </p>
      </div>
      <ul className="grid gap-x-6 sm:grid-cols-2 xl:grid-cols-3">
        {cameras.map((c) => {
          const { texto, tom } = rotuloSituacao(c)
          return (
            <li key={c.id} className="flex items-center justify-between gap-3 border-b border-border py-2">
              <span className="min-w-0">
                <span className="block truncate text-sm font-medium">{c.nome}</span>
                <span className="block truncate text-xs text-muted-foreground">
                  {[c.local, c.ip].filter(Boolean).join(', ')}
                </span>
              </span>
              <StatusPill status={texto} tone={tom} />
            </li>
          )
        })}
      </ul>
    </section>
  )
}
