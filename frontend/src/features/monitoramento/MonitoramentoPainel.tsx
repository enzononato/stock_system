import { useQuery } from '@tanstack/react-query'
import { ArrowRight } from 'lucide-react'
import { Link, useNavigate } from 'react-router-dom'
import { getResumoZabbix } from '@/api/zabbix'
import { StatusPill } from '@/components/ui/StatusPill'
import { getErrorMessage } from '@/lib/api-error'
import { SituacaoPorTipo } from './SituacaoPorTipo'
import { CHAVE_RESUMO, INTERVALO_LEITURA, contarPorNivel, formatarResposta, rotuloSituacao } from './monitoramento'

/** Bloco do painel inicial: links de internet, situação por tipo e problemas por nível. */
export function MonitoramentoPainel() {
  const navigate = useNavigate()
  const { data, isLoading, error } = useQuery({
    queryKey: CHAVE_RESUMO,
    queryFn: getResumoZabbix,
    refetchInterval: INTERVALO_LEITURA,
    retry: false,
  })
  const links = data?.equipamentos.filter((e) => e.tipo === 'Links') ?? []
  const seguranca = data?.problemas.filter((p) => p.seguranca).length ?? 0

  return (
    <section aria-label="Monitoramento" className="space-y-4 rounded-md border border-border bg-surface p-5">
      <div className="flex items-center justify-between border-b border-border pb-3">
        <div>
          <h2 className="text-body font-semibold text-foreground">Rede e servidores agora</h2>
          <p className="text-body-sm text-muted-foreground">Lido do Zabbix</p>
        </div>
        <Link
          to="/monitoramento"
          className="inline-flex items-center gap-1 text-xs font-medium text-foreground hover:underline"
        >
          Ver monitoramento <ArrowRight className="size-3" />
        </Link>
      </div>

      {data ? (
        <>
          <SituacaoPorTipo
            equipamentos={data.equipamentos}
            onSelect={(tipo) => navigate(`/monitoramento?aba=equipamentos&tipo=${encodeURIComponent(tipo)}`)}
          />
          <div className="grid gap-6 lg:grid-cols-2">
            <div>
              <h3 className="text-caption font-semibold text-muted-foreground">Links de internet</h3>
              {links.length === 0 ? (
                <p className="py-2 text-body-sm text-muted-foreground">Nenhum link monitorado.</p>
              ) : (
                <ul className="divide-y divide-border">
                  {links.map((l) => {
                    const { texto, tom } = rotuloSituacao(l)
                    return (
                      <li key={l.id} className="flex items-center justify-between gap-3 py-2">
                        <span className="min-w-0 truncate text-sm">{l.nome}</span>
                        <span className="flex shrink-0 items-center gap-3">
                          <span className="font-mono text-xs text-muted-foreground">
                            {formatarResposta(l.latencia_ms)}
                          </span>
                          <StatusPill status={texto} tone={tom} />
                        </span>
                      </li>
                    )
                  })}
                </ul>
              )}
            </div>
            <div>
              <h3 className="text-caption font-semibold text-muted-foreground">Problemas abertos</h3>
              <ul className="divide-y divide-border">
                {contarPorNivel(data.problemas).map((n) => (
                  <li key={n.nome} className="flex items-center justify-between py-2">
                    <StatusPill status={n.nome} tone={n.tom} />
                    <span className="font-mono text-sm">{n.total}</span>
                  </li>
                ))}
                <li className="flex items-center justify-between py-2 text-sm">
                  <span>Destes, falhas de segurança</span>
                  <span className="font-mono">{seguranca}</span>
                </li>
              </ul>
            </div>
          </div>
        </>
      ) : (
        <p className="py-4 text-body-sm text-muted-foreground" aria-live="polite">
          {isLoading ? 'Lendo o Zabbix...' : getErrorMessage(error)}
        </p>
      )}
    </section>
  )
}
