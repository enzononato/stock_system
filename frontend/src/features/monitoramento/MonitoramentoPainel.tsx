import { useQuery } from '@tanstack/react-query'
import { Plus } from 'lucide-react'
import { Link, useNavigate } from 'react-router-dom'
import { getResumoChamados } from '@/api/chamados'
import { CHAVE_COPIAS, listarCopias } from '@/api/copias'
import type { AlertasPainel } from '@/api/painel'
import { listarSites } from '@/api/sites'
import { getResumoZabbix, listarLinks, listarServidores } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { Quadro } from '@/components/ui/Quadro'
import { ErrorState } from '@/components/ui/StateBlocks'
import { ChamadosPainel } from '@/features/chamados/ChamadosPainel'
import { useAuth } from '@/contexts/AuthContext'
import { useAlertas } from '@/features/alertas/alertas'
import { Atencao } from '@/features/painel/Atencao'
import { CHAVE_CHAMADOS } from '@/features/chamados/rotulos'
import { montarAtencao } from '@/features/painel/montarAtencao'
import { CartoesSites } from '@/features/sites/CartoesSites'
import { CHAVE_SITES, ordenarSites } from '@/features/sites/sites'
import { LinksDoDia } from './CartoesLinks'
import { CHAVE_LINKS } from './links'
import { MaisQuedas } from './MaisQuedas'
import { SituacaoPorTipo } from './SituacaoPorTipo'
import { CHAVE_RESUMO, INTERVALO_LEITURA } from './monitoramento'

const classeLink = 'text-body-sm font-medium text-brand-text hover:underline'

/** Parte da rede no painel: o que precisa de atenção, cada tipo de equipamento, links e sites. */
export function MonitoramentoPainel({ alertas }: { alertas?: AlertasPainel }) {
  const navigate = useNavigate()
  const comum = { refetchInterval: INTERVALO_LEITURA, retry: false } as const
  const zabbix = useQuery({ queryKey: CHAVE_RESUMO, queryFn: getResumoZabbix, ...comum })
  const links = useQuery({ queryKey: CHAVE_LINKS, queryFn: listarLinks, enabled: zabbix.isSuccess, ...comum, refetchInterval: 60_000 })
  const servidores = useQuery({ queryKey: ['zabbix', 'servidores'], queryFn: listarServidores, enabled: zabbix.isSuccess, ...comum })
  const sites = useQuery({ queryKey: CHAVE_SITES, queryFn: listarSites, ...comum })

  const ativos = useAlertas()
  const { hasRole } = useAuth()
  const copias = useQuery({ queryKey: CHAVE_COPIAS, queryFn: listarCopias, enabled: hasRole('Gestor'), staleTime: 10 * 60_000, retry: false })
  const chamados = useQuery({ queryKey: [...CHAVE_CHAMADOS, 'resumo'], queryFn: getResumoChamados, ...comum, refetchInterval: 60_000 })

  const itens = montarAtencao({
    zabbix: zabbix.data,
    links: links.data,
    servidores: servidores.data,
    sites: sites.data,
    alertas: alertas?.alertas,
    ativos: ativos.data?.alertas,
    chamadosAtrasados: chamados.data?.atrasados,
    copia: copias.data?.problema,
  })

  return (
    <section aria-label="Monitoramento" className="space-y-4">
      {zabbix.data ? (
        <SituacaoPorTipo
          equipamentos={zabbix.data.equipamentos}
          onSelect={(tipo) => navigate(`/monitoramento?aba=equipamentos&tipo=${encodeURIComponent(tipo)}`)}
        />
      ) : (
        zabbix.isError && (
          <ErrorState error={zabbix.error} title="Sem leitura da rede" onRetry={() => zabbix.refetch()} className="py-6" />
        )
      )}
      {zabbix.isSuccess && (
        <Quadro
          titulo="Links de internet"
          descricao="Últimas 24 horas. Barra mais alta, resposta mais lenta."
          acao={<Link to="/monitoramento?aba=graficos" className={classeLink}>Ver os gráficos</Link>}
        >
          <LinksDoDia />
        </Quadro>
      )}
      <Quadro
        titulo="Sites"
        descricao="Últimas 24 horas. Barra mais alta, resposta mais lenta."
        acao={
          <div className="flex items-center gap-4">
            <Link to="/sites" className={classeLink}>Ver as quedas</Link>
            <Button asChild size="sm" variant="outline">
              <Link to="/sites?novo=1">
                <Plus aria-hidden="true" />
                Adicionar site
              </Link>
            </Button>
          </div>
        }
      >
        {sites.data?.length ? (
          <CartoesSites sites={ordenarSites(sites.data)} />
        ) : (
          <p className="py-2 text-body-sm text-muted-foreground">
            {sites.isError ? 'Não foi possível carregar os sites.' : sites.data ? 'Nenhum site acompanhado ainda.' : 'Carregando...'}
          </p>
        )}
      </Quadro>
      <div className="grid items-start gap-4 xl:grid-cols-2">
        <Quadro titulo="Precisa de atenção" descricao="Rede, sites, servidores e equipamentos, do mais urgente ao menos.">
          <Atencao itens={itens} lendo={zabbix.isLoading || sites.isLoading} />
        </Quadro>
        <div className="min-w-0 space-y-4">
          <Quadro
            titulo="Chamados em aberto"
            descricao="Os primeiros da fila."
            acao={<Link to="/chamados" className={classeLink}>Ver os chamados</Link>}
          >
            <ChamadosPainel />
          </Quadro>
          {zabbix.isSuccess && (
            <Quadro
              titulo="Quem mais caiu"
              descricao="Últimos 7 dias."
              acao={<Link to="/monitoramento?aba=graficos" className={classeLink}>Ver os gráficos</Link>}
            >
              <MaisQuedas dias={7} limite={5} />
            </Quadro>
          )}
        </div>
      </div>
    </section>
  )
}
