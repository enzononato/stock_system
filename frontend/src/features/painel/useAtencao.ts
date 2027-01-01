import { useQuery } from '@tanstack/react-query'
import { getResumoChamados } from '@/api/chamados'
import { CHAVE_COPIAS, listarCopias } from '@/api/copias'
import type { AlertasPainel } from '@/api/painel'
import { listarSites } from '@/api/sites'
import { getResumoZabbix, listarLinks, listarServidores } from '@/api/zabbix'
import { useAuth } from '@/contexts/AuthContext'
import { useAlertas } from '@/features/alertas/alertas'
import { CHAVE_CHAMADOS } from '@/features/chamados/rotulos'
import { CHAVE_LINKS } from '@/features/monitoramento/links'
import { CHAVE_RESUMO, INTERVALO_LEITURA } from '@/features/monitoramento/monitoramento'
import { CHAVE_SITES } from '@/features/sites/sites'
import { montarAtencao } from './montarAtencao'

/**
 * As leituras de todas as áreas e a lista do que precisa de atenção, para o Painel e para a TV.
 * `soOQueParou`: sem os avisos que podem esperar (computadores, cadastro e cópia de segurança).
 */
export function useAtencao({ alertas, soOQueParou = false }: { alertas?: AlertasPainel; soOQueParou?: boolean } = {}) {
  const { hasRole } = useAuth()
  const comum = { refetchInterval: INTERVALO_LEITURA, retry: false } as const
  const zabbix = useQuery({ queryKey: CHAVE_RESUMO, queryFn: getResumoZabbix, ...comum })
  const links = useQuery({ queryKey: CHAVE_LINKS, queryFn: listarLinks, enabled: zabbix.isSuccess, ...comum })
  const servidores = useQuery({ queryKey: ['zabbix', 'servidores'], queryFn: listarServidores, enabled: zabbix.isSuccess, ...comum })
  const sites = useQuery({ queryKey: CHAVE_SITES, queryFn: listarSites, ...comum })
  const ativos = useAlertas()
  const chamados = useQuery({ queryKey: [...CHAVE_CHAMADOS, 'resumo'], queryFn: getResumoChamados, ...comum })
  const copias = useQuery({
    queryKey: CHAVE_COPIAS,
    queryFn: listarCopias,
    enabled: hasRole('Gestor') && !soOQueParou,
    staleTime: 10 * 60_000,
    retry: false,
  })

  const itens = montarAtencao({
    zabbix: soOQueParou && zabbix.data ? { ...zabbix.data, problemas: [] } : zabbix.data,
    links: links.data,
    servidores: servidores.data,
    sites: sites.data,
    alertas: alertas?.alertas,
    ativos: ativos.data?.alertas,
    chamadosAtrasados: chamados.data?.atrasados,
    copia: copias.data?.problema,
  })
  return { itens, zabbix, links, sites, chamados }
}
