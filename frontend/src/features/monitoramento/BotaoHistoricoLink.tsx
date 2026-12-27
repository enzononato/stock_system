import { getHistoricoLink, type EquipamentoMonitorado } from '@/api/zabbix'
import { BotaoHistorico } from './HistoricoDialog'
import { PERIODOS_LINK } from './graficos'
import { CHAVE_LINKS, nomeDoLink } from './links'
import { rotuloSituacao } from './monitoramento'

/** Histórico de um link de internet, pelo ping do Zabbix. */
export function BotaoHistoricoLink({ equipamento: e, className }: { equipamento: EquipamentoMonitorado; className?: string }) {
  const { lugar, detalhe } = nomeDoLink(e.nome)
  return (
    <BotaoHistorico
      nome={e.nome}
      titulo={lugar}
      situacao={rotuloSituacao(e)}
      endereco={e.ip ?? detalhe}
      medida="Latência"
      periodos={PERIODOS_LINK}
      periodoInicial="24h"
      chave={[...CHAVE_LINKS, e.id]}
      ler={(periodo) => getHistoricoLink(e.id, periodo)}
      comecouEm={(quando) => `As leituras deste link começaram em ${quando}. Antes disso o Zabbix não tem a latência dele.`}
      className={className}
    />
  )
}
