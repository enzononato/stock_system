import type { Problema } from '@/api/zabbix'
import type { StatusTone } from '@/lib/status'

/** O que o aviso do Zabbix quer dizer, em português. */
export interface Leitura {
  /** Junta os avisos de mesmo motivo, de máquinas diferentes. */
  causa: string
  /** O caso desta máquina (ex.: qual disco). */
  titulo: string
  /** Acontece todo dia e não pede ação: computador desligado, programa de fabricante parado. */
  rotina: boolean
}

const RE_DISCO = /FS \[([^\]]*)\]/
const RE_SERVICO = /^Windows: "([^"]+)" \((.*)\) is not running/
/** Serviços que fazem falta quando param. Os demais (Intel, HP, Dell...) são rotina. */
const SERVICOS_IMPORTANTES: [RegExp, string][] = [
  [/^(EP|AVP|mc-fw)/i, 'Antivírus parado'],
  [/^AnyDesk/i, 'AnyDesk parado'],
  [/^mysql/i, 'Banco de dados MySQL parado'],
  [/^Veeam/i, 'Backup (Veeam) parado'],
  [/^telegraf/i, 'Coleta de dados (Telegraf) parada'],
]

function letraDoDisco(nome: string): string {
  const dentro = RE_DISCO.exec(nome)?.[1] ?? ''
  return /([A-Z]:)/.exec(dentro)?.[1] ?? dentro
}

function dias(nome: string): string {
  const n = /current: (\d+) days?/.exec(nome)?.[1]
  return n ? ` há ${Number(n).toLocaleString('pt-BR')} dias` : ''
}

const igual = (causa: string, rotina = false): Leitura => ({ causa, titulo: causa, rotina })

export function lerProblema(p: Pick<Problema, 'nome' | 'outro_antivirus'>): Leitura {
  const { nome } = p
  if (/^Computador desligado/i.test(nome)) return igual('Computador desligado ou fora da rede', true)
  if (/sem resposta ao ping|unavailable by icmp/i.test(nome)) return igual('Não responde na rede')
  if (/No Security KB/i.test(nome))
    return { causa: 'Sem atualização de segurança', titulo: `Sem atualização de segurança${dias(nome)}`, rotina: false }
  if (/No KB installed/i.test(nome))
    return { causa: 'Sem nenhuma atualização do Windows', titulo: `Sem atualização do Windows${dias(nome)}`, rotina: false }
  if (/Space is critically low/i.test(nome))
    return { causa: 'Disco quase cheio (mais de 90%)', titulo: `Disco ${letraDoDisco(nome)} quase cheio`, rotina: false }
  if (/Space is low/i.test(nome))
    return { causa: 'Disco enchendo (mais de 80%)', titulo: `Disco ${letraDoDisco(nome)} enchendo`, rotina: false }
  const firewall = /Firewall \[(\w+)\] is disabled/i.exec(nome)?.[1]
  if (firewall) {
    const rede = { Domain: 'da empresa', Private: 'particular', Public: 'pública' }[firewall] ?? firewall
    return { causa: 'Firewall do Windows desligado', titulo: `Firewall do Windows desligado na rede ${rede}`, rotina: false }
  }
  if (/^Windows: Defender/i.test(nome))
    return p.outro_antivirus ? igual('Defender desligado, com outro antivírus ativo', true) : igual('Defender desligado')
  if (/High memory|memory utilization/i.test(nome)) return igual('Memória no limite')
  if (/CPU/.test(nome)) return igual('Processador sobrecarregado')
  if (/Disk (read|write) request/i.test(nome)) return igual('Disco lento')
  if (/Is not licensed/i.test(nome)) return igual('Windows não ativado')
  if (/Link down/i.test(nome)) return igual('Placa de rede sem conexão', true)
  if (/description has changed/i.test(nome)) return igual('Windows mudou de versão', true)
  if (/^Zabbix server:/i.test(nome))
    return { causa: 'O próprio Zabbix precisa de ajuste', titulo: nome.replace(/^Zabbix server:\s*/i, ''), rotina: false }
  const servico = RE_SERVICO.exec(nome)
  if (servico) {
    const importante = SERVICOS_IMPORTANTES.find(([padrao]) => padrao.test(servico[1]))
    if (importante) return igual(importante[1])
    return { causa: 'Programa de fundo parado', titulo: `${servico[2]} parado`, rotina: true }
  }
  // Aviso que ainda não tem tradução: aparece como veio, sem o prefixo do modelo.
  return igual(nome.replace(/^Windows( updates)?:\s*/i, ''))
}

export interface GrupoDeCausa {
  causa: string
  rotina: boolean
  /** Do mais grave ao mais leve, como vieram. */
  problemas: Problema[]
  equipamentos: number
  nivel: { nome: string; tom: StatusTone }
  severidade: number
}

/** Uma linha por causa: primeiro as mais graves, depois as que atingem mais equipamentos. */
export function agruparPorCausa(problemas: Problema[]): GrupoDeCausa[] {
  const grupos = new Map<string, { rotina: boolean; problemas: Problema[] }>()
  for (const p of problemas) {
    const { causa, rotina } = lerProblema(p)
    const g = grupos.get(causa) ?? { rotina, problemas: [] }
    g.problemas.push(p)
    grupos.set(causa, g)
  }
  return [...grupos.entries()]
    .map(([causa, g]) => {
      const pior = g.problemas.reduce((a, b) => (b.severidade > a.severidade ? b : a))
      return {
        causa,
        ...g,
        equipamentos: new Set(g.problemas.map((p) => p.equipamento.id)).size,
        nivel: { nome: pior.nivel?.nome ?? 'Sem nível', tom: pior.nivel?.tom ?? 'neutral' },
        severidade: pior.severidade,
      }
    })
    .sort(
      (a, b) =>
        Number(a.rotina) - Number(b.rotina) || b.severidade - a.severidade || b.equipamentos - a.equipamentos ||
        a.causa.localeCompare(b.causa, 'pt-BR')
    )
}
