import type { Alerta } from '@/api/painel'
import type { LinkInternet, ResumoZabbix, Servidor } from '@/api/zabbix'
import type { Site } from '@/api/sites'
import { foraDoAr, nomeTipo } from '@/features/monitoramento/monitoramento'
import { agruparPorCausa } from '@/features/monitoramento/problemas'
import { ROTULO_TIPO_ALERTA } from './alertas'

export interface ItemAtencao {
  chave: string
  /** Quem e o que aconteceu, numa frase. */
  texto: string
  detalhe?: string
  link: string
  tom: 'danger' | 'maintenance'
}

interface Fontes {
  zabbix?: ResumoZabbix
  links?: LinkInternet[]
  servidores?: Servidor[]
  sites?: Site[]
  alertas?: Alerta[]
}

/** Abaixo disto o link caiu por mais de 15 minutos no dia. */
const LINK_ESTAVEL_PCT = 99
const DISCO_CHEIO_PCT = 90
/** Média ou pior na escala do Zabbix. */
const GRAVIDADE_MINIMA = 3
const CAUSAS = 4

const rede = (tipo: string) => `/monitoramento?aba=equipamentos&tipo=${encodeURIComponent(tipo)}`

/** O que a TI precisa olhar agora, de todas as áreas: primeiro o que parou, depois o que vai parar. */
export function montarAtencao({ zabbix, links = [], servidores = [], sites = [], alertas = [] }: Fontes): ItemAtencao[] {
  const parou: ItemAtencao[] = []
  const vaiParar: ItemAtencao[] = []

  for (const { equipamento: e } of zabbix ? foraDoAr(zabbix) : []) {
    parou.push({
      chave: `fora-${e.id}`,
      texto: `${e.nome} está fora do ar`,
      detalhe: [nomeTipo(e.tipo), e.local].filter(Boolean).join(', '),
      link: rede(e.tipo),
      tom: 'danger',
    })
  }
  for (const s of sites) {
    if (s.situacao !== 'fora' && s.situacao !== 'instavel') continue
    parou.push({
      chave: `site-${s.id}`,
      texto: s.situacao === 'fora' ? `O site ${s.nome} está fora do ar` : `O site ${s.nome} está instável`,
      detalhe: s.erro ?? undefined,
      link: '/sites',
      tom: s.situacao === 'fora' ? 'danger' : 'maintenance',
    })
  }
  for (const { equipamento: e, disponibilidade_pct: pct } of links) {
    if (pct === null || pct >= LINK_ESTAVEL_PCT || e.situacao === 'fora') continue
    parou.push({
      chave: `link-${e.id}`,
      texto: `${e.nome} caiu nas últimas 24 horas`,
      detalhe: `Ficou no ar ${pct.toLocaleString('pt-BR', { maximumFractionDigits: 1 })}% do tempo`,
      link: '/monitoramento',
      tom: 'maintenance',
    })
  }
  for (const s of servidores) {
    for (const d of s.discos.filter((x) => x.usado_pct >= DISCO_CHEIO_PCT)) {
      vaiParar.push({
        chave: `disco-${s.equipamento.id}-${d.nome}`,
        texto: `${s.equipamento.nome} está com o disco ${d.nome} ${d.usado_pct}% cheio`,
        detalhe: nomeTipo(s.equipamento.tipo),
        link: '/monitoramento',
        tom: 'danger',
      })
    }
  }
  const porTipo = new Map<Alerta['tipo'], number>()
  for (const a of alertas) if (a.severidade === 'alta') porTipo.set(a.tipo, (porTipo.get(a.tipo) ?? 0) + 1)
  for (const [tipo, total] of porTipo) {
    vaiParar.push({ chave: `alerta-${tipo}`, texto: `${ROTULO_TIPO_ALERTA[tipo]}: ${total}`, link: '#alertas', tom: 'danger' })
  }
  const causas = agruparPorCausa(
    (zabbix?.problemas ?? []).filter((p) => p.equipamento.tipo === 'PCs' && p.severidade >= GRAVIDADE_MINIMA)
  )
  for (const c of causas.filter((g) => !g.rotina).slice(0, CAUSAS)) {
    vaiParar.push({
      chave: `causa-${c.causa}`,
      texto: `${c.causa} em ${c.equipamentos} ${c.equipamentos === 1 ? 'computador' : 'computadores'}`,
      link: '/monitoramento?aba=problemas',
      tom: 'maintenance',
    })
  }
  return [...parou, ...vaiParar]
}
