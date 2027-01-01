import type { AlertaRede } from '@/api/alertas'
import type { Alerta } from '@/api/painel'
import type { LinkInternet, ResumoZabbix, Servidor } from '@/api/zabbix'
import type { Site } from '@/api/sites'
import { ENDERECO_ALERTAS, GRAVIDADES_ALERTA } from '@/features/alertas/alertas'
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
  /** O que passou dos limites cadastrados. */
  ativos?: AlertaRede[]
  /** Chamados que passaram do prazo. */
  chamadosAtrasados?: number
  /** O que há de errado com a cópia de segurança (só o Gestor recebe). */
  copia?: string | null
}

/** Abaixo disto o link caiu por mais de 15 minutos no dia. */
const LINK_ESTAVEL_PCT = 99
const DISCO_CHEIO_PCT = 90
/** Média ou pior na escala do Zabbix. */
const GRAVIDADE_MINIMA = 3
const CAUSAS = 4

const rede = (tipo: string) => `/monitoramento?aba=equipamentos&tipo=${encodeURIComponent(tipo)}`

/** O que a TI precisa olhar agora, de todas as áreas: primeiro o que parou, depois o que vai parar. */
export function montarAtencao({ zabbix, links = [], servidores = [], sites = [], alertas = [], ativos = [], chamadosAtrasados = 0, copia }: Fontes): ItemAtencao[] {
  const passouDoLimite = ativos.map((a): ItemAtencao => ({
    chave: `limite-${a.id}`,
    texto: a.alvo_nome,
    detalhe: a.texto,
    link: ENDERECO_ALERTAS,
    tom: GRAVIDADES_ALERTA[a.gravidade].tom === 'danger' ? 'danger' : 'maintenance',
  }))
  const jaAvisado = (id: string, ...medidas: AlertaRede['medida'][]) =>
    ativos.some((a) => a.alvo_id === id && medidas.includes(a.medida))
  const parou: ItemAtencao[] = []
  const vaiParar: ItemAtencao[] = copia ? [{ chave: 'copia', texto: copia, detalhe: 'Cópia de segurança', link: '/copias', tom: 'danger' }] : []

  for (const { equipamento: e } of zabbix ? foraDoAr(zabbix) : []) {
    if (jaAvisado(e.id, 'link_fora', 'servidor_fora')) continue
    parou.push({
      chave: `fora-${e.id}`,
      texto: `${e.nome} está fora do ar`,
      detalhe: [nomeTipo(e.tipo), e.local].filter(Boolean).join(', '),
      link: rede(e.tipo),
      tom: 'danger',
    })
  }
  for (const s of sites) {
    if ((s.situacao !== 'fora' && s.situacao !== 'instavel') || jaAvisado(String(s.id), 'site_fora', 'site_lento')) continue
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
      link: '/sites',
      tom: 'maintenance',
    })
  }
  if (chamadosAtrasados > 0) {
    vaiParar.push({
      chave: 'chamados-atrasados',
      texto: chamadosAtrasados === 1 ? '1 chamado passou do prazo' : `${chamadosAtrasados} chamados passaram do prazo`,
      link: '/chamados?situacao=atrasados',
      tom: 'danger',
    })
  }
  for (const s of servidores) {
    if (jaAvisado(s.equipamento.id, 'disco')) continue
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
  return [...passouDoLimite, ...parou, ...vaiParar]
}
