import type {
  EquipamentoMonitorado,
  ItemForaDoZabbix,
  LeituraMaquina,
  Maquina,
  NivelFalha,
  Pendencia,
  Problema,
  ResumoZabbix,
  SituacaoEquipamento,
} from '@/api/zabbix'
import type { StatusTone } from '@/lib/status'

/** Chave única da leitura do Zabbix: painel e tela de monitoramento dividem o mesmo resultado. */
export const CHAVE_RESUMO = ['zabbix', 'resumo'] as const
export const CHAVE_MAQUINAS = ['zabbix', 'maquinas'] as const
export const CHAVE_CONFERENCIA = ['zabbix', 'conferencia'] as const
export const CHAVE_NIVEIS = ['zabbix', 'niveis'] as const
/** O servidor relê o Zabbix no máximo a cada 30 s; a tela pergunta a cada minuto. */
export const INTERVALO_LEITURA = 60_000

/** Grupo do Zabbix com os computadores. Desligar no fim do dia é rotina, não é queda. */
export const COMPUTADORES = 'PCs'
/** O que derruba mais gente vem primeiro; tipo fora da lista entra antes dos computadores. */
const ORDEM_TIPOS = [
  'Links', 'Firewalls', 'Servidores', 'Maquinas virtuais', 'Switches', 'APs', 'Nobreaks', 'Cameras', 'Catracas',
  'Impressoras',
]

/** Nomes dos grupos do Zabbix, escritos como se fala. */
const NOMES_TIPOS: Record<string, string> = {
  APs: 'Access points',
  Cameras: 'Câmeras',
  'Maquinas virtuais': 'Máquinas virtuais',
  PCs: 'Computadores',
  'Zabbix servers': 'Servidor do Zabbix',
}

export function nomeTipo(tipo: string): string {
  return NOMES_TIPOS[tipo] ?? tipo
}

export interface ResumoTipo {
  tipo: string
  total: number
  noAr: number
  fora: number
  /** Há equipamento fora do ar que deveria estar ligado. */
  alerta: boolean
}

function posicao(tipo: string): number {
  if (tipo === COMPUTADORES) return ORDEM_TIPOS.length + 1
  const indice = ORDEM_TIPOS.indexOf(tipo)
  return indice === -1 ? ORDEM_TIPOS.length : indice
}

export function resumirTipos(equipamentos: EquipamentoMonitorado[]): ResumoTipo[] {
  const tipos = new Map<string, ResumoTipo>()
  for (const { tipo, situacao } of equipamentos) {
    const atual = tipos.get(tipo) ?? { tipo, total: 0, noAr: 0, fora: 0, alerta: false }
    atual.total += 1
    if (situacao === 'no_ar') atual.noAr += 1
    if (situacao === 'fora') atual.fora += 1
    atual.alerta = atual.fora > 0 && tipo !== COMPUTADORES
    tipos.set(tipo, atual)
  }
  return [...tipos.values()].sort(
    (a, b) => posicao(a.tipo) - posicao(b.tipo) || a.tipo.localeCompare(b.tipo, 'pt-BR')
  )
}

export interface CelulaMapa {
  total: number
  noAr: number
  fora: number
}

/** Unidades × tipos. Tipo sem unidade nenhuma (links) fica de fora: tem quadro próprio. */
export function montarMapa(equipamentos: EquipamentoMonitorado[]): {
  tipos: string[]
  linhas: { local: string | null; celulas: Map<string, CelulaMapa> }[]
} {
  const comLocal = new Set(equipamentos.filter((e) => e.local).map((e) => e.tipo))
  const visiveis = equipamentos.filter((e) => comLocal.has(e.tipo))
  const locais = new Map<string | null, EquipamentoMonitorado[]>()
  for (const e of visiveis) locais.set(e.local, [...(locais.get(e.local) ?? []), e])
  return {
    tipos: resumirTipos(visiveis).map((t) => t.tipo),
    linhas: [...locais.entries()]
      .sort(([a, ea], [b, eb]) => Number(a === null) - Number(b === null) || eb.length - ea.length)
      .map(([local, lista]) => ({ local, celulas: new Map(resumirTipos(lista).map((t) => [t.tipo, t])) })),
  }
}

/** Fora do ar agora, sem os computadores, do que caiu há mais tempo ao mais recente. */
export function foraDoAr(dados: Pick<ResumoZabbix, 'equipamentos' | 'problemas'>): {
  equipamento: EquipamentoMonitorado
  desde: string | null
}[] {
  return dados.equipamentos
    .filter((e) => e.situacao === 'fora' && e.tipo !== COMPUTADORES)
    .map((equipamento) => {
      const queda = dados.problemas.find((p) => p.equipamento.id === equipamento.id && /ping|fora do ar/i.test(p.nome))
      return { equipamento, desde: queda?.desde ?? null }
    })
    .sort((a, b) => (a.desde ?? '9').localeCompare(b.desde ?? '9') || a.equipamento.nome.localeCompare(b.equipamento.nome, 'pt-BR'))
}

const SITUACOES: Record<SituacaoEquipamento, { texto: string; tom: StatusTone }> = {
  no_ar: { texto: 'No ar', tom: 'available' },
  fora: { texto: 'Fora do ar', tom: 'danger' },
  manutencao: { texto: 'Em manutenção', tom: 'maintenance' },
  sem_dados: { texto: 'Sem dados', tom: 'neutral' },
}

export function rotuloSituacao(e: Pick<EquipamentoMonitorado, 'tipo' | 'situacao'>): { texto: string; tom: StatusTone } {
  if (e.situacao === 'fora' && e.tipo === COMPUTADORES) return { texto: 'Desligado', tom: 'retired' }
  return SITUACOES[e.situacao]
}

export const SEM_NIVEL = 'Sem nível'

export function contarPorNivel(problemas: Pick<Problema, 'nivel'>[]): { nome: string; tom: StatusTone; total: number }[] {
  const totais = new Map<string, { nome: string; tom: StatusTone; total: number }>()
  for (const { nivel } of problemas) {
    const nome = nivel?.nome ?? SEM_NIVEL
    const atual = totais.get(nome) ?? { nome, tom: nivel?.tom ?? 'neutral', total: 0 }
    atual.total += 1
    totais.set(nome, atual)
  }
  const lista = [...totais.values()]
  return [...lista.filter((n) => n.nome !== SEM_NIVEL), ...lista.filter((n) => n.nome === SEM_NIVEL)]
}

export function haQuanto(desde: string, agora: Date = new Date()): string {
  const minutos = Math.floor((agora.getTime() - new Date(desde).getTime()) / 60_000)
  if (minutos < 1) return 'agora'
  if (minutos < 60) return `há ${minutos} min`
  const horas = Math.floor(minutos / 60)
  if (horas < 24) return `há ${horas} h`
  const dias = Math.floor(horas / 24)
  return `há ${dias} ${dias === 1 ? 'dia' : 'dias'}`
}

export function formatarResposta(ms: number | null): string {
  return ms === null ? '—' : `${ms.toLocaleString('pt-BR', { maximumFractionDigits: 1 })} ms`
}

/** Gravidades do Zabbix com os nomes que ele usa em português. */
export const GRAVIDADES = ['Não classificada', 'Informação', 'Atenção', 'Média', 'Alta', 'Desastre']

export const CORES: { tom: NivelFalha['tom']; nome: string }[] = [
  { tom: 'danger', nome: 'Vermelho' },
  { tom: 'maintenance', nome: 'Laranja' },
  { tom: 'pending', nome: 'Amarelo' },
  { tom: 'loaned', nome: 'Azul' },
  { tom: 'available', nome: 'Verde' },
  { tom: 'neutral', nome: 'Cinza' },
]

/** Da mais urgente à menos urgente. */
export const PENDENCIAS: { codigo: Pendencia; texto: string; tom: StatusTone }[] = [
  { codigo: 'sem_antivirus', texto: 'Sem antivírus', tom: 'danger' },
  { codigo: 'sem_atualizacao', texto: 'Sem atualização', tom: 'maintenance' },
  { codigo: 'windows_sem_suporte', texto: 'Windows 10', tom: 'maintenance' },
  { codigo: 'disco_cheio', texto: 'Disco cheio', tom: 'maintenance' },
  { codigo: 'windows_nao_ativado', texto: 'Windows não ativado', tom: 'pending' },
  { codigo: 'sem_bitlocker', texto: 'Sem BitLocker', tom: 'neutral' },
]

export function contarPendencias(maquinas: Pick<Maquina, 'pendencias'>[]): Record<Pendencia, number> {
  const totais = Object.fromEntries(PENDENCIAS.map((p) => [p.codigo, 0])) as Record<Pendencia, number>
  for (const m of maquinas) for (const p of m.pendencias) totais[p] += 1
  return totais
}

export function textoAtualizacao(dias: number | null): string {
  if (dias === null) return '—'
  if (dias === 0) return 'hoje'
  return `há ${dias} ${dias === 1 ? 'dia' : 'dias'}`
}

/** "—" quando o Zabbix não leu o antivírus; "Nenhum" só quando leu e não achou. */
export function textoAntivirus(m: Pick<LeituraMaquina, 'antivirus' | 'pendencias'>): string {
  return m.antivirus ?? (m.pendencias.includes('sem_antivirus') ? 'Nenhum ativo' : '—')
}

const COMPARADOS_PELO_HOST = ['Notebook', 'Desktop']

export function textoMotivo({ motivo, tipo }: Pick<ItemForaDoZabbix, 'motivo' | 'tipo'>): string {
  if (motivo === 'nao_encontrado') return 'Não está no Zabbix'
  if (motivo === 'ambiguo') return 'Nome ou IP repetido no Zabbix'
  return COMPARADOS_PELO_HOST.includes(tipo) ? 'Preencher o Host' : 'Preencher o IP'
}

export function simNao(valor: boolean | null): string {
  if (valor === null) return '—'
  return valor ? 'Sim' : 'Não'
}
