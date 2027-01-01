import { useQuery } from '@tanstack/react-query'
import { listarAlertas, listarLimites, type GravidadeAlerta, type Limite, type MedidaAlerta } from '@/api/alertas'
import type { Site } from '@/api/sites'
import type { EquipamentoMonitorado } from '@/api/zabbix'
import type { StatusTone } from '@/lib/status'

export const CHAVE_ALERTAS = ['alertas', 'ativos'] as const
export const CHAVE_LIMITES = ['alertas', 'limites'] as const
/** O servidor confere os limites a cada minuto. */
export const INTERVALO_ALERTAS = 60_000
export const ENDERECO_ALERTAS = '/monitoramento?aba=alertas'

interface InfoMedida {
  nome: string
  /** `null` = não há número: basta acontecer. */
  unidade: '%' | 'ms' | 'dias' | null
  maximo: number
  todos: string
  /** O número que o formulário sugere. */
  sugestao: number
  explicacao?: string
}

/** Da mais urgente à menos urgente, como aparecem na tela. */
export const MEDIDAS: Record<MedidaAlerta, InfoMedida> = {
  link_fora: { nome: 'Internet fora do ar', unidade: null, maximo: 0, sugestao: 0, todos: 'Todos os links' },
  site_fora: { nome: 'Site fora do ar', unidade: null, maximo: 0, sugestao: 0, todos: 'Todos os sites', explicacao: 'O sistema visita cada site a cada minuto.' },
  energia: {
    nome: 'Falta de energia', unidade: '%', maximo: 100, sugestao: 60, todos: 'Todas as unidades',
    explicacao:
      'O nobreak não informa a bateria ao Zabbix. Por isso o sistema deduz: avisa quando boa parte dos equipamentos da unidade, sem contar computadores, para de responder ao mesmo tempo.',
  },
  servidor_fora: { nome: 'Servidor fora do ar', unidade: null, maximo: 0, sugestao: 0, todos: 'Todos os servidores' },
  processador: { nome: 'Processador', unidade: '%', maximo: 100, sugestao: 90, todos: 'Todos os servidores' },
  memoria: { nome: 'Memória', unidade: '%', maximo: 100, sugestao: 90, todos: 'Todos os servidores' },
  disco: { nome: 'Disco', unidade: '%', maximo: 100, sugestao: 90, todos: 'Todos os servidores', explicacao: 'Vale o disco mais cheio de cada servidor.' },
  link_lento: { nome: 'Internet lenta', unidade: 'ms', maximo: 10_000, sugestao: 150, todos: 'Todos os links', explicacao: 'É o tempo que o link leva para responder, em milissegundos.' },
  site_lento: { nome: 'Site lento', unidade: 'ms', maximo: 10_000, sugestao: 5000, todos: 'Todos os sites', explicacao: 'É o tempo que o site leva para abrir, em milissegundos: 5000 são 5 segundos.' },
  site_dominio: {
    nome: 'Domínio perto de vencer', unidade: 'dias', maximo: 365, sugestao: 30, todos: 'Todos os sites',
    explicacao: 'É o endereço do site, renovado todo ano. Se vencer, o site e os e-mails param.',
  },
  site_certificado: {
    nome: 'Certificado perto de vencer', unidade: 'dias', maximo: 365, sugestao: 14, todos: 'Todos os sites',
    explicacao: 'É o cadeado do site. Se vencer, o navegador avisa que o site não é seguro.',
  },
  zabbix_fora: {
    nome: 'Zabbix sem resposta', unidade: null, maximo: 0, sugestao: 0, todos: 'O próprio Zabbix',
    explicacao: 'Sem o Zabbix, só os sites continuam sendo conferidos.',
  },
}
export const ORDEM_MEDIDAS = Object.keys(MEDIDAS) as MedidaAlerta[]

/** O número de um alerta, com a unidade da medida. */
export function valorComUnidade(medida: MedidaAlerta, valor: number): string {
  const { unidade } = MEDIDAS[medida]
  if (unidade === 'dias') return valor === 1 ? '1 dia' : `${valor} dias`
  return `${valor}${unidade === '%' ? '%' : ' ms'}`
}

export const GRAVIDADES_ALERTA: Record<GravidadeAlerta, { texto: string; tom: StatusTone }> = {
  critico: { texto: 'Crítico', tom: 'danger' },
  atencao: { texto: 'Atenção', tom: 'maintenance' },
}

export function fraseLimite({ medida, valor, duracao_min: minutos }: Pick<Limite, 'medida' | 'valor' | 'duracao_min'>): string {
  const { unidade } = MEDIDAS[medida]
  if (unidade === 'dias') return `Faltando ${valor} ${valor === 1 ? 'dia' : 'dias'} ou menos`
  const condicao =
    medida === 'zabbix_fora' ? 'Sem resposta'
    : medida === 'energia' ? `${valor}% da unidade fora do ar`
    : unidade === null ? 'Fora do ar'
    : `${valor}${unidade === '%' ? '%' : ' ms'} ou mais`
  if (minutos === 0) return `${condicao}, avisa na hora`
  return `${condicao} por ${minutos} ${minutos === 1 ? 'minuto' : 'minutos'}`
}

/** O número que vale para um equipamento. O limite dele vence o geral; desligado = `null`. */
export function limiteDe(limites: Limite[] | undefined, medida: MedidaAlerta, alvoId: string): number | null {
  const daMedida = (limites ?? []).filter((l) => l.medida === medida)
  const escolhido = daMedida.find((l) => l.alvo_id === alvoId) ?? daMedida.find((l) => l.alvo_id === null)
  return escolhido?.ativo ? escolhido.valor : null
}

const SERVIDORES = ['Servidores', 'Maquinas virtuais', 'Zabbix servers']
/** Mesma conta do servidor (`services/alertas.py`): quem não prova falta de energia. */
const FORA_DA_CONTA_DE_ENERGIA = ['PCs', 'Links', 'Maquinas virtuais', 'Zabbix servers']
const MINIMO_POR_UNIDADE = 3

/** Para quem um limite pode valer sozinho. */
export function alvosDe(
  medida: MedidaAlerta,
  equipamentos: EquipamentoMonitorado[],
  sites: Site[] = []
): { id: string; nome: string }[] {
  if (medida.startsWith('site')) return sites.map((s) => ({ id: String(s.id), nome: s.nome }))
  if (medida === 'zabbix_fora') return []
  if (medida === 'energia') {
    const totais = new Map<string, number>()
    for (const e of equipamentos)
      if (e.local && !FORA_DA_CONTA_DE_ENERGIA.includes(e.tipo)) totais.set(e.local, (totais.get(e.local) ?? 0) + 1)
    return [...totais].filter(([, n]) => n >= MINIMO_POR_UNIDADE).map(([local]) => ({ id: local, nome: local }))
  }
  const tipos = medida.startsWith('link') ? ['Links'] : SERVIDORES
  return equipamentos.filter((e) => tipos.includes(e.tipo)).map((e) => ({ id: e.id, nome: e.nome }))
}

const PARADA_MS = 5 * 60_000

export function conferenciaParada(conferidoEm: string | null, agora: Date = new Date()): boolean {
  return conferidoEm === null || agora.getTime() - new Date(conferidoEm).getTime() > PARADA_MS
}

/** "42 min", "3 h", "2 dias": o tempo entre começar e voltar ao normal. */
export function duracao(desde: string, ate: string): string {
  const minutos = Math.max(1, Math.round((new Date(ate).getTime() - new Date(desde).getTime()) / 60_000))
  if (minutos < 60) return `${minutos} min`
  const horas = minutos / 60
  if (horas < 48) return `${horas.toLocaleString('pt-BR', { maximumFractionDigits: 1 })} h`
  return `${Math.round(horas / 24)} dias`
}

export function useAlertas(enabled = true) {
  return useQuery({ queryKey: CHAVE_ALERTAS, queryFn: listarAlertas, refetchInterval: INTERVALO_ALERTAS, retry: false, enabled })
}

export function useLimites() {
  return useQuery({ queryKey: CHAVE_LIMITES, queryFn: listarLimites, staleTime: INTERVALO_ALERTAS, retry: false })
}
