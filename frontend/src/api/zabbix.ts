import type { StatusTone } from '@/lib/status'
import api from './client'
import type { Historico, PontoDetalhado, QuedaDe } from './sites'

/** Espelho de `app/schemas/zabbix.py`. */
export type SituacaoEquipamento = 'no_ar' | 'fora' | 'manutencao' | 'sem_dados'

export interface NivelFalha {
  id: number
  nome: string
  descricao: string | null
  tom: StatusTone
  /** Menor gravidade do Zabbix (0 a 5) que o nível cobre. */
  severidade_min: number
}

export type DadosNivel = Omit<NivelFalha, 'id'>

export interface EquipamentoRef {
  id: string
  nome: string
  tipo: string
  local: string | null
}

export interface EquipamentoMonitorado extends EquipamentoRef {
  ip: string | null
  situacao: SituacaoEquipamento
  latencia_ms: number | null
  problemas: number
}

export interface Problema {
  id: string
  nome: string
  severidade: number
  nivel: NivelFalha | null
  seguranca: boolean
  /** Antivírus que explica o Defender desligado (não é falha). */
  outro_antivirus: string | null
  reconhecido: boolean
  desde: string
  equipamento: EquipamentoRef
}

export interface ResumoZabbix {
  lido_em: string
  /** Do mais grave ao mais leve. */
  problemas: Problema[]
  equipamentos: EquipamentoMonitorado[]
}

export type Pendencia =
  | 'sem_antivirus'
  | 'sem_atualizacao'
  | 'windows_sem_suporte'
  | 'windows_nao_ativado'
  | 'sem_bitlocker'
  | 'disco_cheio'

/** `null` = o Zabbix não tem leitura recente do campo. */
export interface LeituraMaquina {
  sistema: string | null
  memoria_gb: number | null
  disco_total_gb: number | null
  disco_usado_pct: number | null
  antivirus: string | null
  dias_sem_atualizacao: number | null
  bitlocker: boolean | null
  ativado: boolean | null
  ligado_desde: string | null
  lido_em: string | null
  pendencias: Pendencia[]
}

export interface Maquina extends LeituraMaquina {
  equipamento: EquipamentoMonitorado
  /** Cadastro do Patrimônio com o mesmo Host. */
  item: { id: number; colaborador: string | null; revenda: string | null } | null
}

/** O que o Zabbix sabe de um equipamento do Patrimônio; `vinculo` nulo = não localizado. */
export interface FichaZabbix {
  vinculo: 'host' | 'ip' | null
  equipamento: EquipamentoMonitorado | null
  problemas: Problema[]
  maquina: LeituraMaquina | null
}

export interface ItemConferido {
  id: number
  tipo: string
  brand: string | null
  model: string | null
  host: string | null
  ip: string | null
  revenda: string | null
  status: string
  colaborador: string | null
}

export interface ItemForaDoZabbix extends ItemConferido {
  /** `ambiguo`: o Zabbix tem mais de um equipamento com esse nome ou IP. */
  motivo: 'sem_identificacao' | 'nao_encontrado' | 'ambiguo'
}

export interface CadastroRepetido {
  equipamento: EquipamentoMonitorado
  itens: ItemConferido[]
}

export interface Conferencia {
  /** Equipamentos com exatamente um cadastro. */
  conferidos: number
  sem_cadastro: EquipamentoMonitorado[]
  fora_do_zabbix: ItemForaDoZabbix[]
  repetidos: CadastroRepetido[]
}

export async function getConferencia(): Promise<Conferencia> {
  const { data } = await api.get<Conferencia>('/zabbix/conferencia')
  return data
}

export async function listarMaquinas(): Promise<Maquina[]> {
  const { data } = await api.get<{ maquinas: Maquina[] }>('/zabbix/maquinas')
  return data.maquinas
}

export async function getFichaZabbix(itemId: number): Promise<FichaZabbix> {
  const { data } = await api.get<FichaZabbix>(`/zabbix/itens/${itemId}`)
  return data
}

export async function getResumoZabbix(): Promise<ResumoZabbix> {
  const { data } = await api.get<ResumoZabbix>('/zabbix/resumo')
  return data
}

/** O que o Zabbix não sabe do link; `null` = sem informação. */
export interface DadosOperadora {
  operadora: string | null
  contato: string | null
  /** Tela do roteador. */
  endereco: string | null
}

/** Últimas 24 horas de um link de internet. */
export interface LinkInternet extends DadosOperadora {
  equipamento: EquipamentoMonitorado
  /** `null` = o Zabbix não testa o ping deste link. */
  disponibilidade_pct: number | null
  /** Quando caiu ou voltou pela última vez; `null` = o Zabbix nunca viu mudar. */
  desde: string | null
  serie: PontoDetalhado[]
}

export type PeriodoLink = '1h' | '6h' | '24h' | '3d' | '7d'

export interface HistoricoLink extends Historico {
  equipamento: EquipamentoMonitorado
  /** Testes que ficaram sem resposta. */
  perda_pct: number | null
}

/** Uso agora de um servidor; `null` = sem leitura recente. */
export interface Servidor {
  equipamento: EquipamentoMonitorado
  cpu_pct: number | null
  memoria_pct: number | null
  /** Do mais cheio ao mais vazio. */
  discos: { nome: string; usado_pct: number }[]
}

export type Periodo = '1h' | '6h' | '24h' | '7d' | '30d'
export type Medida = 'cpu_pct' | 'memoria_pct' | 'entrada_mbps' | 'saida_mbps' | 'resposta_ms' | 'pico_ms' | 'sem_resposta_pct'

export interface MedidasEquipamento {
  equipamento: EquipamentoMonitorado
  /** Um valor por momento; `null` = sem leitura. Medida ausente = o Zabbix não tem. */
  medidas: Partial<Record<Medida, (number | null)[]>>
}

export interface Graficos {
  passo_minutos: number
  /** Começo de cada ponto, do mais antigo ao mais recente. */
  momentos: string[]
  equipamentos: MedidasEquipamento[]
}

/** Quem parou de responder na rede, sem os computadores (desligar é rotina). */
export interface Quedas {
  por_dia: { dia: string; quedas: number }[]
  equipamentos: { equipamento: EquipamentoMonitorado; quedas: number; minutos_fora: number }[]
}

export async function getGraficos(grupo: 'servidores' | 'links', periodo: Periodo): Promise<Graficos> {
  const { data } = await api.get<Graficos>('/zabbix/graficos', { params: { grupo, periodo } })
  return data
}

export async function getGraficosDoItem(itemId: number, periodo: Periodo): Promise<Graficos> {
  const { data } = await api.get<Graficos>(`/zabbix/itens/${itemId}/graficos`, { params: { periodo } })
  return data
}

export async function getQuedas(dias: number): Promise<Quedas> {
  const { data } = await api.get<Quedas>('/zabbix/quedas', { params: { dias } })
  return data
}

export async function listarLinks(): Promise<LinkInternet[]> {
  const { data } = await api.get<LinkInternet[]>('/zabbix/links')
  return data
}

export async function getHistoricoLink(id: string, periodo: PeriodoLink): Promise<HistoricoLink> {
  const { data } = await api.get<HistoricoLink>(`/zabbix/links/${id}/historico`, { params: { periodo } })
  return data
}

export async function listarQuedasLinks(dias: number): Promise<QuedaDe[]> {
  const { data } = await api.get<QuedaDe[]>('/zabbix/links/quedas', { params: { dias } })
  return data
}

export async function salvarOperadora(id: string, dados: DadosOperadora): Promise<void> {
  await api.put(`/zabbix/links/${id}`, dados)
}

/** Link que a TI não quer ver aqui. Continua no Zabbix. */
export interface LinkForaDaLista {
  id: string
  nome: string
}

export async function listarLinksForaDaLista(): Promise<LinkForaDaLista[]> {
  const { data } = await api.get<LinkForaDaLista[]>('/zabbix/links/fora-da-lista')
  return data
}

export async function tirarLinkDaLista(id: string): Promise<void> {
  await api.put(`/zabbix/links/${id}/fora-da-lista`)
}

export async function devolverLinkALista(id: string): Promise<void> {
  await api.delete(`/zabbix/links/${id}/fora-da-lista`)
}

export async function listarServidores(): Promise<Servidor[]> {
  const { data } = await api.get<Servidor[]>('/zabbix/servidores')
  return data
}

export async function listarNiveis(): Promise<NivelFalha[]> {
  const { data } = await api.get<NivelFalha[]>('/zabbix/niveis')
  return data
}

export async function salvarNivel(id: number | null, dados: DadosNivel): Promise<NivelFalha> {
  const { data } =
    id === null
      ? await api.post<NivelFalha>('/zabbix/niveis', dados)
      : await api.put<NivelFalha>(`/zabbix/niveis/${id}`, dados)
  return data
}

export async function apagarNivel(id: number): Promise<void> {
  await api.delete(`/zabbix/niveis/${id}`)
}
