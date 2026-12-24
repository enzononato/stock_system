import type { StatusTone } from '@/lib/status'
import api from './client'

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

export async function getResumoZabbix(): Promise<ResumoZabbix> {
  const { data } = await api.get<ResumoZabbix>('/zabbix/resumo')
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
