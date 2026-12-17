import api from './client'

export type TipoDispositivo = 'camera' | 'gravador' | 'catraca'
export type StatusVerificacao = 'nao_verificado' | 'operacional' | 'indisponivel'
export interface Dispositivo {
  id: number
  tipo: TipoDispositivo
  nome: string
  unidade_id: number
  unidade_nome: string
  patrimonio: string | null
  ip: string | null
  local_instalacao: string | null
  gravador_id: number | null
  ativo: boolean
  status: StatusVerificacao
  verificado_em: string | null
}
export interface DispositivoInput {
  tipo: TipoDispositivo
  nome: string
  unidade_id: number
  patrimonio?: string | null
  ip?: string | null
  local_instalacao?: string | null
  gravador_id?: number | null
  ativo?: boolean
}
export interface Verificacao {
  id: number
  status: Exclude<StatusVerificacao, 'nao_verificado'>
  observacao: string
  verificado_em: string
  verificado_por: string
}
export async function listInfraestrutura(params: {
  tipo: TipoDispositivo; unidade_id?: number; limit: number; offset: number
}): Promise<{ items: Dispositivo[]; total: number }> {
  return (await api.get('/infraestrutura', { params })).data
}
export async function createDispositivo(data: DispositivoInput): Promise<{ id: number }> {
  return (await api.post('/infraestrutura', data)).data
}
export async function updateDispositivo(id: number, data: DispositivoInput): Promise<{ id: number }> {
  return (await api.put(`/infraestrutura/${id}`, data)).data
}
export async function verificarDispositivo(id: number, data: Pick<Verificacao, 'status' | 'observacao'>) {
  return (await api.post(`/infraestrutura/${id}/verificacoes`, data)).data as { id: number; status: Verificacao['status'] }
}
export async function listVerificacoes(id: number): Promise<Verificacao[]> {
  return (await api.get(`/infraestrutura/${id}/verificacoes`)).data
}