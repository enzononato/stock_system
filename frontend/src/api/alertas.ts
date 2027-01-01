import api from './client'

/** Espelho de `app/schemas/alertas.py`. */
export type MedidaAlerta =
  | 'processador'
  | 'memoria'
  | 'disco'
  | 'servidor_fora'
  | 'link_fora'
  | 'link_lento'
  | 'energia'
  | 'zabbix_fora'
  | 'site_fora'
  | 'site_lento'
  | 'site_certificado'
  | 'site_dominio'
export type GravidadeAlerta = 'atencao' | 'critico'

export interface DadosLimite {
  medida: MedidaAlerta
  /** `null` = vale para todos; o limite de um alvo só vale no lugar do geral. */
  alvo_id: string | null
  alvo_nome: string | null
  /** Porcentagem ou, na internet e no site lentos, milissegundos; `null` nas medidas sem número. */
  valor: number | null
  duracao_min: number
  gravidade: GravidadeAlerta
  ativo: boolean
  avisar_email: boolean
  abrir_chamado: boolean
}

export interface Limite extends DadosLimite {
  id: number
}

/** Datas em horário de Brasília. */
export interface AlertaRede {
  id: number
  medida: MedidaAlerta
  alvo_id: string
  alvo_nome: string
  local: string | null
  gravidade: GravidadeAlerta
  valor: number | null
  pior_valor: number | null
  limite: number | null
  detalhe: string | null
  /** O que aconteceu, numa frase. */
  texto: string
  desde: string
  encerrado_em: string | null
  chamado_id: number | null
}

export interface AlertasAbertos {
  alertas: AlertaRede[]
  /** Última conferência dos limites (UTC); `null` = nunca rodou neste servidor. */
  conferido_em: string | null
}

export async function listarAlertas(): Promise<AlertasAbertos> {
  const { data } = await api.get<AlertasAbertos>('/alertas')
  return data
}

export async function listarHistoricoAlertas(limit: number, offset: number): Promise<{ items: AlertaRede[]; total: number }> {
  const { data } = await api.get<{ items: AlertaRede[]; total: number }>('/alertas/historico', { params: { limit, offset } })
  return data
}

export async function listarLimites(): Promise<Limite[]> {
  const { data } = await api.get<Limite[]>('/alertas/limites')
  return data
}

export async function salvarLimite(id: number | null, dados: DadosLimite): Promise<Limite> {
  const { data } =
    id === null ? await api.post<Limite>('/alertas/limites', dados) : await api.put<Limite>(`/alertas/limites/${id}`, dados)
  return data
}

export async function apagarLimite(id: number): Promise<void> {
  await api.delete(`/alertas/limites/${id}`)
}

export async function listarDestinatarios(): Promise<string[]> {
  const { data } = await api.get<{ emails: string[] }>('/alertas/destinatarios')
  return data.emails
}

export async function salvarDestinatarios(emails: string[]): Promise<string[]> {
  const { data } = await api.put<{ emails: string[] }>('/alertas/destinatarios', { emails })
  return data.emails
}

export async function testarDestinatarios(): Promise<void> {
  await api.post('/alertas/destinatarios/teste')
}
