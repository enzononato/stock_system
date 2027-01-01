import api, { type Paginated } from './client'

/** Espelho de `app/schemas/chamados.py`. Datas em horário de Brasília. */
export type CategoriaChamado =
  | 'computador'
  | 'impressora'
  | 'rede'
  | 'sistema'
  | 'acesso'
  | 'telefonia'
  | 'camera'
  | 'outro'
export type PrioridadeChamado = 'baixa' | 'normal' | 'alta' | 'urgente'
export type StatusChamado = 'aberto' | 'em_atendimento' | 'aguardando' | 'resolvido' | 'cancelado'
export type SituacaoChamados = 'abertos' | 'atrasados' | 'encerrados' | 'todos'

export interface ChamadoResumo {
  id: number
  titulo: string
  categoria: CategoriaChamado
  prioridade: PrioridadeChamado
  status: StatusChamado
  colaborador_id: number | null
  colaborador_nome: string | null
  item_id: number | null
  item_descricao: string | null
  unidade_id: number | null
  unidade_nome: string | null
  responsavel: string | null
  /** `portal` = aberto pela própria pessoa. */
  origem: 'ti' | 'portal'
  aberto_por: string
  aberto_em: string
  encerrado_em: string | null
  atualizado_em: string
  /** `null` = aberto antes de existir prazo. */
  prazo_em: string | null
  atrasado: boolean
}

export interface Andamento {
  id: number
  texto: string | null
  para_status: StatusChamado | null
  por_usuario: string
  ocorrido_em: string
  /** Nota da TI: quem abriu pelo portal não lê. */
  interno: boolean
  pelo_colaborador: boolean
}

export interface Chamado extends ChamadoResumo {
  descricao: string | null
  encerrado_por: string | null
  solucao: string | null
  andamentos: Andamento[]
}

export interface ResumoChamados {
  abertos: number
  urgentes: number
  sem_responsavel: number
  atrasados: number
  resolvidos_30d: number
  /** Dos resolvidos em 30 dias; `null` = nenhum com prazo. */
  no_prazo_pct: number | null
  /** Da abertura à solução; `null` = nenhum resolvido em 30 dias. */
  tempo_medio_horas: number | null
  por_categoria: { categoria: CategoriaChamado; total: number }[]
  /** Os colaboradores podem abrir chamado em `/ajuda`. */
  portal_ligado: boolean
}

export interface PrazosChamados {
  /** `corrido`: conta também à noite e no fim de semana. */
  prazos: { prioridade: PrioridadeChamado; horas: number; corrido: boolean }[]
  /** `dias`: 1 = segunda a 7 = domingo. */
  expediente: { inicio: string; fim: string; dias: number[] }
  avisar_antes_min: number
}

export interface FiltrosChamados {
  situacao?: SituacaoChamados
  meus?: boolean
  categoria?: CategoriaChamado
  colaborador_id?: number
  item_id?: number
  busca?: string
  limit?: number
  offset?: number
}

export interface NovoChamado {
  titulo: string
  categoria: CategoriaChamado
  prioridade: PrioridadeChamado
  descricao: string | null
  colaborador_id: number | null
  item_id: number | null
}

export interface NovoAndamento {
  texto?: string
  para_status?: StatusChamado
  assumir?: boolean
  interno?: boolean
}

export async function listarChamados(params: FiltrosChamados = {}): Promise<Paginated<ChamadoResumo>> {
  const { data } = await api.get<Paginated<ChamadoResumo>>('/chamados', { params })
  return data
}

export async function getResumoChamados(): Promise<ResumoChamados> {
  const { data } = await api.get<ResumoChamados>('/chamados/resumo')
  return data
}

export async function lerPrazos(): Promise<PrazosChamados> {
  return (await api.get<PrazosChamados>('/chamados/prazos')).data
}

export async function salvarPrazos(dados: PrazosChamados): Promise<PrazosChamados> {
  return (await api.put<PrazosChamados>('/chamados/prazos', dados)).data
}

export async function getChamado(id: number): Promise<Chamado> {
  const { data } = await api.get<Chamado>(`/chamados/${id}`)
  return data
}

export async function abrirChamado(dados: NovoChamado): Promise<Chamado> {
  const { data } = await api.post<Chamado>('/chamados', dados)
  return data
}

export async function editarChamado(id: number, dados: Partial<NovoChamado>): Promise<Chamado> {
  const { data } = await api.put<Chamado>(`/chamados/${id}`, dados)
  return data
}

export async function registrarAndamento(id: number, dados: NovoAndamento): Promise<Chamado> {
  const { data } = await api.post<Chamado>(`/chamados/${id}/andamentos`, dados)
  return data
}
