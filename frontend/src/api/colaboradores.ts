import api, { type Paginated } from './client'

export type SituacaoColaborador = 'ativo' | 'afastado' | 'desligado'

/**
 * Colaborador vindo da base de RH (`origem='rh'`, sincronizado) ou cadastrado à
 * mão (`origem='manual'`). Para `origem='rh'`, só e-mail, telefone e superior
 * são editáveis no sistema; `email_manual`/`telefone_manual` indicam que o
 * valor foi digitado aqui e não será sobrescrito pela sincronização.
 */
export interface Colaborador {
  id: number
  /** Para o Jovem Aprendiz a listagem devolve o CPF mascarado (`***.456.789-**`) e sem e-mail/telefone. */
  cpf: string
  nome: string
  matricula?: string | null
  cargo?: string | null
  setor?: string | null
  unidade_rh?: string | null
  unidade_id?: number | null
  unidade_nome?: string | null
  situacao: SituacaoColaborador
  email?: string | null
  telefone?: string | null
  email_manual: boolean
  telefone_manual: boolean
  superior_id?: number | null
  superior_nome?: string | null
  origem: 'rh' | 'manual'
  /** Datas do RH, `AAAA-MM-DD`, sem hora. */
  admissao?: string | null
  demissao?: string | null
  sincronizado_em?: string | null
}

export type OrigemHistorico = 'rh' | 'equipamento' | 'termo' | 'acesso' | 'evento' | 'linha' | 'chamado'

export interface EventoColaborador {
  ocorrido_em: string
  origem: OrigemHistorico
  tipo: string
  titulo: string
  descricao: string | null
  usuario: string | null
  /** Id da tela que a origem abre: equipamento, evento de acesso ou chamado. */
  referencia_id: number | null
}

export interface HistoricoColaborador {
  colaborador_id: number
  /** O que está com a pessoa agora. */
  resumo: { equipamentos: number; acessos: number; linhas: number; chamados: number }
  /** Do mais recente ao mais antigo. */
  eventos: EventoColaborador[]
  fontes_com_erro: string[]
}

export interface ListColaboradoresParams {
  busca?: string
  situacao?: string
  unidade_id?: number
  limit?: number
  offset?: number
}

/** Payload de criação (cadastro manual) e edição (`PUT`). */
export interface ColaboradorInput {
  cpf?: string
  nome?: string
  matricula?: string | null
  cargo?: string | null
  setor?: string | null
  unidade_id?: number | null
  situacao?: SituacaoColaborador
  email?: string | null
  telefone?: string | null
  superior_id?: number | null
}

export interface ResumoSincronizacao {
  total_base: number
  criados: number
  atualizados: number
  desligados: number
  /** Eventos de desligamento abertos automaticamente nesta execução (só na fonte API). */
  eventos_abertos?: number
}

export interface SyncStatus {
  ultima: {
    iniciado_em: string
    concluido_em: string | null
    status: 'ok' | 'erro' | 'em_andamento'
    total_base: number | null
    criados: number | null
    atualizados: number | null
    desligados: number | null
    erro: string | null
  } | null
  configurado: boolean
}

/** `GET /api/colaboradores` — filtros e paginação aplicados no servidor. */
export async function listColaboradores(
  params: ListColaboradoresParams = {}
): Promise<Paginated<Colaborador>> {
  const res = await api.get('/colaboradores', { params })
  return res.data as Paginated<Colaborador>
}

export async function getColaborador(id: number): Promise<Colaborador> {
  const res = await api.get(`/colaboradores/${id}`)
  return res.data as Colaborador
}

/** `GET /api/colaboradores/{id}/historico` — RH, equipamentos, termos, acessos, linhas e chamados. */
export async function getHistoricoColaborador(id: number): Promise<HistoricoColaborador> {
  const res = await api.get(`/colaboradores/${id}/historico`)
  return res.data as HistoricoColaborador
}

export async function getColaboradorPorCpf(cpf: string): Promise<Colaborador> {
  const res = await api.get(`/colaboradores/cpf/${cpf.replace(/\D/g, '')}`)
  return res.data as Colaborador
}

/** `POST /api/colaboradores` — cadastro manual; 409 se o CPF já existe. */
export async function createColaborador(data: ColaboradorInput): Promise<Colaborador> {
  const res = await api.post('/colaboradores', data)
  return res.data as Colaborador
}

/** `PUT /api/colaboradores/{id}` — campos da base de RH só valem para `origem='manual'`. */
export async function updateColaborador(id: number, data: ColaboradorInput): Promise<Colaborador> {
  const res = await api.put(`/colaboradores/${id}`, data)
  return res.data as Colaborador
}

/** `POST /api/colaboradores/sincronizar` — Gestor; 503 se a base de RH estiver indisponível. */
export async function sincronizarColaboradores(): Promise<ResumoSincronizacao> {
  const res = await api.post('/colaboradores/sincronizar')
  return res.data as ResumoSincronizacao
}

export async function getSyncStatus(): Promise<SyncStatus> {
  const res = await api.get('/colaboradores/sincronizacao')
  return res.data as SyncStatus
}

export async function listCargos(): Promise<string[]> {
  const res = await api.get('/colaboradores/cargos')
  return res.data as string[]
}
