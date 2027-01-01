import type { EquipamentoMonitorado } from '@/api/zabbix'

/**
 * Estado de navegação que preenche o formulário de cadastro (`navigate(destino, { state })`).
 * - `coletor`: lido na própria máquina. Ao salvar, o técnico sai da conta naquele computador.
 * - `zabbix`: achado na rede pela Conferência. A unidade vem do local do equipamento.
 */
export type EstadoColetor = {
  campos: Record<string, string>
  tipoSugerido: string | null
} & ({ origem: 'coletor'; coletaId: number } | { origem: 'zabbix'; local: string | null })

/** Valida a forma do `location.state` recebido; devolve `null` para qualquer coisa que não preencha o cadastro. */
export function lerEstadoColetor(state: unknown): EstadoColetor | null {
  if (typeof state !== 'object' || state === null) return null
  const s = state as Record<string, unknown>
  if (typeof s.campos !== 'object' || s.campos === null || Array.isArray(s.campos)) return null
  const campos = s.campos as Record<string, unknown>
  if (!Object.values(campos).every((v) => typeof v === 'string')) return null
  if (s.tipoSugerido !== null && typeof s.tipoSugerido !== 'string') return null
  const comum = { campos: campos as Record<string, string>, tipoSugerido: s.tipoSugerido }
  if (s.origem === 'zabbix') {
    return s.local === null || typeof s.local === 'string' ? { origem: 'zabbix', local: s.local, ...comum } : null
  }
  if (s.origem !== 'coletor') return null
  if (typeof s.coletaId !== 'number' || !Number.isFinite(s.coletaId)) return null
  return { origem: 'coletor', coletaId: s.coletaId, ...comum }
}

/** Grupo do Zabbix → tipo do cadastro. "PCs" tem notebook e desktop: quem cadastra escolhe. */
const TIPO_DO_GRUPO: Record<string, string> = { Impressoras: 'Impressora', APs: 'Access Point' }

/** O que o Zabbix sabe de um equipamento que ainda não está no cadastro. */
export function estadoDoZabbix(e: EquipamentoMonitorado): EstadoColetor {
  // O cadastro liga computador pelo Host e o resto pelo IP.
  const campos: Record<string, string> = e.tipo === 'PCs' ? { host: e.nome } : e.ip ? { ip: e.ip } : {}
  return { origem: 'zabbix', local: e.local, campos, tipoSugerido: TIPO_DO_GRUPO[e.tipo] ?? null }
}

const palavras = (texto: string) =>
  texto.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().split(/[^a-z0-9]+/).filter((p) => p.length > 3)

/** `RIBEIRA-DO-POMBAL` → "Revalle Pombal". Só quando uma única unidade combina. */
export function unidadeDoLocal(local: string | null, unidades: string[]): string | null {
  const doLocal = palavras(local ?? '')
  const achadas = unidades.filter((u) => palavras(u).some((p) => doLocal.includes(p)))
  return achadas.length === 1 ? achadas[0] : null
}
