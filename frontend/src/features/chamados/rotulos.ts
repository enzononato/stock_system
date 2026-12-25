import type { CategoriaChamado, PrioridadeChamado, StatusChamado } from '@/api/chamados'
import type { StatusTone } from '@/lib/status'

/** Começo de todas as consultas de chamados: invalidar esta chave relê listas, números e detalhes. */
export const CHAVE_CHAMADOS = ['chamados'] as const

export const CATEGORIAS: Record<CategoriaChamado, string> = {
  computador: 'Computador',
  impressora: 'Impressora',
  rede: 'Internet e rede',
  sistema: 'Sistema',
  acesso: 'Acesso e senha',
  telefonia: 'Telefone',
  camera: 'Câmera',
  outro: 'Outro',
}

export const PRIORIDADES: Record<PrioridadeChamado, { rotulo: string; tom: StatusTone }> = {
  urgente: { rotulo: 'Urgente', tom: 'danger' },
  alta: { rotulo: 'Alta', tom: 'maintenance' },
  normal: { rotulo: 'Normal', tom: 'neutral' },
  baixa: { rotulo: 'Baixa', tom: 'neutral' },
}

export const STATUS: Record<StatusChamado, { rotulo: string; tom: StatusTone }> = {
  aberto: { rotulo: 'Aberto', tom: 'pending' },
  em_atendimento: { rotulo: 'Em atendimento', tom: 'loaned' },
  aguardando: { rotulo: 'Aguardando', tom: 'return' },
  resolvido: { rotulo: 'Resolvido', tom: 'available' },
  cancelado: { rotulo: 'Cancelado', tom: 'retired' },
}

export const estaAberto = (status: StatusChamado) => status !== 'resolvido' && status !== 'cancelado'

/** 0,5 → "30 min"; 5 → "5 h"; 60 → "2,5 dias". */
export function formatarDuracao(horas: number | null): string {
  if (horas === null) return '—'
  if (horas < 1) return `${Math.round(horas * 60)} min`
  if (horas < 48) return `${horas.toLocaleString('pt-BR', { maximumFractionDigits: 1 })} h`
  return `${(horas / 24).toLocaleString('pt-BR', { maximumFractionDigits: 1 })} dias`
}
