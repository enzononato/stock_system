import { formatDate } from './utils'

/** Maiúsculas respeitando pt-BR; vazio vira ''. */
export function upper(v: string | null | undefined): string {
  return v ? v.toLocaleUpperCase('pt-BR') : ''
}

/** Para comparar o que a pessoa digitou: sem acento e em minúsculas. */
export function semAcento(v: string): string {
  return v.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase()
}

/** `(74) 99999-0000` (celular) ou `(74) 3611-0000` (fixo). Outros formatos voltam como vieram. */
export function formatTelefone(v: string | null | undefined): string {
  if (!v) return ''
  const d = v.replace(/\D/g, '')
  if (d.length === 11) return `(${d.slice(0, 2)}) ${d.slice(2, 7)}-${d.slice(7)}`
  if (d.length === 10) return `(${d.slice(0, 2)}) ${d.slice(2, 6)}-${d.slice(6)}`
  return v
}

const BRL = new Intl.NumberFormat('pt-BR', { style: 'currency', currency: 'BRL' })

/** `R$ 1.234,56`; vazio ou não numérico vira ''. */
export function formatMoeda(v: number | string | null | undefined): string {
  if (v === null || v === undefined || v === '') return ''
  const n = typeof v === 'number' ? v : Number(v)
  return Number.isFinite(n) ? BRL.format(n) : ''
}

export const formatDataBR = formatDate

/** `AAAA-MM-DD` → `dd/mm/aaaa`, sem passar por fuso: `new Date('2020-03-02')` seria dia 1º no Brasil. */
export function formatDia(dia: string | null | undefined): string {
  return dia ? dia.slice(0, 10).split('-').reverse().join('/') : ''
}

/** Da admissão até o desligamento ou hoje: "3 anos e 2 meses". Vazio quando não há admissão. */
export function tempoDeCasa(admissao?: string | null, demissao?: string | null, hoje: Date = new Date()): string {
  if (!admissao) return ''
  const [ano, mes, dia] = admissao.slice(0, 10).split('-').map(Number)
  const [anoFim, mesFim, diaFim] = demissao
    ? demissao.slice(0, 10).split('-').map(Number)
    : [hoje.getFullYear(), hoje.getMonth() + 1, hoje.getDate()]
  const meses = (anoFim - ano) * 12 + (mesFim - mes) - (diaFim < dia ? 1 : 0)
  if (meses < 0) return ''
  if (meses === 0) return 'Menos de um mês'
  const partes = [
    [Math.floor(meses / 12), 'ano', 'anos'],
    [meses % 12, 'mês', 'meses'],
  ] as const
  return partes
    .filter(([n]) => n > 0)
    .map(([n, um, varios]) => `${n} ${n === 1 ? um : varios}`)
    .join(' e ')
}

/** 0,5 → "30 min"; 5 → "5 h"; 60 → "2,5 dias". */
export function formatarDuracao(horas: number | null): string {
  if (horas === null) return '—'
  if (horas < 1) return `${Math.round(horas * 60)} min`
  if (horas < 48) return `${horas.toLocaleString('pt-BR', { maximumFractionDigits: 1 })} h`
  return `${(horas / 24).toLocaleString('pt-BR', { maximumFractionDigits: 1 })} dias`
}
