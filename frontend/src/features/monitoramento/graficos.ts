import type { PeriodoSite } from '@/api/sites'
import type { Graficos, Medida, Periodo, PeriodoLink } from '@/api/zabbix'

export const PERIODOS: { valor: Periodo; rotulo: string }[] = [
  { valor: '1h', rotulo: '1 hora' },
  { valor: '6h', rotulo: '6 horas' },
  { valor: '24h', rotulo: '24 horas' },
  { valor: '7d', rotulo: '7 dias' },
  { valor: '30d', rotulo: '30 dias' },
]
export const PERIODOS_LINK: { valor: PeriodoLink; rotulo: string }[] = [
  { valor: '1h', rotulo: '1 hora' },
  { valor: '6h', rotulo: '6 horas' },
  { valor: '24h', rotulo: '24 horas' },
  { valor: '3d', rotulo: '3 dias' },
  { valor: '7d', rotulo: '7 dias' },
]
export const PERIODOS_SITE: { valor: PeriodoSite; rotulo: string }[] = [...PERIODOS_LINK, { valor: '30d', rotulo: '30 dias' }]

export interface Serie {
  medida: Medida
  nome: string
  /** Token de cor: a mesma medida tem a mesma cor em todos os gráficos. */
  cor: string
}

export const USO: Serie[] = [
  { medida: 'cpu_pct', nome: 'Processador', cor: '--serie-1' },
  { medida: 'memoria_pct', nome: 'Memória', cor: '--serie-2' },
]
export const TRAFEGO: Serie[] = [
  { medida: 'entrada_mbps', nome: 'Recebido', cor: '--serie-1' },
  { medida: 'saida_mbps', nome: 'Enviado', cor: '--serie-2' },
]
export const RESPOSTA: Serie[] = [{ medida: 'resposta_ms', nome: 'Latência', cor: '--serie-1' }]
export const LATENCIA: Serie[] = [
  { medida: 'resposta_ms', nome: 'Média', cor: '--serie-1' },
  { medida: 'pico_ms', nome: 'Pico', cor: '--serie-2' },
]

const UNIDADE: Record<Medida, string> = {
  cpu_pct: '%',
  memoria_pct: '%',
  entrada_mbps: ' Mb/s',
  saida_mbps: ' Mb/s',
  resposta_ms: ' ms',
  pico_ms: ' ms',
  sem_resposta_pct: '%',
}

export function formatarMedida(medida: Medida, valor: number | null): string {
  return valor === null ? '—' : `${valor.toLocaleString('pt-BR', { maximumFractionDigits: 1 })}${UNIDADE[medida]}`
}

/** Última leitura da série: o valor de agora, ou o mais recente que houver. */
export function ultimoValor(serie: (number | null)[] | undefined): number | null {
  for (let i = (serie?.length ?? 0) - 1; i >= 0; i--) if (serie![i] !== null) return serie![i]
  return null
}

/**
 * Tira do começo o tempo em que nenhum equipamento tinha leitura (o Zabbix começou depois).
 * `desde` diz quando os dados começam, para a tela avisar que o período não está completo.
 */
export function semVazioInicial(dados: Graficos): { dados: Graficos; desde: string | null } {
  const series = dados.equipamentos.flatMap((e) => Object.values(e.medidas))
  const inicio = dados.momentos.findIndex((_, i) => series.some((s) => s[i] !== null))
  // Um ou dois pontos vazios no começo são atraso de leitura, não falta de histórico.
  if (inicio <= 2) return { dados, desde: null }
  return {
    desde: dados.momentos[inicio],
    dados: {
      ...dados,
      momentos: dados.momentos.slice(inicio),
      equipamentos: dados.equipamentos.map((e) => ({
        ...e,
        medidas: Object.fromEntries(Object.entries(e.medidas).map(([m, s]) => [m, s.slice(inicio)])),
      })),
    },
  }
}

/** Trechos seguidos com falta de resposta e o quanto faltou (0 a 100), para pintar o fundo do gráfico. */
export function trechosSemResposta(serie: (number | null)[] | undefined): { de: number; ate: number; pct: number }[] {
  const trechos: { de: number; ate: number; pct: number }[] = []
  serie?.forEach((pct, i) => {
    if (!pct) return
    const ultimo = trechos[trechos.length - 1]
    // Perda pequena e queda total não se misturam: cada uma tem a sua força de cor.
    if (ultimo && ultimo.ate === i - 1 && ultimo.pct >= 50 === pct >= 50) {
      const pontos = i - ultimo.de
      ultimo.pct = (ultimo.pct * pontos + pct) / (pontos + 1)
      ultimo.ate = i
    } else trechos.push({ de: i, ate: i, pct })
  })
  return trechos
}

const MAXIMO_DE_DIAS = 8

/** Onde escrever a data nos períodos longos: uma vez por dia, no primeiro ponto dele. */
export function inicioDosDias(momentos: string[]): number[] {
  const dias = momentos.flatMap((m, i) => (i > 0 && m.slice(0, 10) !== momentos[i - 1].slice(0, 10) ? [i] : []))
  const salto = Math.ceil(dias.length / MAXIMO_DE_DIAS)
  return dias.filter((_, n) => n % salto === 0)
}

export function rotuloMomento(iso: string, passoMinutos: number, completo = false): string {
  const quando = new Date(iso)
  const hora = quando.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })
  const dia = quando.toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit' })
  if (completo) return `${dia} às ${hora}`
  return passoMinutos >= 60 ? dia : hora
}
