import type { EquipamentoMonitorado, Graficos, LinkInternet } from '@/api/zabbix'

/** Um link de internet ao longo do tempo, venha do quadro do dia ou dos gráficos por período. */
export interface DadosLink {
  equipamento: EquipamentoMonitorado
  /** Começo de cada ponto, do mais antigo ao mais recente. */
  momentos: string[]
  passoMinutos: number
  /** Tempo de resposta em ms; `null` = sem resposta ou sem leitura. */
  resposta: (number | null)[]
  /** Quanto faltou de resposta, de 0 a 100; `null` = sem leitura. */
  falha: (number | null)[]
  noArPct: number | null
}

/** `Internet - SENHOR-DO-BONFIM - 1.2.3.4` → de onde é o link e o que o distingue dos outros. */
export function nomeDoLink(nome: string): { lugar: string; detalhe: string | null } {
  const partes = /^Internet\s+(?:-\s+)?(.+?)\s+-\s+(.+)$/i.exec(nome)
  return partes ? { lugar: partes[1].replace(/-/g, ' '), detalhe: partes[2] } : { lugar: nome, detalhe: null }
}

export function doDia({ equipamento, disponibilidade_pct, serie }: LinkInternet): DadosLink {
  return {
    equipamento,
    momentos: serie.map((p) => p.inicio),
    passoMinutos: 15,
    resposta: serie.map((p) => p.tempo_ms),
    falha: serie.map((p) => (p.visitas ? (100 * p.falhas) / p.visitas : null)),
    noArPct: disponibilidade_pct,
  }
}

function media(valores: (number | null)[]): number | null {
  const lidos = valores.filter((v): v is number => v !== null)
  return lidos.length ? lidos.reduce((a, b) => a + b, 0) / lidos.length : null
}

/** Só os links com alguma leitura no período. */
export function doPeriodo({ passo_minutos, momentos, equipamentos }: Graficos): DadosLink[] {
  return equipamentos
    .filter(({ medidas }) => medidas.resposta_ms || medidas.sem_resposta_pct)
    .map(({ equipamento, medidas }) => {
      const vazio = momentos.map(() => null)
      const falha = medidas.sem_resposta_pct ?? vazio
      const perdido = media(falha)
      return {
        equipamento, momentos, passoMinutos: passo_minutos, resposta: medidas.resposta_ms ?? vazio, falha,
        noArPct: perdido === null ? null : 100 - perdido,
      }
    })
}

export function resumoLink({ resposta, falha, passoMinutos }: Pick<DadosLink, 'resposta' | 'falha' | 'passoMinutos'>): {
  media: number | null
  pior: number | null
  minutosFora: number
} {
  const valor = media(resposta)
  const lidos = resposta.filter((v): v is number => v !== null)
  return {
    media: valor === null ? null : Math.round(valor * 10) / 10,
    pior: lidos.length ? Math.max(...lidos) : null,
    minutosFora: Math.round(falha.reduce<number>((total, pct) => total + ((pct ?? 0) / 100) * passoMinutos, 0)),
  }
}

/** Primeiro o que está fora do ar, depois o que mais caiu. */
export function ordenarLinks(links: DadosLink[]): DadosLink[] {
  const fora = (l: DadosLink) => Number(l.equipamento.situacao === 'fora')
  return [...links].sort((a, b) => fora(b) - fora(a) || (a.noArPct ?? 101) - (b.noArPct ?? 101))
}

/** Num link que responde em 8 ms, a linha de 150 ms achataria o gráfico: ela só entra quando a resposta chega perto. */
export function limiteAparece(limite: number | null, resposta: (number | null)[]): limite is number {
  return limite !== null && resposta.some((v) => v !== null && v >= limite * 0.6)
}
