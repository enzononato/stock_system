import { useEffect, useState, type ReactNode } from 'react'
import { Link } from 'react-router-dom'
import { ArrowLeft, CircleCheck, Maximize } from 'lucide-react'
import type { SituacaoSite } from '@/api/sites'
import { nomeDoLink, ordenarLinks, situacaoDoLink } from '@/features/monitoramento/links'
import { COMPUTADORES } from '@/features/monitoramento/monitoramento'
import { useAtencao } from '@/features/painel/useAtencao'
import { SITUACOES_SITE, ordenarSites, rotuloSite } from '@/features/sites/sites'
import type { StatusTone } from '@/lib/status'

/** Na TV ninguém rola a tela: o que não cabe vira "e mais N". */
const MAXIMO_ITENS = 7
const MAXIMO_LINHAS = 9
/** Recarrega sozinha para pegar versões novas do sistema. */
const RECARREGAR_MS = 6 * 60 * 60_000
/** Sem leitura nova por mais que isto, o que está na tela pode ser mentira. */
const LEITURA_VELHA_MS = 3 * 60_000

const SEM_LEITURA = { texto: 'Sem leitura', tom: 'neutral' } as const

const cor = (tom: StatusTone) => `var(--status-${tom})`
const botao =
  'inline-flex h-10 items-center gap-2 rounded px-3 text-sm text-muted-foreground hover:bg-surface-alt hover:text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring'

/** A situação de agora para deixar numa TV na sala da TI: letras grandes e só o que parou. */
export default function TvPage() {
  const agora = useRelogio()
  useTelaAcesa()
  const { itens, zabbix, links, sites, chamados } = useAtencao({ soOQueParou: true })

  const lido = Math.min(...[zabbix, sites].filter((c) => c.data).map((c) => c.dataUpdatedAt))
  const lendo = zabbix.isLoading || sites.isLoading
  const velha = agora.getTime() - lido > LEITURA_VELHA_MS
  const falhou = [zabbix.isError && !zabbix.data && 'rede', sites.isError && !sites.data && 'sites'].filter(Boolean).join(' e ')
  const duvida = falhou !== '' || velha
  const grave = itens.some((i) => i.tom === 'danger')
  const rede = (zabbix.data?.equipamentos ?? []).filter((e) => e.tipo !== COMPUTADORES && e.situacao !== 'sem_dados')

  return (
    <div className="dark flex min-h-dvh flex-col gap-[1.4em] bg-background p-[1.6em] text-foreground lg:h-dvh lg:overflow-hidden" style={{ fontSize: 'clamp(15px, 1.05vw, 40px)' }}>
      <header className="flex flex-wrap items-start justify-between gap-x-[2em] gap-y-2">
        <h1 className="text-[2.6em] font-semibold leading-none tracking-tight" style={{ color: itens.length ? cor(grave ? 'danger' : 'maintenance') : undefined }}>
          {titulo(itens.length, lendo, duvida)}
        </h1>
        <div className="flex items-center gap-[1.2em]">
          <nav aria-label="Tela" className="flex gap-1">
            <Link to="/" className={botao}>
              <ArrowLeft className="size-4" aria-hidden="true" />
              Painel
            </Link>
            <TelaCheia />
          </nav>
          <p className="text-right leading-tight">
            <time className="num block text-[2.2em] font-semibold leading-none tracking-tight">
              {agora.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })}
            </time>
            <span className="text-muted-foreground">{agora.toLocaleDateString('pt-BR', { weekday: 'long', day: 'numeric', month: 'long' })}</span>
          </p>
        </div>
      </header>

      {duvida && (
        <p role="alert" className="rounded px-[1em] py-[0.6em] text-[1.1em] font-semibold" style={{ color: cor('maintenance'), backgroundColor: 'var(--status-maintenance-bg)' }}>
          {falhou ? `Sem leitura: ${falhou}. O que aparece abaixo está incompleto.` : 'A leitura parou. O que aparece abaixo pode estar velho.'}
        </p>
      )}

      <main className="grid min-h-0 flex-1 gap-[1.4em] lg:grid-cols-[minmax(0,1.5fr)_minmax(0,1fr)_minmax(0,1fr)]">
        <section aria-label="Precisa de atenção" className="min-h-0 overflow-hidden rounded-md border border-border bg-surface p-[1.3em]">
          {itens.length > 0 ? (
            <ul className="space-y-[1em]">
              {itens.slice(0, MAXIMO_ITENS).map((item) => (
                <li key={item.chave} className="flex gap-[0.8em]">
                  <Bola tom={item.tom} className="mt-[0.55em]" />
                  <div className="min-w-0">
                    <p className="break-words text-[1.45em] font-semibold leading-snug">{item.texto}</p>
                    {item.detalhe && <p className="text-[1.05em] text-muted-foreground">{item.detalhe}</p>}
                  </div>
                </li>
              ))}
              {itens.length > MAXIMO_ITENS && <li className="text-[1.1em] text-muted-foreground">E mais {itens.length - MAXIMO_ITENS}.</li>}
            </ul>
          ) : (
            !lendo && !duvida && (
              <div className="grid h-full min-h-[10em] place-content-center justify-items-center gap-[0.8em] text-center">
                <CircleCheck className="size-[5em]" style={{ color: cor('available') }} aria-hidden="true" />
                {rede.length > 0 && (
                  <p className="text-[1.2em] text-muted-foreground">
                    {rede.filter((e) => e.situacao === 'no_ar').length} de {rede.length} equipamentos de rede no ar
                  </p>
                )}
              </div>
            )
          )}
        </section>

        <Lista
          titulo="Links de internet"
          linhas={ordenarLinks(links.data ?? [], (l) => l.disponibilidade_pct).map((l) => {
            const { lugar, detalhe } = nomeDoLink(l.equipamento.nome)
            const situacao = situacaoDoLink(l)
            return { id: l.equipamento.id, nome: lugar, detalhe, situacao, rotulo: situacao === 'sem_dados' ? SEM_LEITURA : SITUACOES_SITE[situacao], ms: l.equipamento.latencia_ms }
          })}
          vazio={zabbix.isLoading || links.isLoading ? 'Carregando...' : 'Sem leitura dos links.'}
        />

        <div className="flex min-h-0 flex-col gap-[1.4em]">
          <Lista
            titulo="Sites"
            linhas={ordenarSites(sites.data ?? []).filter((s) => s.ativo).map((s) => ({
              id: String(s.id), nome: s.nome, detalhe: null, situacao: s.situacao, rotulo: rotuloSite(s), ms: s.tempo_ms,
            }))}
            vazio={sites.isLoading ? 'Carregando...' : sites.isError ? 'Sem leitura dos sites.' : 'Nenhum site acompanhado.'}
          />
          {chamados.data && (
            <section aria-label="Chamados" className="grid shrink-0 grid-cols-3 gap-[1em] rounded-md border border-border bg-surface p-[1.3em]">
              <Numero rotulo="Chamados abertos" valor={chamados.data.abertos} />
              <Numero rotulo="Atrasados" valor={chamados.data.atrasados} tom={chamados.data.atrasados > 0 ? 'danger' : undefined} />
              <Numero rotulo="Sem responsável" valor={chamados.data.sem_responsavel} tom={chamados.data.sem_responsavel > 0 ? 'maintenance' : undefined} />
            </section>
          )}
        </div>
      </main>
    </div>
  )
}

/** "Tudo no ar" só com leitura completa e recente: não saber não é estar bem. */
function titulo(total: number, lendo: boolean, duvida: boolean): string {
  if (total === 0 && lendo) return 'Lendo a situação...'
  if (total === 0) return duvida ? 'Leitura incompleta' : 'Tudo no ar'
  return total === 1 ? '1 coisa precisa de atenção' : `${total} coisas precisam de atenção`
}

function Bola({ tom, className = '' }: { tom: StatusTone; className?: string }) {
  return <span aria-hidden="true" className={`size-[0.75em] shrink-0 rounded-full ${className}`} style={{ backgroundColor: cor(tom) }} />
}

interface Linha {
  id: string
  nome: string
  detalhe: string | null
  situacao: SituacaoSite
  rotulo: { texto: string; tom: StatusTone }
  ms: number | null
}

/** Uma linha por link ou site. No ar mostra o tempo de resposta; fora disso, a situação por escrito. */
function Lista({ titulo: nome, linhas, vazio }: { titulo: string; linhas: Linha[]; vazio: string }) {
  return (
    <section aria-label={nome} className="min-h-0 flex-1 overflow-hidden rounded-md border border-border bg-surface p-[1.3em]">
      <h2 className="mb-[0.7em] text-[1.1em] font-semibold text-muted-foreground">{nome}</h2>
      {linhas.length === 0 ? (
        <p className="text-muted-foreground">{vazio}</p>
      ) : (
        <ul className="space-y-[0.65em]">
          {linhas.slice(0, MAXIMO_LINHAS).map((l) => (
            <li key={l.id} className="flex items-center gap-[0.7em] text-[1.15em]">
              <Bola tom={l.rotulo.tom} />
              <span className="min-w-0 flex-1 truncate">
                <span className="font-medium">{l.nome}</span>
                {l.detalhe && <span className="num text-[0.8em] text-muted-foreground"> {l.detalhe}</span>}
              </span>
              <span className="num shrink-0" style={{ color: l.situacao === 'no_ar' ? undefined : cor(l.rotulo.tom) }}>
                {l.situacao === 'no_ar' && l.ms !== null ? `${Math.round(l.ms)} ms` : l.rotulo.texto}
              </span>
            </li>
          ))}
          {linhas.length > MAXIMO_LINHAS && <li className="text-muted-foreground">E mais {linhas.length - MAXIMO_LINHAS}.</li>}
        </ul>
      )}
    </section>
  )
}

function Numero({ rotulo, valor, tom }: { rotulo: string; valor: number; tom?: StatusTone }): ReactNode {
  return (
    <p className="flex flex-col justify-between gap-[0.3em]">
      <span className="text-[0.95em] leading-tight text-muted-foreground">{rotulo}</span>
      <span className="num text-[2.2em] font-semibold leading-none" style={{ color: tom && cor(tom) }}>{valor}</span>
    </p>
  )
}

function TelaCheia() {
  const [cheia, setCheia] = useState(() => document.fullscreenElement !== null && document.fullscreenElement !== undefined)
  useEffect(() => {
    const mudou = () => setCheia(!!document.fullscreenElement)
    document.addEventListener('fullscreenchange', mudou)
    return () => document.removeEventListener('fullscreenchange', mudou)
  }, [])
  if (cheia || !document.documentElement.requestFullscreen) return null
  return (
    <button type="button" className={botao} onClick={() => void document.documentElement.requestFullscreen().catch(() => {})}>
      <Maximize className="size-4" aria-hidden="true" />
      Tela cheia
    </button>
  )
}

function useRelogio(): Date {
  const [agora, setAgora] = useState(() => new Date())
  useEffect(() => {
    const relogio = setInterval(() => setAgora(new Date()), 1000)
    const recarga = setTimeout(() => window.location.reload(), RECARREGAR_MS)
    return () => {
      clearInterval(relogio)
      clearTimeout(recarga)
    }
  }, [])
  return agora
}

/** Pede ao navegador para não apagar a tela. Onde não existe, a TV segue a configuração dela. */
function useTelaAcesa() {
  useEffect(() => {
    let trava: WakeLockSentinel | undefined
    let saiu = false
    const pedir = () => {
      if (document.visibilityState !== 'visible') return
      navigator.wakeLock?.request('screen').then(
        (nova) => (saiu ? void nova.release() : (trava = nova)),
        () => {}
      )
    }
    pedir()
    document.addEventListener('visibilitychange', pedir)
    return () => {
      saiu = true
      document.removeEventListener('visibilitychange', pedir)
      void trava?.release()
    }
  }, [])
}
