import { useState } from 'react'
import { useQuery } from '@tanstack/react-query'
import { ExternalLink, Headset, Pencil } from 'lucide-react'
import { listarLinks, type LinkInternet } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { FaixaHistorico } from '@/components/ui/FaixaHistorico'
import { StatusPill } from '@/components/ui/StatusPill'
import { formatarPct } from '@/features/sites/sites'
import { getErrorMessage } from '@/lib/api-error'
import { GraficoSeries, Legenda } from './GraficoSeries'
import { BotaoHistorico } from './HistoricoLinkDialog'
import { LinkFormDialog } from './LinkFormDialog'
import { LATENCIA } from './graficos'
import { CHAVE_LINKS, corDaDisponibilidade, enderecoDoLink, latenciaGeral, linkDoContato, nomeDoLink, ordenarLinks } from './links'
import { formatarResposta, haQuanto, rotuloSituacao } from './monitoramento'

/** Links de internet nas últimas 24 horas: um cartão para cada e a latência de todos juntos. */
export function LinksDoDia() {
  const { data, isLoading, error } = useQuery({
    queryKey: CHAVE_LINKS,
    queryFn: listarLinks,
    refetchInterval: 60_000,
    retry: false,
  })
  if (!data) return <p className="py-4 text-body-sm text-muted-foreground">{isLoading ? 'Lendo as últimas 24 horas...' : getErrorMessage(error)}</p>
  if (data.length === 0) return <p className="py-4 text-body-sm text-muted-foreground">Nenhum link monitorado.</p>

  const comPing = ordenarLinks(data.filter((l) => l.disponibilidade_pct !== null), (l) => l.disponibilidade_pct)
  const semPing = data.filter((l) => l.disponibilidade_pct === null)
  const { momentos, medidas } = latenciaGeral(comPing)
  return (
    <div className="space-y-5">
      <ul className="grid gap-4 md:grid-cols-2 xl:grid-cols-3">
        {comPing.map((link) => (
          <CartaoLink key={link.equipamento.id} link={link} />
        ))}
      </ul>
      {semPing.length > 0 && (
        <p className="text-body-sm text-muted-foreground">
          Sem leitura de ping: {semPing.map((l) => l.equipamento.nome).join(', ')}.
        </p>
      )}
      {comPing.length > 1 && momentos.length > 0 && (
        <div className="space-y-3 border-t border-border pt-4">
          <div className="flex flex-wrap items-center justify-between gap-x-4 gap-y-1">
            <h3 className="text-sm font-semibold">Latência de todos os links</h3>
            <Legenda series={LATENCIA} />
          </div>
          <GraficoSeries nome="Todos os links" momentos={momentos} passoMinutos={15} medidas={medidas} series={LATENCIA} />
        </div>
      )}
    </div>
  )
}

function CartaoLink({ link }: { link: LinkInternet }) {
  const [editando, setEditando] = useState(false)
  const { equipamento: e, disponibilidade_pct, desde, operadora, contato, serie } = link
  const { lugar, detalhe } = nomeDoLink(e.nome)
  const { texto, tom } = rotuloSituacao(e)
  const endereco = enderecoDoLink(link)
  return (
    <li className="flex min-w-0 flex-col gap-3 rounded-md border border-border p-4">
      <div className="flex items-start justify-between gap-3">
        <div className="min-w-0" title={e.nome}>
          <h3 className="flex flex-wrap items-center gap-x-2 gap-y-1">
            <span className="text-sm font-semibold">{lugar}</span>
            <StatusPill status={texto} tone={tom} />
          </h3>
          <p className="num truncate text-body-sm text-muted-foreground">
            {[...new Set([detalhe, e.ip])].filter(Boolean).join(', ')}
          </p>
        </div>
        <p className="num shrink-0 text-heading-lg font-semibold tracking-tight" title="Latência agora">
          {formatarResposta(e.latencia_ms)}
        </p>
      </div>

      <div className="space-y-1.5">
        <FaixaHistorico serie={serie} nome={e.nome} />
        <p className="flex flex-wrap justify-between gap-x-3 text-body-sm text-muted-foreground">
          <span>{desde ? `${texto} ${haQuanto(desde)}` : e.situacao === 'no_ar' ? 'No ar, sem queda registrada' : texto}</span>
          <span className="num">
            <strong className="font-semibold" style={{ color: corDaDisponibilidade(disponibilidade_pct) }}>
              {formatarPct(disponibilidade_pct)}
            </strong>{' '}
            em 24 h
          </span>
        </p>
      </div>

      {(operadora || contato) && <Operadora operadora={operadora} contato={contato} />}

      <div className="mt-auto flex gap-2">
        <BotaoHistorico equipamento={e} className="flex-1" />
        {endereco && (
          <Button asChild variant="outline" size="sm" className="flex-1">
            <a href={endereco} target="_blank" rel="noopener noreferrer" aria-label={`Abrir ${e.nome}`} title={endereco}>
              <ExternalLink aria-hidden="true" />
              Abrir
            </a>
          </Button>
        )}
        <Button
          type="button"
          variant="outline"
          size="sm"
          className="px-2.5"
          aria-label={`Editar dados de ${e.nome}`}
          title="Operadora, contato e endereço"
          onClick={() => setEditando(true)}
        >
          <Pencil aria-hidden="true" />
        </Button>
      </div>
      <LinkFormDialog link={link} open={editando} onOpenChange={setEditando} />
    </li>
  )
}

function Operadora({ operadora, contato }: Pick<LinkInternet, 'operadora' | 'contato'>) {
  const href = linkDoContato(contato)
  // O link do WhatsApp é comprido e não diz nada: com a operadora escrita, basta ela.
  const texto = [operadora, href?.startsWith('http') && operadora ? null : contato].filter(Boolean).join(', ')
  const conteudo = (
    <>
      <Headset className="size-3.5 shrink-0" aria-hidden="true" />
      <span className="truncate">{texto}</span>
    </>
  )
  const classe = 'flex min-w-0 max-w-full items-center gap-1.5 self-start text-body-sm'
  return href ? (
    <a
      href={href}
      {...(href.startsWith('http') && { target: '_blank', rel: 'noopener noreferrer' })}
      className={`${classe} font-medium text-brand-text hover:underline`}
    >
      {conteudo}
    </a>
  ) : (
    <p className={`${classe} text-muted-foreground`}>{conteudo}</p>
  )
}
