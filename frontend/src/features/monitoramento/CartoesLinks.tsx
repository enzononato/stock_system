import { useState } from 'react'
import { useQuery } from '@tanstack/react-query'
import { ExternalLink, Headset, Pencil } from 'lucide-react'
import { listarLinks, type LinkInternet } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { SITUACOES_SITE } from '@/features/sites/sites'
import { getErrorMessage } from '@/lib/api-error'
import { BotaoHistoricoLink } from './BotaoHistoricoLink'
import { CartaoDisponibilidade } from './CartaoDisponibilidade'
import { GraficoSeries, Legenda } from './GraficoSeries'
import { LinkFormDialog } from './LinkFormDialog'
import { LATENCIA } from './graficos'
import { CHAVE_LINKS, enderecoDoLink, latenciaGeral, linkDoContato, nomeDoLink, ordenarLinks, situacaoDoLink } from './links'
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
      <GradeCartoesLinks links={comPing} />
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

/** Os cartões, na ordem recebida. */
export function GradeCartoesLinks({ links, className = 'md:grid-cols-2 xl:grid-cols-3' }: { links: LinkInternet[]; className?: string }) {
  return (
    <ul className={`grid gap-4 ${className}`}>
      {links.map((link) => (
        <CartaoLink key={link.equipamento.id} link={link} />
      ))}
    </ul>
  )
}

function CartaoLink({ link }: { link: LinkInternet }) {
  const [editando, setEditando] = useState(false)
  const { equipamento: e, disponibilidade_pct, desde, operadora, contato, serie } = link
  const { lugar, detalhe } = nomeDoLink(e.nome)
  const situacao = rotuloSituacao(e)
  const endereco = enderecoDoLink(link)
  return (
    <CartaoDisponibilidade
      nome={e.nome}
      titulo={lugar}
      situacao={situacaoDoLink(link) === 'instavel' ? SITUACOES_SITE.instavel : situacao}
      detalhe={[...new Set([detalhe, e.ip])].filter(Boolean).join(', ')}
      resposta={formatarResposta(e.latencia_ms)}
      serie={serie}
      frase={desde ? `${situacao.texto} ${haQuanto(desde)}` : e.situacao === 'no_ar' ? 'No ar, sem queda registrada' : situacao.texto}
      disponibilidade={disponibilidade_pct}
      acoes={
        <>
          <BotaoHistoricoLink equipamento={e} className="flex-1" />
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
          <LinkFormDialog link={link} open={editando} onOpenChange={setEditando} />
        </>
      }
    >
      {(operadora || contato) && <Operadora operadora={operadora} contato={contato} />}
    </CartaoDisponibilidade>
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
