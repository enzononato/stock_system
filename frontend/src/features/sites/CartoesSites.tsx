import { useState } from 'react'
import { useMutation, useQueryClient } from '@tanstack/react-query'
import { ExternalLink, Pencil, Trash2 } from 'lucide-react'
import { apagarSite, getHistoricoSite, type Site } from '@/api/sites'
import {
  AlertDialog,
  AlertDialogAction,
  AlertDialogCancel,
  AlertDialogContent,
  AlertDialogDescription,
  AlertDialogFooter,
  AlertDialogHeader,
  AlertDialogTitle,
} from '@/components/ui/alert-dialog'
import { Button } from '@/components/ui/button'
import { StatusPill } from '@/components/ui/StatusPill'
import { toast } from '@/components/ui/toast'
import { useAuth } from '@/contexts/AuthContext'
import { CartaoDisponibilidade } from '@/features/monitoramento/CartaoDisponibilidade'
import { PERIODOS_SITE } from '@/features/monitoramento/graficos'
import { BotaoHistorico } from '@/features/monitoramento/HistoricoDialog'
import { formatarResposta, haQuanto } from '@/features/monitoramento/monitoramento'
import { getErrorMessage } from '@/lib/api-error'
import { SiteFormDialog } from './SiteFormDialog'
import { CHAVE_SITES, enderecoCurto, rotuloSite, validades } from './sites'

/** Um cartão por site, na ordem recebida, com o mesmo desenho dos links de internet. */
export function CartoesSites({ sites, className = 'md:grid-cols-2 xl:grid-cols-3' }: { sites: Site[]; className?: string }) {
  return (
    <ul className={`grid gap-4 ${className}`}>
      {sites.map((site) => (
        <CartaoSite key={site.id} site={site} />
      ))}
    </ul>
  )
}

function CartaoSite({ site }: { site: Site }) {
  const { hasRole } = useAuth()
  const queryClient = useQueryClient()
  const [editando, setEditando] = useState(false)
  const [apagando, setApagando] = useState(false)
  const { id, nome, url, ativo, situacao, aviso, erro, verificado_em, tempo_ms, disponibilidade_pct, serie } = site
  const rotulo = rotuloSite(site)
  // Site pausado mostra o passado, mas o erro antigo não é notícia.
  const motivo = !ativo ? null : aviso ? `${aviso}. Não é falha do site.` : situacao === 'no_ar' ? null : erro && `${erro}.`

  const apagar = useMutation({
    mutationFn: () => apagarSite(id),
    onSuccess: () => {
      void queryClient.invalidateQueries({ queryKey: CHAVE_SITES })
      toast('Site removido.')
    },
    onError: (e) => toast(getErrorMessage(e, 'Não foi possível remover o site.'), 'error'),
  })

  return (
    <CartaoDisponibilidade
      nome={nome}
      titulo={nome}
      situacao={rotulo}
      detalhe={enderecoCurto(url)}
      resposta={formatarResposta(tempo_ms)}
      serie={serie}
      frase={verificado_em ? `Conferido ${haQuanto(verificado_em)}` : ativo ? 'Ainda sem leitura' : 'Parado'}
      disponibilidade={disponibilidade_pct}
      acoes={
        <>
          <BotaoHistorico
            nome={nome}
            titulo={nome}
            situacao={rotulo}
            endereco={enderecoCurto(url)}
            medida="Resposta"
            periodos={PERIODOS_SITE}
            periodoInicial="24h"
            chave={[...CHAVE_SITES, id]}
            ler={(periodo) => getHistoricoSite(id, periodo)}
            comecouEm={(quando) => `As visitas a este site começaram em ${quando}.`}
            className="flex-1"
          />
          <Button asChild variant="outline" size="sm" className="flex-1">
            <a href={url} target="_blank" rel="noopener noreferrer" aria-label={`Abrir ${nome}`} title={url}>
              <ExternalLink aria-hidden="true" />
              Abrir
            </a>
          </Button>
          <Button type="button" variant="outline" size="sm" className="px-2.5" aria-label={`Editar ${nome}`} title="Editar" onClick={() => setEditando(true)}>
            <Pencil aria-hidden="true" />
          </Button>
          {hasRole('Gestor') && (
            <Button type="button" variant="outline" size="sm" className="px-2.5" aria-label={`Remover ${nome}`} title="Remover" onClick={() => setApagando(true)}>
              <Trash2 aria-hidden="true" />
            </Button>
          )}
          <SiteFormDialog open={editando} onOpenChange={setEditando} site={site} />
          <AlertDialog open={apagando} onOpenChange={setApagando}>
            <AlertDialogContent>
              <AlertDialogHeader>
                <AlertDialogTitle>Remover {nome}?</AlertDialogTitle>
                <AlertDialogDescription>
                  O histórico deste site é apagado junto. Para só parar de visitar, edite o site e desmarque a visita.
                </AlertDialogDescription>
              </AlertDialogHeader>
              <AlertDialogFooter>
                <AlertDialogCancel>Cancelar</AlertDialogCancel>
                <AlertDialogAction onClick={() => apagar.mutate()}>Remover</AlertDialogAction>
              </AlertDialogFooter>
            </AlertDialogContent>
          </AlertDialog>
        </>
      }
    >
      {motivo && <p className="text-body-sm">{motivo}</p>}
      {validades(site).length > 0 && (
        <p className="flex flex-wrap items-center gap-x-3 gap-y-1 text-body-sm text-muted-foreground">
          {validades(site).map((v) =>
            v.logo ? <StatusPill key={v.texto} status={v.texto} tone="maintenance" /> : <span key={v.texto} className="num">{v.texto}</span>
          )}
        </p>
      )}
    </CartaoDisponibilidade>
  )
}
