import type { ResumoZabbix } from '@/api/zabbix'
import { Button } from '@/components/ui/button'
import { Quadro } from '@/components/ui/Quadro'
import { ForaDoAr } from './ForaDoAr'
import { LinksUltimoDia } from './LinksUltimoDia'
import { MapaRede } from './MapaRede'
import { ProblemasPorCausa } from './ProblemasPorCausa'
import { UsoServidores } from './UsoServidores'

interface VisaoGeralProps {
  dados: ResumoZabbix
  onSelect: (tipo: string, local: string | null) => void
  onVerProblemas: () => void
  onVerLimites: () => void
}

/** Tudo da rede numa tela: o que caiu, onde, como estão os links e os servidores, e o que resolver. */
export function VisaoGeral({ dados, onSelect, onVerProblemas, onVerLimites }: VisaoGeralProps) {
  return (
    <div className="grid gap-4 xl:grid-cols-12">
      <Quadro titulo="Mapa da rede" descricao="Quantos estão no ar em cada unidade. Clique para ver quais." className="xl:col-span-8">
        <MapaRede equipamentos={dados.equipamentos} onSelect={onSelect} />
      </Quadro>
      <Quadro titulo="Fora do ar agora" descricao="Sem contar computadores desligados." className="xl:col-span-4">
        <ForaDoAr dados={dados} />
      </Quadro>
      <Quadro titulo="Links de internet" descricao="Últimas 24 horas. Barra mais alta, resposta mais lenta." className="xl:col-span-6">
        <LinksUltimoDia />
      </Quadro>
      <Quadro
        titulo="Servidores e máquinas virtuais"
        descricao="Uso agora, do mais apertado ao mais folgado. O traço marca o limite."
        className="xl:col-span-6"
        acao={
          <Button type="button" variant="outline" size="sm" onClick={onVerLimites}>
            Limites e alertas
          </Button>
        }
      >
        <UsoServidores />
      </Quadro>
      <Quadro
        titulo="O que resolver primeiro"
        descricao="Problemas abertos, juntos pela causa."
        className="xl:col-span-12"
        acao={
          <Button type="button" variant="outline" size="sm" onClick={onVerProblemas}>
            Ver todos os problemas
          </Button>
        }
      >
        <ProblemasPorCausa problemas={dados.problemas} limite={8} />
      </Quadro>
    </div>
  )
}
