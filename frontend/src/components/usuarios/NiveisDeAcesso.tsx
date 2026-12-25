import type { User } from '@/api/users'
import { Quadro } from '@/components/ui/Quadro'

/** O que cada papel faz no sistema. A regra de verdade é a do backend (`app/dependencies.py`). */
const PAPEIS: { papel: string; rotulo?: string; pode: string; detalhe: string }[] = [
  {
    papel: 'Gestor',
    pode: 'Faz tudo, inclusive dar baixa, estornar, e cuidar de usuários, unidades, auditoria, sistemas e níveis de falha.',
    detalhe: 'Entra sempre com verificação em duas etapas.',
  },
  {
    papel: 'Técnico',
    pode: 'Cuida do dia a dia: cadastro, entrega, devolução, termos, manutenção, inventário, linhas, câmeras e monitoramento.',
    detalhe: 'Não dá baixa, não estorna e não mexe em usuários.',
  },
  {
    papel: 'Jovem Aprendiz',
    pode: 'Só consulta: painel, equipamentos, gráficos e linhas.',
    detalhe: 'Vê o CPF escondido e não vê e-mail nem telefone.',
  },
  {
    papel: 'Portaria',
    rotulo: 'Agente de portaria',
    pode: 'Só vê as câmeras das cidades liberadas, sem som.',
    detalhe: 'Não acessa o resto do sistema.',
  },
]

export function NiveisDeAcesso({ usuarios }: { usuarios: User[] }) {
  return (
    <Quadro titulo="Níveis de acesso" descricao="O que cada papel pode fazer e quantas pessoas têm cada um.">
      <dl className="divide-y divide-border">
        {PAPEIS.map(({ papel, rotulo, pode, detalhe }) => {
          const total = usuarios.filter((u) => u.role === papel).length
          return (
            <div key={papel} className="grid gap-1 py-3 first:pt-0 last:pb-0 sm:grid-cols-[12rem_1fr] sm:gap-4">
              <dt>
                <span className="text-body-sm font-semibold">{rotulo ?? papel}</span>
                <span className="block text-xs text-muted-foreground">{total === 1 ? '1 pessoa' : `${total} pessoas`}</span>
              </dt>
              <dd className="text-body-sm">
                {pode}
                <span className="block text-muted-foreground">{detalhe}</span>
              </dd>
            </div>
          )
        })}
      </dl>
    </Quadro>
  )
}
