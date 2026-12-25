import type { EquipamentoMonitorado } from '@/api/zabbix'
import { rotuloSituacao } from '@/features/monitoramento/monitoramento'

/** "Camera - PETROLINA - 10.99.3.7" → "10.99.3.7": tipo e unidade já estão na tela. */
function nomeCurto({ nome, local }: EquipamentoMonitorado): string {
  const partes = nome.split(' - ').filter((p) => !/^c[âa]mera$/i.test(p.trim()) && p.trim() !== local)
  return partes.join(' - ') || nome
}

/** A coluna da esquerda enquanto o vídeo não responde: as câmeras que o Zabbix vê, por unidade. */
export function ColunaCamerasNaRede({ cameras }: { cameras: EquipamentoMonitorado[] }) {
  const grupos = new Map<string, EquipamentoMonitorado[]>()
  for (const c of cameras) grupos.set(c.local ?? 'SEM UNIDADE', [...(grupos.get(c.local ?? 'SEM UNIDADE') ?? []), c])
  return (
    <div className="flex min-h-0 flex-col gap-3">
      <p className="text-xs text-muted-foreground">
        {cameras.filter((c) => c.situacao === 'no_ar').length} de {cameras.length} respondendo na rede
      </p>
      <div className="min-h-0 flex-1 space-y-3 overflow-y-auto pr-1">
        {[...grupos.entries()].map(([grupo, lista]) => (
          <section key={grupo} aria-label={grupo}>
            <h2 className="mb-1 px-1.5 text-xs font-semibold text-muted-foreground">{grupo}</h2>
            <ul>
              {lista.map((c) => {
                const { texto, tom } = rotuloSituacao(c)
                return (
                  <li key={c.id} title={`${c.nome}: ${texto}`} className="flex items-center gap-2 px-1.5 py-1 text-sm">
                    <span className="size-2 shrink-0 rounded-full" style={{ backgroundColor: `var(--status-${tom})` }} aria-hidden="true" />
                    <span className="min-w-0 flex-1 truncate">{nomeCurto(c)}</span>
                    {c.situacao !== 'no_ar' && <span className="shrink-0 text-xs text-muted-foreground">{texto}</span>}
                  </li>
                )
              })}
            </ul>
          </section>
        ))}
      </div>
    </div>
  )
}
