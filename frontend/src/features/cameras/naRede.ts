import type { Camera } from '@/api/cameras'
import type { EquipamentoMonitorado } from '@/api/zabbix'

/** "Camera - PETROLINA - 10.99.3.7" → "10.99.3.7": tipo e unidade já estão na tela. */
function nomeCurto(nome: string, local: string | null): string {
  const partes = nome.split(' - ').filter((p) => !/^c[âa]mera$/i.test(p.trim()) && p.trim() !== local)
  return partes.join(' - ') || nome
}

/** O id que a ponte dá à câmera deste endereço, ou null se não for uma câmera com IP. */
function idDaPonte({ tipo, ip }: EquipamentoMonitorado): string | null {
  return tipo === 'Cameras' && ip && /^\d{1,3}(\.\d{1,3}){3}$/.test(ip) ? `cam_${ip.replace(/\./g, '_')}` : null
}

/** Quem responde (true) e quem não responde (false) na rede. Sem leitura ou em manutenção, fica de fora. */
export function onlineNaRede(equipamentos: EquipamentoMonitorado[]): Map<string, boolean> {
  const mapa = new Map<string, boolean>()
  for (const e of equipamentos) {
    const id = idDaPonte(e)
    if (id && (e.situacao === 'no_ar' || e.situacao === 'fora')) mapa.set(id, e.situacao === 'no_ar')
  }
  return mapa
}

/**
 * As câmeras que o Zabbix vê, para escolher enquanto o vídeo não responde.
 * O id é o mesmo da ponte (`cam_<ip com _>`), então uma tela salva assim vale quando o vídeo voltar.
 */
export function camerasNaRede(equipamentos: EquipamentoMonitorado[]): Camera[] {
  const porId = new Map<string, Camera>()
  for (const e of equipamentos) {
    const id = idDaPonte(e)
    if (id) porId.set(id, { id, nome: nomeCurto(e.nome, e.local), grupo: e.local ?? 'SEM UNIDADE' })
  }
  return [...porId.values()]
}
