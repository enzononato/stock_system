import type { Camera } from '@/api/cameras'
import type { EquipamentoMonitorado } from '@/api/zabbix'

export interface CameraNaRede extends Camera {
  responde: boolean
}

/** "Camera - PETROLINA - 10.99.3.7" → "10.99.3.7": tipo e unidade já estão na tela. */
function nomeCurto(nome: string, local: string | null): string {
  const partes = nome.split(' - ').filter((p) => !/^c[âa]mera$/i.test(p.trim()) && p.trim() !== local)
  return partes.join(' - ') || nome
}

/**
 * As câmeras que o Zabbix vê, para escolher enquanto o vídeo não responde.
 * O id é o mesmo da ponte (`cam_<ip com _>`), então uma tela salva assim vale quando o vídeo voltar.
 */
export function camerasNaRede(equipamentos: EquipamentoMonitorado[]): CameraNaRede[] {
  const porId = new Map<string, CameraNaRede>()
  for (const { tipo, ip, nome, local, situacao } of equipamentos) {
    if (tipo !== 'Cameras' || !ip || !/^\d{1,3}(\.\d{1,3}){3}$/.test(ip)) continue
    const id = `cam_${ip.replace(/\./g, '_')}`
    porId.set(id, { id, nome: nomeCurto(nome, local), grupo: local ?? 'SEM UNIDADE', responde: situacao === 'no_ar' })
  }
  return [...porId.values()]
}
