import { ChamadosDe } from '@/features/chamados/ChamadosDe'
import type { ColaboradorDetailTab } from '../types'

const tab: ColaboradorDetailTab = {
  id: 'chamados',
  label: 'Chamados',
  order: 60,
  roles: ['Gestor', 'Técnico'],
  Component: ({ colaborador }) => (
    <ChamadosDe colaboradorId={colaborador.id} vazio="Esta pessoa ainda não pediu nada à TI." />
  ),
}
export default tab
