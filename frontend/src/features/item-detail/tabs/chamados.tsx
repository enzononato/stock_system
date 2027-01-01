import { descreverEquipamento } from '@/components/acessos/rotulos'
import { ChamadosDe } from '@/features/chamados/ChamadosDe'
import type { ItemDetailTab } from '../types'

const tab: ItemDetailTab = {
  id: 'chamados',
  label: 'Chamados',
  order: 45,
  roles: ['Gestor', 'Técnico'],
  Component: ({ item }) => (
    <ChamadosDe item={{ id: item.id, descricao: descreverEquipamento(item) }} vazio="Nenhum chamado deste equipamento." />
  ),
}
export default tab
