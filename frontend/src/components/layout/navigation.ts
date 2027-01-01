import {
  Activity,
  AppWindow,
  ArrowLeftRight,
  BarChart3,
  Boxes,
  Building2,
  Cable,
  Cctv,
  ClipboardCheck,
  Contact,
  DatabaseBackup,
  FileBarChart,
  FileSignature,
  Globe,
  HandHelping,
  History,
  KeyRound,
  LayoutDashboard,
  LifeBuoy,
  MapPin,
  Monitor,
  MonitorCheck,
  MonitorPlay,
  MousePointer2,
  PackageX,
  Plus,
  QrCode,
  ScrollText,
  Settings,
  Smartphone,
  Undo2,
  UserCog,
  Users,
  Wrench,
  type LucideIcon,
} from 'lucide-react'
import { semAcento } from '@/lib/format'

export interface NavItem {
  to: string
  label: string
  icon: LucideIcon
  roles?: string[]
  /** Outros começos de endereço que pertencem a esta tela (ex.: `/items/9` é de Equipamentos). */
  tambem?: string[]
  /** Outras palavras que levam a esta tela na busca. */
  busca?: string
}

export interface NavGroup {
  title: string
  icon: LucideIcon
  items: NavItem[]
}

const TI = ['Gestor', 'Técnico']
const GESTOR = ['Gestor']

/**
 * Estrutura ÚNICA de navegação. Menu, caminho do topo, botão "Novo" e busca (Ctrl+K) leem daqui.
 * No menu ficam só lugares, separados por área; o que é ação fica em `acoes`.
 */
export const navGroups: NavGroup[] = [
  {
    title: 'Painel',
    icon: LayoutDashboard,
    items: [{ to: '/', label: 'Painel', icon: LayoutDashboard, busca: 'dashboard início resumo' }],
  },
  {
    title: 'Sites e links',
    icon: Globe,
    items: [{ to: '/sites', label: 'Sites e links', icon: Globe, roles: TI, busca: 'internet caiu queda estável fora do ar histórico operadora página' }],
  },
  {
    title: 'Chamados',
    icon: LifeBuoy,
    items: [{ to: '/chamados', label: 'Chamados', icon: LifeBuoy, roles: TI, busca: 'suporte ajuda problema atendimento ticket helpdesk' }],
  },
  {
    title: 'Monitoramento',
    icon: Activity,
    items: [
      { to: '/monitoramento', label: 'Rede e servidores', icon: Activity, roles: TI, busca: 'zabbix problemas falhas links segurança antivírus' },
      { to: '/tv', label: 'Tela para TV', icon: MonitorPlay, roles: TI, busca: 'televisão tela cheia sala situação' },
      { to: '/cameras', label: 'Câmeras', icon: Cctv, roles: [...TI, 'Portaria'] },
    ],
  },
  {
    title: 'Equipamentos',
    icon: Monitor,
    items: [
      { to: '/stock', label: 'Estoque e em uso', icon: Boxes, tambem: ['/items', '/edit', '/register', '/remove'], busca: 'estoque disponível patrimônio ativos' },
      { to: '/peripherals', label: 'Periféricos', icon: MousePointer2, roles: TI, tambem: ['/link'], busca: 'mouse teclado monitor' },
      { to: '/linhas', label: 'Linhas telefônicas', icon: Smartphone, busca: 'telefone celular chip operadora' },
      { to: '/inventarios', label: 'Inventário físico', icon: ClipboardCheck, roles: TI, busca: 'contagem conferência' },
      { to: '/etiquetas', label: 'Etiquetas', icon: QrCode, roles: TI, busca: 'qr code imprimir' },
    ],
  },
  {
    title: 'Movimentações',
    icon: ArrowLeftRight,
    items: [
      { to: '/loan', label: 'Empréstimos', icon: HandHelping, roles: TI, busca: 'entregar entrega' },
      { to: '/return', label: 'Devoluções', icon: Undo2, roles: TI, busca: 'receber' },
      { to: '/manutencoes', label: 'Manutenções', icon: Wrench, roles: TI, busca: 'conserto assistência reparo' },
      { to: '/terms', label: 'Termos', icon: FileSignature, roles: TI, busca: 'responsabilidade assinatura' },
      { to: '/history', label: 'Histórico', icon: History, roles: TI, busca: 'estorno operações' },
    ],
  },
  {
    title: 'Pessoas e acessos',
    icon: Users,
    items: [
      { to: '/colaboradores', label: 'Colaboradores', icon: Contact, roles: TI, busca: 'funcionários rh' },
      { to: '/acessos/eventos', label: 'Admissões e saídas', icon: KeyRound, roles: TI, busca: 'eventos acessos desligamentos mudança de função' },
      { to: '/acessos/sistemas', label: 'Sistemas', icon: AppWindow, roles: GESTOR, busca: 'catálogo acessos' },
      { to: '/acessos/pacotes', label: 'Acessos por função', icon: Boxes, roles: GESTOR, busca: 'pacotes cargo' },
    ],
  },
  {
    title: 'Relatórios',
    icon: BarChart3,
    items: [
      { to: '/charts', label: 'Indicadores', icon: BarChart3, busca: 'gráficos' },
      { to: '/report', label: 'Relatório mensal', icon: FileBarChart, roles: TI },
      { to: '/auditoria', label: 'Auditoria', icon: ScrollText, roles: GESTOR, busca: 'quem alterou log' },
    ],
  },
  {
    title: 'Configurações',
    icon: Settings,
    items: [
      { to: '/users', label: 'Usuários', icon: UserCog, roles: GESTOR, busca: 'níveis de acesso papel convite' },
      { to: '/unidades', label: 'Unidades', icon: Building2, roles: GESTOR, busca: 'revendas filiais' },
      { to: '/locais', label: 'Locais', icon: MapPin, roles: TI, busca: 'salas almoxarifado' },
      { to: '/copias', label: 'Cópia de segurança', icon: DatabaseBackup, roles: GESTOR, busca: 'backup restaurar banco' },
    ],
  },
]

/** O que se faz (não onde se está): botão "Novo" do topo e busca. */
export const acoes: NavItem[] = [
  { to: '/chamados?novo=1', label: 'Abrir chamado', icon: LifeBuoy, roles: TI, busca: 'suporte problema ajuda' },
  { to: '/sites?novo=1', label: 'Adicionar site', icon: Globe, roles: TI, busca: 'acompanhar monitorar endereço' },
  { to: '/register', label: 'Cadastrar equipamento', icon: Plus, roles: TI, busca: 'novo ativo' },
  { to: '/register/coletor', label: 'Cadastrar esta máquina', icon: MonitorCheck, roles: TI, busca: 'coletor' },
  { to: '/loan', label: 'Emprestar equipamento', icon: HandHelping, roles: TI, busca: 'entregar' },
  { to: '/return', label: 'Receber devolução', icon: Undo2, roles: TI },
  { to: '/link', label: 'Vincular periférico', icon: Cable, roles: TI },
  { to: '/remove', label: 'Dar baixa em equipamento', icon: PackageX, roles: GESTOR, busca: 'descarte excluir' },
]

const PERFIL: NavItem = { to: '/perfil', label: 'Meu perfil', icon: UserCog, busca: 'senha 2fa conta' }

/** Papel do Agente de portaria: só vê as câmeras e o próprio perfil. */
export const PAPEL_PORTARIA = 'Portaria'
export const ROTAS_PORTARIA = ['/cameras', '/perfil']

/** Um item é visível quando não exige papel algum, ou quando o papel do usuário está na lista.
 *  O Agente de portaria é a exceção: só as rotas de `ROTAS_PORTARIA`. */
function isVisible(item: NavItem, role: string | undefined): boolean {
  if (role === PAPEL_PORTARIA) return ROTAS_PORTARIA.includes(item.to)
  return !item.roles || (!!role && item.roles.includes(role))
}

/** Áreas do menu já filtradas pelo papel do usuário, sem áreas vazias. */
export function getVisibleNavGroups(role: string | undefined): NavGroup[] {
  return navGroups
    .map((group) => ({ ...group, items: group.items.filter((item) => isVisible(item, role)) }))
    .filter((group) => group.items.length > 0)
}

export function getVisibleAcoes(role: string | undefined): NavItem[] {
  return acoes.filter((item) => isVisible(item, role))
}

/** Telas e ações visíveis para o papel, em lista única (busca do Ctrl+K). */
export function getVisibleNavItems(role: string | undefined): NavItem[] {
  return [...navGroups.flatMap((group) => group.items), ...acoes, PERFIL].filter((item) => isVisible(item, role))
}

const comeca = (caminho: string, inicio: string) => caminho === inicio || caminho.startsWith(`${inicio}/`)

/** Área e tela de um endereço, inclusive das telas de detalhe (`/items/9` → Equipamentos). */
export function localizarRota(caminho: string): { grupo: NavGroup; item: NavItem } | null {
  for (const grupo of navGroups) {
    for (const item of grupo.items) {
      if (caminho === item.to) return { grupo, item }
      if (item.to !== '/' && [item.to, ...(item.tambem ?? [])].some((i) => comeca(caminho, i))) return { grupo, item }
    }
  }
  return null
}

/** Busca por rótulo ou palavra parecida, sem exigir acento. */
export function buscarItens(itens: NavItem[], termo: string): NavItem[] {
  const alvo = semAcento(termo.trim())
  if (!alvo) return itens
  const noRotulo = itens.filter((i) => semAcento(i.label).includes(alvo))
  return [...noRotulo, ...itens.filter((i) => !noRotulo.includes(i) && semAcento(i.busca ?? '').includes(alvo))]
}
