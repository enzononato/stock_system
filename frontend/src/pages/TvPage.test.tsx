import { beforeEach, describe, expect, it, vi } from 'vitest'
import { screen, within } from '@testing-library/react'
import { http, HttpResponse } from 'msw'
import { MemoryRouter } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import App from '@/App'
import '@/pages/TvPage'
import { ThemeProvider } from '@/lib/theme'

let role = 'Técnico'
let carregando = false
vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({
    user: carregando ? null : { id: 1, username: 'teste', role },
    isLoading: carregando,
    login: vi.fn(),
    logout: vi.fn(),
    hasRole: (...roles: string[]) => roles.includes(role),
  }),
}))

const equipamento = (id: string, nome: string, tipo: string, situacao = 'no_ar', extra = {}) => ({
  id, nome, tipo, local: 'JUAZEIRO', ip: null, situacao, latencia_ms: 8.4, problemas: 0, ...extra,
})
const link = (eq: object, pct = 100) => ({
  equipamento: eq, disponibilidade_pct: pct, desde: null, operadora: null, contato: null, endereco: null, serie: [],
})
const site = (id: number, nome: string, situacao = 'no_ar', extra = {}) => ({
  id, nome, url: 'https://x.teste', ativo: true, situacao, verificado_em: null, http_status: 200, tempo_ms: 320, erro: null, aviso: null,
  certificado_ate: null, dominio_ate: null, disponibilidade_pct: 100, serie: [], ...extra,
})

function montar({ equipamentos, links = [], sites = [], atrasados = 0 }: { equipamentos: object[]; links?: object[]; sites?: object[]; atrasados?: number }) {
  server.use(
    http.get('/api/zabbix/resumo', () => HttpResponse.json({ lido_em: '', equipamentos, problemas: [{
      id: '1', nome: 'Windows: Is not licensed', severidade: 4, nivel: null, seguranca: false, outro_antivirus: null, reconhecido: false, desde: '',
      equipamento: { id: 'p', nome: 'PC', tipo: 'PCs', local: null },
    }] })),
    http.get('/api/zabbix/links', () => HttpResponse.json(links)),
    http.get('/api/zabbix/servidores', () => HttpResponse.json([])),
    http.get('/api/sites', () => HttpResponse.json(sites)),
    http.get('/api/chamados/resumo', () => HttpResponse.json({
      abertos: 5, urgentes: 0, sem_responsavel: 2, atrasados, resolvidos_30d: 0, no_prazo_pct: null, tempo_medio_horas: null, por_categoria: [], portal_ligado: false,
    }))
  )
  return abrir()
}

function abrir() {
  return renderWithClient(
    <ThemeProvider>
      <MemoryRouter initialEntries={['/tv']}>
        <App />
      </MemoryRouter>
    </ThemeProvider>
  )
}

beforeEach(() => {
  role = 'Técnico'
  carregando = false
})

describe('Tela para TV', () => {
  it('com tudo certo diz isso em letras grandes, sem menu e sem aviso de computador', async () => {
    montar({
      equipamentos: [equipamento('1', 'Switch', 'Switches'), equipamento('p', 'PC', 'PCs', 'fora')],
      links: [link(equipamento('2', 'Internet - SENHOR-DO-BONFIM - 1.2.3.4', 'Links'))],
      sites: [site(1, 'Portal'), site(2, 'Antigo', 'pausado', { ativo: false })],
    })
    expect(await screen.findByRole('heading', { name: 'Tudo no ar' })).toBeInTheDocument()
    expect(await screen.findByText('1 de 1 equipamentos de rede no ar')).toBeInTheDocument()
    const links = within(screen.getByRole('region', { name: 'Links de internet' }))
    expect(await links.findByText('SENHOR DO BONFIM')).toBeInTheDocument()
    expect(links.getByText('8 ms')).toBeInTheDocument()
    const sites = within(screen.getByRole('region', { name: 'Sites' }))
    expect(sites.getByText('320 ms')).toBeInTheDocument()
    expect(sites.queryByText('Antigo')).not.toBeInTheDocument()
    expect(screen.queryByText(/Windows não ativado/)).not.toBeInTheDocument()
    expect(screen.queryByRole('link', { name: 'Chamados' })).not.toBeInTheDocument()
  })

  it('mostra o que parou, os chamados atrasados e a situação por escrito', async () => {
    montar({
      equipamentos: [equipamento('1', 'Catraca', 'Catracas', 'fora'), ...Array.from({ length: 8 }, (_, i) => equipamento(`c${i}`, `Câmera ${i}`, 'Cameras', 'fora'))],
      sites: [site(1, 'Vendas', 'fora', { erro: 'Conexão recusada' })],
      atrasados: 2,
    })
    expect(await screen.findByRole('heading', { name: '11 coisas precisam de atenção' })).toBeInTheDocument()
    const lista = within(screen.getByRole('region', { name: 'Precisa de atenção' }))
    expect(lista.getAllByRole('listitem')).toHaveLength(8)
    expect(lista.getByText('E mais 4.')).toBeInTheDocument()
    expect(within(screen.getByRole('region', { name: 'Sites' })).getByText('Fora do ar')).toBeInTheDocument()
    expect(within(screen.getByRole('region', { name: 'Chamados' })).getByText('Atrasados').parentElement).toHaveTextContent('2')
  })

  it('sem leitura da rede, avisa em vez de dizer que está tudo certo', async () => {
    server.use(
      http.get('/api/zabbix/resumo', () => HttpResponse.json({ detail: 'fora' }, { status: 503 })),
      http.get('/api/sites', () => HttpResponse.json([site(1, 'Portal')]))
    )
    abrir()
    expect(await screen.findByRole('alert')).toHaveTextContent('Sem leitura: rede.')
    expect(screen.getByRole('heading', { name: 'Leitura incompleta' })).toBeInTheDocument()
  })

  it('espera a sessão ser renovada e não abre para o Jovem Aprendiz', async () => {
    carregando = true
    abrir()
    expect(screen.queryByRole('heading')).not.toBeInTheDocument()
    role = 'Jovem Aprendiz'
    carregando = false
    abrir()
    expect(await screen.findByText(/acesso restrito/i)).toBeInTheDocument()
  })
})
