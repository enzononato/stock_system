import { beforeEach, describe, expect, it, vi } from 'vitest'
import { screen, waitFor, within } from '@testing-library/react'
import userEvent from '@testing-library/user-event'
import { http, HttpResponse } from 'msw'
import { MemoryRouter } from 'react-router-dom'
import { server } from '@/test/server'
import { renderWithClient } from '@/test/render'
import MonitoramentoPage from '@/pages/MonitoramentoPage'
import type { NivelFalha, ResumoZabbix } from '@/api/zabbix'

const papel = vi.hoisted(() => ({ atual: 'Gestor' }))
vi.mock('@/contexts/AuthContext', () => ({
  useAuth: () => ({
    user: { id: 1, username: 'teste', role: papel.atual },
    hasRole: (...roles: string[]) => roles.includes(papel.atual),
  }),
}))

const ALTA: NivelFalha = { id: 1, nome: 'Alta', descricao: 'Atender hoje', tom: 'danger', severidade_min: 4 }
const MEDIA: NivelFalha = { id: 2, nome: 'Média', descricao: null, tom: 'pending', severidade_min: 3 }
const FIREWALL = { id: '3', nome: 'Firewall - JUAZEIRO', tipo: 'Firewalls', local: 'JUAZEIRO' }
const PC = { id: '1', nome: 'JZ-1500', tipo: 'PCs', local: 'JUAZEIRO' }

const RESUMO: ResumoZabbix = {
  lido_em: '2026-12-24T12:00:00-03:00',
  problemas: [
    {
      id: '12', nome: 'Sem resposta ao ping', severidade: 4, nivel: ALTA, seguranca: false, outro_antivirus: null,
      reconhecido: true, desde: '2026-12-24T09:00:00-03:00', equipamento: FIREWALL,
    },
    {
      id: '11', nome: 'Antivírus desligado', severidade: 3, nivel: MEDIA, seguranca: true, outro_antivirus: null,
      reconhecido: false, desde: '2026-12-20T09:00:00-03:00', equipamento: PC,
    },
  ],
  equipamentos: [
    { ...FIREWALL, ip: '10.99.0.254', situacao: 'fora', latencia_ms: null, problemas: 1 },
    { ...PC, ip: '10.99.1.16', situacao: 'no_ar', latencia_ms: null, problemas: 1 },
    { id: '4', nome: 'Internet Google', tipo: 'Links', local: null, ip: '8.8.8.8', situacao: 'no_ar', latencia_ms: 33.4, problemas: 0 },
  ],
}

let niveis: NivelFalha[]
const gravados: unknown[] = []

function montar(rota = '/monitoramento?aba=problemas', resumo: () => Response = () => HttpResponse.json(RESUMO)) {
  server.use(
    http.get('/api/zabbix/resumo', resumo),
    http.get('/api/zabbix/links', () =>
      HttpResponse.json([{ equipamento: RESUMO.equipamentos[2], disponibilidade_pct: 98.5, serie: [] }])
    ),
    http.get('/api/zabbix/servidores', () =>
      HttpResponse.json([
        {
          equipamento: { ...RESUMO.equipamentos[1], id: '7', nome: 'SRV-ERP', tipo: 'Servidores' },
          cpu_pct: 12, memoria_pct: 80, discos: [{ nome: 'D:', usado_pct: 94 }, { nome: 'C:', usado_pct: 40 }],
        },
      ])
    ),
    http.get('/api/zabbix/niveis', () => HttpResponse.json(niveis)),
    http.post('/api/zabbix/niveis', async ({ request }) => {
      const corpo = (await request.json()) as Omit<NivelFalha, 'id'>
      gravados.push(corpo)
      niveis = [...niveis, { id: 9, ...corpo }]
      return HttpResponse.json(niveis[niveis.length - 1], { status: 201 })
    }),
    http.delete('/api/zabbix/niveis/:id', ({ params }) => {
      niveis = niveis.filter((n) => n.id !== Number(params.id))
      return new HttpResponse(null, { status: 204 })
    })
  )
  return renderWithClient(
    <MemoryRouter initialEntries={[rota]}>
      <MonitoramentoPage />
    </MemoryRouter>
  )
}

beforeEach(() => {
  papel.atual = 'Gestor'
  niveis = [ALTA, MEDIA]
  gravados.length = 0
})

describe('MonitoramentoPage', () => {
  it('abre na visão geral: mapa, o que está fora, links, servidores e o que resolver', async () => {
    montar('/monitoramento')
    const fora = within(await screen.findByRole('region', { name: 'Fora do ar agora' }))
    expect(fora.getByText('Firewall - JUAZEIRO')).toBeInTheDocument()
    const link = within(screen.getByRole('region', { name: 'Links de internet' }))
    expect(await link.findByText('98,5%')).toBeInTheDocument()
    const servidores = within(screen.getByRole('region', { name: 'Servidores e máquinas virtuais' }))
    expect(await servidores.findByText('SRV-ERP')).toBeInTheDocument()
    expect(servidores.getByText('Disco D:')).toBeInTheDocument()
    expect(servidores.getByText('94%')).toBeInTheDocument()
    expect(within(screen.getByRole('region', { name: 'O que resolver primeiro' })).getByText('Não responde na rede')).toBeInTheDocument()
  })

  it('os servidores levam aos limites, e o que passou do limite fica marcado', async () => {
    server.use(
      http.get('/api/alertas/limites', () =>
        HttpResponse.json([
          { id: 1, medida: 'memoria', alvo_id: null, alvo_nome: null, valor: 75, duracao_min: 10, gravidade: 'atencao', ativo: true, avisar_email: true, abrir_chamado: false },
        ])
      ),
      http.get('/api/alertas/historico', () => HttpResponse.json({ items: [], total: 0 })),
      http.get('/api/alertas/destinatarios', () => HttpResponse.json({ emails: [] }))
    )
    montar('/monitoramento')
    const servidores = within(await screen.findByRole('region', { name: 'Servidores e máquinas virtuais' }))
    expect(await servidores.findByTitle('Memória: 80%, acima do limite de 75%')).toBeInTheDocument()
    await userEvent.click(servidores.getByRole('button', { name: 'Limites e alertas' }))
    expect(screen.getByRole('tab', { name: 'Alertas' })).toHaveAttribute('aria-selected', 'true')
    expect(await screen.findByText('75% ou mais por 10 minutos')).toBeInTheDocument()
  })

  it('uma célula do mapa abre os equipamentos daquele tipo e unidade', async () => {
    montar('/monitoramento')
    await userEvent.click(await screen.findByRole('button', { name: 'Firewalls em JUAZEIRO: 0 de 1 no ar' }))
    expect(screen.getByRole('tab', { name: 'Equipamentos (3)' })).toHaveAttribute('aria-selected', 'true')
    expect(screen.getByText('10.99.0.254')).toBeInTheDocument()
    expect(screen.queryByText('8.8.8.8')).not.toBeInTheDocument()
  })

  it('junta os problemas pela causa e abre quais são', async () => {
    montar()
    await userEvent.click(await screen.findByRole('button', { name: /Não responde na rede/ }))
    expect(screen.getByText('Firewall - JUAZEIRO')).toBeInTheDocument()
  })

  it('um por linha: nível, equipamento e quem já foi reconhecido', async () => {
    montar()
    await userEvent.click(await screen.findByRole('button', { name: 'Um por linha' }))
    const linha = screen.getByText('Não responde na rede').closest('tr')!
    expect(within(linha).getByText('Alta')).toBeInTheDocument()
    expect(within(linha).getByText('Firewall - JUAZEIRO')).toBeInTheDocument()
    expect(within(linha).getByText('Reconhecido')).toBeInTheDocument()
    expect(screen.getByText('Antivírus desligado')).toBeInTheDocument()
  })

  it('filtra só as falhas de segurança', async () => {
    montar()
    await userEvent.click(await screen.findByRole('checkbox', { name: /Só segurança/ }))
    expect(screen.getByText('Antivírus desligado')).toBeInTheDocument()
    expect(screen.queryByText('Não responde na rede')).not.toBeInTheDocument()
  })

  it('filtra por nível e por cidade', async () => {
    montar()
    await userEvent.selectOptions(await screen.findByLabelText('Nível'), 'Média')
    expect(screen.queryByText('Não responde na rede')).not.toBeInTheDocument()
    await userEvent.selectOptions(screen.getByLabelText('Nível'), '')
    await userEvent.selectOptions(screen.getByLabelText('Local'), 'JUAZEIRO')
    expect(screen.getByText('Não responde na rede')).toBeInTheDocument()
  })

  it('o quadro de um tipo abre os equipamentos dele, com IP e resposta', async () => {
    montar()
    await userEvent.click(await screen.findByRole('button', { name: /^Links/ }))
    expect(screen.getByRole('tab', { name: 'Equipamentos (3)' })).toHaveAttribute('aria-selected', 'true')
    expect(screen.getByText('8.8.8.8')).toBeInTheDocument()
    expect(screen.getByText('33,4 ms')).toBeInTheDocument()
    expect(screen.queryByText('10.99.0.254')).not.toBeInTheDocument()
  })

  it('o Gestor cadastra um nível', async () => {
    montar('/monitoramento?aba=niveis')
    await userEvent.click(await screen.findByRole('button', { name: 'Novo nível' }))
    const janela = within(screen.getByRole('dialog'))
    await userEvent.type(janela.getByLabelText('Nome *'), 'Baixa')
    await userEvent.selectOptions(janela.getByLabelText('A partir da gravidade'), '2')
    await userEvent.selectOptions(janela.getByLabelText('Cor'), 'loaned')
    await userEvent.click(janela.getByRole('button', { name: 'Salvar' }))
    expect(await screen.findByText('Baixa')).toBeInTheDocument()
    expect(gravados).toEqual([{ nome: 'Baixa', descricao: null, tom: 'loaned', severidade_min: 2 }])
  })

  it('apagar um nível pede confirmação', async () => {
    montar('/monitoramento?aba=niveis')
    await userEvent.click(await screen.findByRole('button', { name: 'Apagar Média' }))
    await userEvent.click(within(await screen.findByRole('alertdialog')).getByRole('button', { name: 'Apagar' }))
    await waitFor(() => expect(screen.queryByText('Média')).not.toBeInTheDocument())
  })

  it('o Técnico vê os níveis, mas não os altera', async () => {
    papel.atual = 'Técnico'
    montar('/monitoramento?aba=niveis')
    expect(await screen.findByText('Atender hoje')).toBeInTheDocument()
    expect(screen.queryByRole('button', { name: 'Novo nível' })).not.toBeInTheDocument()
    expect(screen.queryByRole('button', { name: 'Apagar Alta' })).not.toBeInTheDocument()
  })

  it('com o Zabbix fora do ar, diz o motivo e deixa tentar de novo', async () => {
    montar('/monitoramento', () =>
      HttpResponse.json({ detail: 'Não foi possível falar com o Zabbix.' }, { status: 503 })
    )
    expect(await screen.findByText('Não foi possível falar com o Zabbix.')).toBeInTheDocument()
    expect(screen.getByRole('button', { name: 'Tentar novamente' })).toBeInTheDocument()
  })

  it('os níveis abrem mesmo com o Zabbix fora do ar', async () => {
    montar('/monitoramento?aba=niveis', () => HttpResponse.json({ detail: 'fora' }, { status: 503 }))
    expect(await screen.findByText('Atender hoje')).toBeInTheDocument()
  })
})
