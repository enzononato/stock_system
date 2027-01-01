import { http, HttpResponse } from 'msw'

/**
 * Handlers "de fábrica" para a suíte de frontend: cobrem só o suficiente para
 * que hooks/páginas que dependem de `GET /api/constants`, `/api/items` e
 * `/api/history` não quebrem quando um teste não se importa com o conteúdo
 * dessas respostas. Qualquer teste que precise de um corpo/status específico
 * sobrescreve com `server.use(...)` (ver `src/test/server.ts`) — nunca edite
 * estes defaults para casos de um único teste.
 */
export const handlers = [
  http.get('/api/constants', () =>
    HttpResponse.json({
      center_costs: [],
      revendas: [],
      setores: [],
      equipment_types: [],
      peripheral_types: [],
      removal_reasons: [],
      removal_reasons_attachment: {},
    })
  ),

  http.get('/api/items', () => HttpResponse.json({ items: [], total: 0 })),

  http.get('/api/history', () => HttpResponse.json({ items: [], total: 0 })),

  // O sininho do topo aparece em toda tela da TI; os limites entram nos medidores e gráficos.
  http.get('/api/alertas', () => HttpResponse.json({ alertas: [], conferido_em: new Date().toISOString() })),
  http.get('/api/alertas/limites', () => HttpResponse.json([])),

  // O Painel conta os chamados que passaram do prazo.
  http.get('/api/chamados/resumo', () =>
    HttpResponse.json({
      abertos: 0, urgentes: 0, sem_responsavel: 0, atrasados: 0, resolvidos_30d: 0, no_prazo_pct: null, tempo_medio_horas: null, por_categoria: [], portal_ligado: false,
    })
  ),

  // O Painel do Gestor confere se a cópia de segurança está em dia.
  http.get('/api/copias', () =>
    HttpResponse.json({ horario: '02:30', manter: 7, lugar_externo: true, problema: null, copias: [] })
  ),

  // A ficha do colaborador sempre lê o histórico, para o resumo do topo.
  http.get('/api/colaboradores/:id/historico', ({ params }) =>
    HttpResponse.json({
      colaborador_id: Number(params.id),
      resumo: { equipamentos: 0, acessos: 0, linhas: 0, chamados: 0 },
      eventos: [],
      fontes_com_erro: [],
    })
  ),
]
