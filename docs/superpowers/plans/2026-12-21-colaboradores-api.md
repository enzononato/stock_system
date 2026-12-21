# Colaboradores pelas APIs do Tangerino e da Sólides — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Sincronizar colaboradores a cada 15 min pelas APIs do Tangerino e da Sólides e abrir sozinho o evento de desligamento de quem saiu e está com equipamento ou acesso.

**Architecture:** Fonte nova `colaboradores_api.ler_todos()` devolve o mesmo `list[ColaboradorRH]` da fonte Postgres; `sincronizar` ganha um modo `api` com regras próprias; depois da sincronização, os desligamentos recentes abrem `acesso_eventos` tipo `desligamento`; o painel ganha o alerta `acessos_a_desativar`.

**Tech Stack:** FastAPI, PyMySQL, httpx (`MockTransport` nos testes), React 18 + Vitest/MSW.

**Spec:** `docs/superpowers/specs/2026-12-21-colaboradores-api-design.md` · Referência das APIs: `C:/Users/enzo.jz/dev/solides-bi-mcp/PROJECT_STATE.md` (4.1, 4.2), `lib/tangerino.ts`, `lib/solides.ts` (só leitura).

## Global Constraints
- Tangerino: base `TANGERINO_EMPLOYER_BASE` (padrão `https://employer.tangerino.com.br`), header `Authorization: <TANGERINO_TOKEN>` sem "Bearer". Paginação **base 1** (`page=1`, `size=1000`), resposta `{content, totalPages, totalElements}`; `/employee/find-all` sem parâmetro = **só ativos**, com `showFired=1` = **só demitidos**; conferir `len == totalElements` (tudo ou nada). Cargos: `/job-role/find-all` (nome em `description`). Filiais: `/companies` (lista ou `{content}`; nome = `fantasyName` → `descriptionName` → `socialReason`). **Não** chamar `/manager/find-all`.
- Sólides: base `SOLIDES_BASE` (padrão `https://app.solides.com/pt-BR/api/v1`), header `Authorization: Token token=<SOLIDES_TOKEN>`; `GET /colaboradores` → lista com `idNumber` (CPF) e `department.name` = `"[CIDADE] - Setor"`.
- Chamadas uma de cada vez; timeout 30 s; até 3 tentativas em erro de rede, 5xx ou 429 (espera 1 s, 2 s); token nunca em log nem em mensagem de erro.
- Datas `admissionDate`/`resignationDate` em ms → dia em `America/Sao_Paulo`. `desligado` só se `resignationDate` ≤ hoje (Brasília).
- Gestor **não** vem da API: `gestor_nome = None` e, no modo `api`, `sincronizar` não toca `gestor_nome_rh` nem o superior.
- Matrícula: o id do Tangerino **não** é matrícula; a API não sobrescreve matrícula (manda `None`).
- Config novas (todas com padrão): `TANGERINO_TOKEN=""`, `SOLIDES_TOKEN=""`, `TANGERINO_EMPLOYER_BASE`, `SOLIDES_BASE`, `COLABORADORES_FONTE=""` (vazio = `api` se `TANGERINO_TOKEN`, senão `postgres`), `COLABORADORES_SYNC_MINUTOS=15`, `COLABORADORES_QUEDA_MAXIMA=0.2`, `COLABORADORES_DESLIGAMENTO_DIAS=30`.
- Observação do evento automático, exata: `Aberto automaticamente: desligamento informado pelo Tangerino (demissão em dd/mm/aaaa).`
- Mensagem da proteção de queda, exata: `A base de colaboradores devolveu muito menos ativos que o esperado; sincronização cancelada para não desligar pessoas por engano.`
- Mensagens em português; `audit.record` nas escritas; testes sem rede.
- Teste de backend: `bash C:/Users/enzo.jz/dev/patrimonio/_tools/run-backend-tests.sh C:/Users/enzo.jz/dev/patrimonio/busca colab <args pytest>` (MySQL de teste e imagem já no ar; não criar nem remover containers/imagens). Frontend: `cd frontend && npx vitest run <arquivo>`, `npx tsc --noEmit`.
- Commits terminam com `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`.

## Review Focus
1. API do Tangerino devolvendo página faltando, timeout ou token inválido: nada é gravado, ninguém é desligado — testes nas Tasks 1 e 2.
2. Pessoa com um registro demitido e outro ativo (readmissão/troca de empresa): fica **ativa** — teste na Task 1.
3. A sincronização a cada 15 min não reabre evento para quem já tem evento aberto nem para quem foi desligado há mais de 30 dias — teste na Task 3.
4. Telefone, matrícula, gestor e superior existentes não são apagados pela fonte `api` — teste na Task 2.
5. A fonte `postgres` continua se comportando exatamente como antes (suíte atual de colaboradores verde sem mudar asserções) — Task 2.

---

### Task 1: Fonte de colaboradores pelas APIs

**Files:**
- Create: `backend/app/services/colaboradores_api.py`
- Modify: `backend/app/services/colaboradores_source.py` (`ColaboradorRH` ganha `demissao: date | None = None` no fim), `backend/app/core/config.py` (as 8 variáveis do Global Constraints)
- Test: `backend/tests/test_colaboradores_api.py` (unitário, `pytestmark = pytest.mark.unit`)

**Interfaces:**
- Produces: `ler_todos(*, transport: httpx.BaseTransport | None = None, hoje: date | None = None) -> list[ColaboradorRH]`; `buscar_por_cpf(cpf: str) -> ColaboradorRH | None` (usa `ler_todos` com cache em memória de 15 min); levanta `ColaboradoresIndisponivel` (de `colaboradores_source`) em falha do Tangerino, com mensagem sem token.
- Cada `ColaboradorRH`: `cpf` (só dígitos), `nome`, `cargo`, `setor` (parte depois de `"] - "`, espaços colapsados; `None` se Sólides falhar ou não tiver o CPF), `unidade` (nome da filial), `matricula=None`, `email`, `telefone` (`None` se a API não tiver campo de telefone), `situacao` (`ativo`|`desligado`), `gestor_nome=None`, `demissao` (date ou None).

- [ ] **Step 1: Testes que falham** (respostas simuladas com `httpx.MockTransport`, roteando por caminho e `page`/`showFired`):
  - `test_pagina_desde_1_e_junta_ativos_e_demitidos` → 2 páginas de ativos (totalPages=2) + 1 de demitidos; resultado tem todos; a primeira requisição pede `page=1&size=1000`.
  - `test_pagina_faltando_cancela` → `totalElements` maior que o recebido → `ColaboradoresIndisponivel`.
  - `test_token_invalido_cancela_sem_vazar_token` → 401 → `ColaboradoresIndisponivel`; `"tok-secreto"` não está em `str(e)`.
  - `test_429_e_5xx_tentam_de_novo` → 429, 503, 200 → sucesso com 3 chamadas (monkeypatch do `time.sleep`).
  - `test_cpf_repetido_ativo_vence` → mesmo CPF: demitido (admissão 2025) e ativo (admissão 2024) → 1 registro, `situacao="ativo"`.
  - `test_cpf_repetido_dois_demitidos_vale_admissao_mais_recente`.
  - `test_demissao_futura_continua_ativo` (`hoje` fixo, `resignationDate` amanhã) e `test_demissao_hoje_desliga` (com `demissao` = hoje).
  - `test_cargo_filial_e_setor_por_id_e_cpf` → cargo de `/job-role/find-all`, filial "Revalle Juazeiro" de `/companies` (`fantasyName`), setor "Entrega" de `"[JUAZEIRO] - Entrega"`.
  - `test_solides_fora_mantem_sincronizacao_sem_setor` → Sólides 500 → registros com `setor=None`, sem exceção.
  - `test_gestor_e_matricula_ficam_vazios` → `gestor_nome is None`, `matricula is None`, e nenhuma chamada a `/manager/find-all`.
  - `test_cpf_invalido_ou_ausente_fica_de_fora`.
- [ ] **Step 2:** Rodar `… colab tests/test_colaboradores_api.py -q` → FAIL. **Step 3:** implementar (httpx síncrono, chamadas sequenciais). **Step 4:** PASS.
- [ ] **Step 5:** Commit `feat(colaboradores): fonte de colaboradores pelas APIs do Tangerino e da Sólides`.

### Task 2: Sincronização no modo `api`

**Files:**
- Modify: `backend/app/db/colaborador_db.py` (`sincronizar`, `ResumoSync`, `_ResolvedorUnidades`, `executar_sincronizacao`), `backend/app/services/colaboradores_source.py` (função `fonte_configurada() -> Literal["api","postgres"]` e `ler_da_fonte()` / `buscar_por_cpf_na_fonte(cpf)` que escolhem a fonte), `backend/app/routers/colaboradores.py` (consulta por CPF usa a fonte configurada), `backend/app/jobs.py` (job a cada `COLABORADORES_SYNC_MINUTOS*60` s com `api`; diário como hoje com `postgres`; com `api` registra o job mesmo sem `COLABORADORES_DATABASE_URL`)
- Test: `backend/tests/test_colaboradores_sync_api.py` (integração; registros montados à mão, sem rede)

**Interfaces:**
- Consumes: Task 1 (`ler_todos`, `ColaboradorRH.demissao`).
- Produces: `ColaboradorDBManager.sincronizar(registros, *, fonte: Literal["api","postgres"] = "postgres") -> ResumoSync`; `ResumoSync` ganha `desligados_agora: list[dict] = field(default_factory=list)` (cada `{"id": int, "demissao": date | None}`) e `eventos_abertos: int = 0` (`registrar_sync_fim` continua gravando só os campos antigos).

Regras do modo `api` (o modo `postgres` não muda):
- **Queda:** antes de gravar, se ativos na fonte `< (1 - COLABORADORES_QUEDA_MAXIMA) × ativos origem='rh' no cadastro` (e o cadastro tem > 0 ativos), levanta `ColaboradoresSourceError` com a mensagem exata do Global Constraints.
- CPF novo com `situacao="desligado"` **não** é criado.
- Ausente da fonte **não** vira desligado.
- `email`/`telefone` `None` vindos da fonte **não** apagam o gravado; `gestor_nome_rh` não é alterado; o superior não é realinhado por esta sincronização (pular `_alinhar_superiores`).
- `desligados_agora`: linhas que estavam `ativo`/`afastado` e passaram a `desligado` nesta execução.
- `_ResolvedorUnidades`: `alias_rh` aceita vários nomes separados por `;` (cada um comparado com `_chave`); depois, `unidades.nome` como hoje.

- [ ] **Step 1: Testes que falham:**
  - `test_modo_api_nao_cria_demitido_novo`, `test_modo_api_ausente_nao_desliga`, `test_modo_api_desliga_e_lista_desligados_agora` (com data).
  - `test_modo_api_preserva_telefone_matricula_gestor_e_superior` (colaborador com telefone, matrícula, `gestor_nome_rh` e `superior_id` gravados; registro da API com `None` → nada muda nesses campos).
  - `test_queda_grande_cancela_sem_gravar` (cadastro com 10 ativos rh; fonte com 7 ativos → erro exato; nada alterado) e `test_queda_pequena_segue` (9 ativos).
  - `test_alias_com_varios_nomes` (`alias_rh = "RV-RP; Revalle Ribeira do Pombal"` resolve as duas formas).
  - `test_fonte_configurada` (vazio + token → api; vazio sem token → postgres; explícito respeitado).
  - `test_job_a_cada_15_min_com_api` (após `registrar_jobs()` com fonte api, o job `sincronizar_colaboradores` tem `a_cada_segundos == 900`).
  - `test_consulta_cpf_usa_fonte_api` (monkeypatch de `colaboradores_api.buscar_por_cpf`).
- [ ] **Step 2:** FAIL. **Step 3:** implementar. **Step 4:** PASS + `tests/test_colaboradores.py` e demais testes de colaboradores **sem mudar asserções existentes**.
- [ ] **Step 5:** Commit `feat(colaboradores): sincronização no modo api com proteção de queda e aliases múltiplos`.

### Task 3: Desligamento automático

**Files:**
- Modify: `backend/app/db/colaborador_db.py` (`executar_sincronizacao`: depois da transação e do registro do fim, chama o serviço abaixo e preenche `resumo.eventos_abertos`; auditoria do resumo depois disso)
- Create: `backend/app/services/desligamento_automatico.py`
- Test: `backend/tests/test_desligamento_automatico.py`

**Interfaces:**
- Consumes: Task 2 (`ResumoSync.desligados_agora`); `AcessoEventoDBManager.abrir(ctx, colaborador_id=, tipo="desligamento", cargo_anterior=None, cargo_novo=None, observacao=)`; `AcessoDBManager.equipamentos_com_colaborador(colaborador_id)` e `listar_acessos(colaborador_id=, status="ativo")`; `AuditContext.sistema()`.
- Produces: `abrir_eventos_de_desligamento(desligados: list[dict], *, hoje: date | None = None) -> int` (quantidade aberta).

Regras: só quem tem `demissao` e `hoje - demissao <= COLABORADORES_DESLIGAMENTO_DIAS`; só quem tem equipamento ou acesso ativo; `Conflito` (evento já aberto) ignorado; outro erro logado (`logger.exception`) e segue para o próximo; observação exata do Global Constraints.

- [ ] **Step 1: Testes que falham:**
  - `test_abre_evento_para_desligado_recente_com_equipamento` → evento `desligamento`, `aberto_por="sistema"`, observação exata com a data em dd/mm/aaaa.
  - `test_abre_evento_para_desligado_com_acesso_ativo_e_cria_tarefas_desativar`.
  - `test_nao_abre_sem_equipamento_nem_acesso`, `test_nao_abre_desligamento_antigo` (31 dias), `test_nao_reabre_quando_ja_ha_evento_aberto`.
  - `test_erro_num_colaborador_nao_impede_os_outros` (monkeypatch de `abrir` levantando para o primeiro).
  - `test_sincronizacao_api_completa_abre_evento` (integração: `executar_sincronizacao` com `ler_da_fonte` monkeypatched devolvendo a pessoa desligada ontem que está com item → 1 evento; segunda execução → 0 eventos novos; `resumo.eventos_abertos` 1 depois 0).
- [ ] **Step 2:** FAIL. **Step 3:** implementar. **Step 4:** PASS + suíte completa do backend `… colab -q -m "not mudanca_esperada"`.
- [ ] **Step 5:** Commit `feat(colaboradores): abre o evento de desligamento automaticamente`.

### Task 4: Alerta no painel, tela de Unidades e documentação

**Files:**
- Modify: `backend/app/services/painel.py` e `backend/app/db/painel_db.py` (tipo `acessos_a_desativar`, severidade `alta`, logo depois de `colaborador_desligado` em `TIPOS_ALERTA`), `frontend/src/api/painel.ts` (`TipoAlerta`), `frontend/src/features/painel/alertas.ts` (ordem e rótulo `Acessos a desativar de desligado`), tela de Unidades (texto de ajuda do campo "Nome na base de RH": `Pode ter mais de um nome, separados por ";" (ex.: RV-RP; Revalle Ribeira do Pombal).`), `README.md` (variáveis novas na tabela; seção curta "Colaboradores pela API" com o passo de deploy: tokens e completar o "Nome na base de RH" de Revalle Ribeira → `RV-RP; Revalle Ribeira do Pombal` e Revalle Bonfim → `RV-BF; Revalle Senhor do Bonfim`), `backend/.env.example`, `AGENTS.md` (seção Colaboradores e Tarefas agendadas atualizadas)
- Test: testes do painel existentes no backend (novo caso) e `frontend/src/features/painel/*.test.ts(x)` (novo caso)

Alerta: um por evento de desligamento **aberto** com tarefa `desativar` pendente: título `"{nome} (desligado) tem {N} acesso(s) a desativar"` (`acesso` no singular quando N=1), descrição `"Evento de desligamento #{id}"`, link `/acessos/eventos/{id}`, `colaborador_id`, `desde` = `aberto_em`.

- [ ] **Step 1: Testes que falham:** backend `test_alerta_acessos_a_desativar` (evento aberto com 2 tarefas pendentes → 1 alerta com título "… tem 2 acessos a desativar"; evento concluído → nenhum); frontend: grupo "Acessos a desativar de desligado" aparece com o alerta.
- [ ] **Step 2:** FAIL. **Step 3:** implementar + docs. **Step 4:** PASS; backend completo; `npx tsc --noEmit && npm run test:run && npm run build`.
- [ ] **Step 5:** Commit `feat(painel): alerta de acessos a desativar e documentação da fonte pela API`.
