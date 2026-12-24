# Central de câmeras e Agente de portaria — plano

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Página de câmeras com telas montadas pela pessoa (grade 1/4/9/16, tela cheia, zoom, telas salvas) e papel
"Agente de portaria" que só vê as câmeras das cidades liberadas.

**Architecture:** Backend FastAPI: `get_current_user` passa a recusar `Portaria` (bloqueio por padrão) e uma
dependência nova libera só auth/perfil/câmeras; duas tabelas novas (cidades liberadas por usuário, telas salvas).
Frontend React: página `/cameras` reescrita com componentes em `features/cameras/`, guarda de rota do porteiro.

**Tech Stack:** FastAPI + PyMySQL + pytest (MySQL de teste); React 18 + TS + TanStack Query 5 + Vitest/MSW.

**Spec:** `docs/superpowers/specs/2026-12-24-central-cameras-design.md`

## Global Constraints

- Papel no banco: `Portaria`; rótulo na tela: "Agente de portaria".
- Divisões permitidas: 1, 4, 9, 16. Máximo de 16 câmeras por tela.
- Zoom de 1× a 8×, passo 1,2× por giro da roda.
- Grade usa o id leve (`cam_x`); câmera sozinha usa `cam_x_hd`.
- Porteiro: sem áudio (botão escondido e codecs de áudio retirados no servidor).
- Migrações 1100+ (faixa nova "1100-1199 Câmeras"), sempre com `.down.sql`, aditivas.
- Toda escrita grava `audit.record`. Mensagens ao usuário em português claro.

## Review Focus

1. Rota que lê dados com `get_current_user` direto ou via router-level dependency: o porteiro tem de receber 403 em
   todas (teste varre todas as rotas GET sem parâmetro do app).
2. Porteiro sem cidade liberada: lista vazia, passe ok, vídeo de qualquer câmera recusado (4403).
3. Porteiro pede `cam_x_hd` de câmera de outra cidade pelo WebSocket direto: recusado.
4. Tela salva com câmera que sumiu da ponte ou que deixou de ser liberada: a página ignora o id, sem quebrar.
5. Zoom: ao voltar para 1× a imagem volta centralizada; arrastar não deixa a imagem sair do quadro.

---

### Task 1: Papel Portaria e bloqueio por padrão

**Files:**
- Create: `backend/migrations/1100_papel_portaria.sql` (+ `.down.sql`): `ALTER TABLE usuarios MODIFY role
  ENUM('Gestor','Técnico','Jovem Aprendiz','Portaria') NOT NULL;` e tabela `usuario_camera_grupos (usuario_id INT
  NOT NULL, grupo VARCHAR(100) NOT NULL, PRIMARY KEY (usuario_id, grupo), FK usuarios ON DELETE CASCADE)`. Down:
  apaga a tabela, apaga usuários `Portaria` e volta o ENUM.
- Modify: `backend/migrations/README.md` (faixa 1100-1199 Câmeras).
- Modify: `backend/app/dependencies.py`, `backend/app/routers/auth.py` (`/me`), `backend/app/routers/perfil.py`,
  `backend/app/routers/cameras.py`, `backend/app/schemas/users.py`, `backend/app/routers/users.py`,
  `backend/app/db/user_manager_db.py`.
- Test: `backend/tests/test_portaria.py`; fixtures `usuario_porteiro`, `token_porteiro`, `client_porteiro` em
  `conftest.py`.

**Interfaces:**
- Produces: `usuario_qualquer_papel(credentials) -> CurrentUser` (mesma validação de `get_current_user`, sem recusar
  papel); `get_current_user` recusa `Portaria` com 403 "O Agente de portaria só tem acesso às câmeras.".
- Produces: `UserDBManager.grupos_cameras(usuario_id) -> list[str]` (ordenado) e
  `definir_grupos_cameras(usuario_id, grupos: list[str]) -> None` (substitui tudo).
- Produces: `UserCreate.grupos_cameras: list[str] = []` (só gravado quando role == Portaria);
  `UserResponse.grupos_cameras: list[str] = []`; `PUT /api/users/{id}/grupos-cameras` body `{"grupos": [...]}`
  (Gestor; 400 se o usuário não for Portaria; nomes aparados, vazios descartados, sem repetição, até 100 chars).

- [ ] Testes (falham antes):
  - `test_porteiro_bloqueado_em_todas_as_rotas_get`: para cada rota GET do app sem `{` no caminho, fora de
    `/api/auth/me`, `/api/perfil`, `/api/cameras*`, `/health`, `/api/health`, docs/openapi, o porteiro recebe 403.
  - `test_porteiro_ve_me_e_perfil` (200 nos dois, `role == "Portaria"`).
  - `test_gestor_cria_porteiro_com_cidades`: POST `/api/users` `{"email": "porteiro2@revalle.com.br", "role":
    "Portaria", "grupos_cameras": ["Juazeiro", " Juazeiro ", ""]}` → GET `/api/users` mostra
    `grupos_cameras == ["Juazeiro"]`.
  - `test_gestor_troca_cidades_do_porteiro` (PUT → `["Juazeiro","Petrolina"]`, auditado) e
    `test_trocar_cidades_de_quem_nao_e_porteiro_da_400`.
  - `test_tecnico_nao_troca_cidades` (403).
- [ ] Implementar; rodar `test_portaria.py`, `test_users*.py`, `test_auth*.py`, `test_cameras.py`.
- [ ] Commit.

### Task 2: Câmeras por cidade e sem áudio para o porteiro

**Files:**
- Modify: `backend/app/services/cameras.py`, `backend/app/routers/cameras.py`.
- Test: `backend/tests/test_cameras.py`.

**Interfaces:**
- Consumes: Task 1 (`usuario_qualquer_papel`, `grupos_cameras`).
- Produces: `cameras.id_base(src) -> str` (tira `_hd`); `cameras.listar_cameras_cache() -> list[dict]` (cache de
  60 s para o WebSocket); `cameras.tirar_audio(texto: str) -> str` (se for `{"type":"mse","value":...}`, remove
  codecs que começam com `mp4a`, `opus`, `flac`, `alaw`, `ulaw`; outro texto volta igual).
- Papéis com acesso: Gestor, Técnico, Portaria. Porteiro: lista filtrada pelas cidades; WebSocket fecha com
  `4403` quando a câmera não é de cidade liberada (ou some da lista).

- [ ] Testes: `test_lista_do_porteiro_so_mostra_cidades_liberadas`, `test_porteiro_sem_cidade_ve_lista_vazia`,
  `test_video_de_outra_cidade_recusado_ao_porteiro` (inclui `_hd`), `test_video_da_cidade_liberada_abre`,
  `test_tirar_audio` (`"avc1.640029,mp4a.40.2,opus"` → `"avc1.640029"`; texto não-JSON igual),
  `test_porteiro_tem_audio_retirado_no_repasse`.
- [ ] Implementar; rodar `test_cameras.py`.
- [ ] Commit.

### Task 3: Telas salvas

**Files:**
- Create: `backend/migrations/1101_camera_telas.sql` (+ down): `camera_telas (id PK, usuario_id FK CASCADE, nome
  VARCHAR(60), divisao TINYINT, cameras JSON, criado_em, atualizado_em, UNIQUE(usuario_id, nome))`.
- Create: `backend/app/db/camera_tela_db.py`, `backend/app/schemas/cameras.py`.
- Modify: `backend/app/routers/cameras.py`.
- Test: `backend/tests/test_camera_telas.py`.

**Interfaces:**
- `GET /api/cameras/telas` → `{"telas": [{id, nome, divisao, cameras, atualizado_em}]}` (só as próprias, por nome).
- `POST /api/cameras/telas` (201), `PUT /api/cameras/telas/{id}`, `DELETE /api/cameras/telas/{id}` (204).
- Validação: nome aparado 1–60; divisao ∈ {1,4,9,16}; cameras 1–16 ids únicos no padrão `cam_` sem `_hd`;
  `len(cameras) <= divisao`; nome repetido do mesmo usuário → 409 "Você já tem uma tela com esse nome.";
  máximo 50 telas por usuário (400). Tela de outro usuário → 404.

- [ ] Testes: criar/listar/renomear/apagar; validações acima; `test_tela_de_outro_usuario_da_404`;
  `test_porteiro_salva_tela`.
- [ ] Implementar; rodar.
- [ ] Commit.

### Task 4: Central de câmeras (frontend)

**Files:**
- Create: `frontend/src/features/cameras/layout.ts` — `DIVISOES = [1,4,9,16]`, `divisaoAutomatica(n) -> 1|4|9|16`
  (menor divisão que cabe n, máx 16), `colunas(divisao) -> number` (√).
- Create: `frontend/src/features/cameras/zoom.ts` — `aplicarRoda(estado, deltaY, ponto, tamanho) -> Zoom` e
  `arrastar(estado, dx, dy, tamanho) -> Zoom`, com `Zoom = {escala, x, y}`, escala 1–8, passo 1,2, deslocamento
  limitado para a imagem não sair do quadro; escala 1 ⇒ x = y = 0.
- Create: `frontend/src/features/cameras/QuadroCamera.tsx` (PlayerCamera + zoom por roda/arrasto + duplo clique +
  botão "Voltar ao normal" quando ampliado), `SeletorCameras.tsx` (lista por cidade com busca e caixas de marcar,
  trava em 16), `telas.ts` (API das telas salvas).
- Modify: `frontend/src/features/cameras/PlayerCamera.tsx` (prop `estiloVideo` para o transform do zoom),
  `frontend/src/api/cameras.ts`, `frontend/src/pages/CamerasPage.tsx`.
- Test: `layout.test.ts`, `zoom.test.ts`, `frontend/src/pages/CamerasPage.test.tsx` (reescrever).

**Comportamento da página:**
- Barra: seletor de tela salva, "Salvar" (pede nome; se for a tela aberta, atualiza), "Apagar", divisão 1/4/9/16
  (automática ao mudar a seleção, trocável), "Tela cheia" (`requestFullscreen` no contêiner da grade).
- Sem tela salva e sem seleção: começa com as primeiras câmeras do primeiro grupo até 4.
- Última tela usada: `localStorage['cameras.ultimaTela.<userId>']`.
- Duplo clique num quadro: só ele, com `_hd` (e som se o papel permitir); Esc/botão volta.
- Ids da tela salva que não estão na lista são ignorados.

- [ ] Testes: divisões e zoom (unitários); página: marcar 5 câmeras → grade de 9 com 5 vídeos; trocar para 16;
  salvar tela (POST com nome, divisão e câmeras); abrir tela salva; duplo clique abre `_hd`; porteiro não vê
  botão de som; tela salva com câmera inexistente não quebra.
- [ ] Implementar; `npx tsc --noEmit`, `npx vitest run`.
- [ ] Commit.

### Task 5: Porteiro no frontend e cadastro pelo Gestor

**Files:**
- Modify: `frontend/src/components/layout/navigation.ts` (porteiro vê só Câmeras e Meu perfil),
  `frontend/src/App.tsx` (guarda: papel Portaria em rota que não seja `/cameras` ou `/perfil` → `/cameras`;
  rota `/cameras` libera Portaria), componentes do layout que chamam API (não chamar para o porteiro),
  `frontend/src/pages/UsersPage.tsx` (opção "Agente de portaria", caixas de cidades da lista de câmeras ao criar
  e botão "Cidades das câmeras" na linha do porteiro), `frontend/src/api/users.ts`.
- Test: `frontend/src/features/cameras/portaria.test.tsx`, `frontend/src/pages/UsersPage.test.tsx`.

- [ ] Testes: porteiro em `/` cai em `/cameras`; menu só com Câmeras e Meu perfil; Gestor cria porteiro com
  cidades (POST com `role: "Portaria"` e `grupos_cameras`); Gestor troca cidades (PUT).
- [ ] Implementar; tsc + vitest + build.
- [ ] Commit.

### Task 6: Fechamento

- [ ] Suíte backend completa e frontend completa; revisão final do branch; push e PR.
