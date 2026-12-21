# Colaboradores pela API do Tangerino e da Sólides, com desligamento automático — design

Data: 2026-12-21. Pedido do responsável: "quero usar o da Sólides pela API, que aí quando tiver uma mudança já altera no sistema de patrimônio". Decisões tomadas na conversa: fonte direta nas APIs (Tangerino + Sólides), a mudança que mais importa é o **desligamento** ("pra cobrar a devolução e desativar os acessos"), e o aviso é **só no painel, sem e-mail**.

## Intenção
Hoje o Patrimônio lê os colaboradores uma vez por dia da tabela `"colaboradores-revalle"` no Postgres de RH. Não se sabe quem alimenta essa tabela nem com que frequência, e ela não tem e-mail nem gestor. Quando alguém é desligado, o Patrimônio só descobre no dia seguinte (se a tabela tiver sido atualizada), e alguém precisa abrir à mão o evento de desligamento para cobrar a devolução do equipamento e desativar os acessos.

A meta é: o desligamento cadastrado no Tangerino aparece no Patrimônio em até ~15 minutos, e o evento de desligamento já nasce aberto, com as tarefas de desativar cada acesso, sem ninguém precisar lembrar.

## O que existe hoje (relevante)
- `backend/app/services/colaboradores_source.py`: lê o Postgres de RH e devolve `list[ColaboradorRH]` (`cpf, nome, cargo, setor, unidade, matricula, email, telefone, situacao, gestor_nome`). `normalizar_situacao` faz "data de demissão preenchida = desligado".
- `backend/app/db/colaborador_db.py`: `sincronizar(registros)` faz upsert por CPF numa transação; `origem='rh'` ausente da base vira `desligado`; valores editados à mão (`email_manual`, `telefone_manual`, `superior_manual`) não são sobrescritos; o superior imediato é resolvido pelo nome do gestor (único colaborador ativo com aquele nome). `executar_sincronizacao` registra início, fim e auditoria, com trava para rodar uma por vez. A unidade da base de RH (`unidade_rh`) é ligada às unidades do Patrimônio por `unidades.alias_rh` (hoje códigos `RV-JZ`, `RV-PE`...).
- Job `sincronizar_colaboradores` em `app/jobs.py`, diário (`COLABORADORES_SYNC_HORA`).
- Desligamento já existe como evento de acesso (`AcessoEventoDBManager.abrir`, tipo `desligamento`): cria uma tarefa "desativar" por acesso ativo; o evento só fecha quando todas as tarefas estão resolvidas e não há equipamento pendente. Um evento aberto por colaborador (`Conflito` se já houver).
- Painel: alerta `colaborador_desligado` ("Fulano (desligado) ainda está com equipamento").
- O Painel DP (projeto `solides-bi`, separado) já consulta as duas APIs; o conhecimento das armadilhas está no `PROJECT_STATE.md` dele (seção 4.1 e 4.2) e no código `lib/tangerino.ts` / `lib/solides.ts`.

### As APIs
- **Tangerino** (`https://employer.tangerino.com.br`, header `Authorization: <TANGERINO_TOKEN>`, sem "Bearer"):
  - `GET /employee/find-all?page=&size=`: funcionários com `id, name, email, cpf, admissionDate, resignationDate, jobRoleDTO{id}, company{id}, lastManager{id}` (datas em ms).
  - **Armadilhas:** paginação começa em 1 (`page=0` e `page=1` devolvem a mesma página; usar `size=1000`); sem parâmetro devolve **só ativos**, com `showFired=1` devolve **só demitidos** (conjuntos disjuntos, chamar os dois); o status confiável é `resignationDate` preenchido, não o campo `fired`.
  - Nomes de cargo e filial vêm de listas próprias (`/job-role/find-all` e `/companies`); ver `lib/tangerino.ts` do Painel DP. (O gestor existe na API, mas não é usado: ver Objetivo 2.)
  - A mesma pessoa pode aparecer mais de uma vez (readmissão, troca de empresa) com IDs diferentes e o mesmo CPF.
  - Filiais vêm com nome tipo "Revalle Juazeiro", "Revalle Serrinha".
- **Sólides RH** (`https://app.solides.com/pt-BR/api/v1`, header `Authorization: Token token=<SOLIDES_TOKEN>`):
  - `GET /colaboradores`: só **ativos**, com `idNumber` (CPF) e `department.name` no formato `"[CIDADE] - Setor"`. Serve para o **setor** (o Tangerino não tem).
- Nenhuma das duas tem webhook conhecido. A atualização é por consulta periódica.

## Objetivos
1. A sincronização de colaboradores passa a usar as APIs do Tangerino e da Sólides, a cada `COLABORADORES_SYNC_MINUTOS` (padrão **15**).
2. O cadastro recebe automaticamente: nome, CPF, cargo, setor, unidade (filial), e-mail e situação. **O gestor não vem da API** (decisão do responsável em 21/12: o Tangerino devolve o último gestor cadastrado, que nem sempre é o atual); gestor e superior imediato ficam como estão no cadastro. Regras de edição manual continuam: o que foi editado à mão não é sobrescrito.
3. Quando a sincronização muda alguém para `desligado` e essa pessoa **está com equipamento ou tem acesso ativo**, o Patrimônio **abre sozinho o evento de desligamento**, como se um técnico tivesse aberto, com `aberto_por = "sistema"` e a observação "Aberto automaticamente: desligamento informado pelo Tangerino (demissão em dd/mm/aaaa)."
4. O painel mostra, além do alerta de equipamento que já existe, um alerta novo `acessos_a_desativar`: "Fulano (desligado) tem N acessos a desativar", para cada evento de desligamento aberto com tarefa pendente, levando ao evento.
5. A fonte antiga (Postgres de RH) continua disponível como alternativa, para voltar atrás sem novo deploy.

## Não objetivos
- E-mail ou WhatsApp de aviso (decidido: só painel).
- Iniciar a devolução no sistema sozinho (mudar o status do equipamento): a devolução depende do equipamento voltar fisicamente.
- Admissão automática e mudança de função automática (podem vir depois; esta entrega só trata o desligamento).
- Mudar o Painel DP.
- Webhook.

## O que tornaria isso um fracasso
- **Desligar em massa por falha da API** (timeout, token vencido, resposta vazia ou pela metade): abriria dezenas de eventos falsos. É o risco principal.
- Desligar alguém que não saiu (por exemplo, a pessoa que só trocou de empresa e aparece com um registro demitido e outro ativo).
- Abrir dois eventos para a mesma pessoa, ou reabrir a cada 15 minutos.
- Apagar dado bom do cadastro porque a API não trouxe o campo (ex.: telefone, que hoje vem da tabela de RH).
- Token aparecer em log, em mensagem de erro ou no repositório.

## Abordagens consideradas
1. **Escolhida: o Patrimônio chama direto o Tangerino e a Sólides.** Fica independente do Painel DP; usa tokens próprios (os mesmos valores do Painel DP). Reaproveita o conhecimento documentado das armadilhas da API.
2. Ler do Painel DP: exigiria uma rota nova lá para outro sistema (as rotas dele exigem login de pessoa) e o Patrimônio dependeria do Painel DP no ar.
3. Manter a tabela de RH no Postgres: sem e-mail, sem gestor, frequência fora do nosso controle.

## Como funciona

### Fonte nova: `backend/app/services/colaboradores_api.py`
- `ler_todos() -> list[ColaboradorRH]` (mesmo tipo da fonte atual, para `sincronizar` não mudar de contrato).
- Busca no Tangerino: ativos e demitidos (duas chamadas paginadas), cargos (`/job-role/find-all`, nome em `description`) e filiais (`/companies`, nome em `fantasyName`, senão `descriptionName`, senão `socialReason`); na Sólides: `/colaboradores`. **Não** consulta gestores.
- Montagem por CPF (só dígitos, `cpf_valido`):
  - **Unificação:** se o CPF aparece em vários registros do Tangerino, vale o **ativo** (sem `resignationDate`); entre vários ativos ou vários demitidos, o de admissão mais recente.
  - `nome` = `name`; `email` = `email`; `cargo` = nome do cargo; `unidade` = nome da filial; `gestor_nome` = `None` e o `sincronizar` **não altera** `gestor_nome_rh` nem o superior com a fonte `api`; `matricula` = ver "Matrícula" nas regras abaixo (o id do Tangerino **não** é matrícula); `setor` = parte "Setor" do departamento da Sólides (pelo CPF); `telefone` = o da API se existir, senão `None`; `situacao` = `desligado` se `resignationDate`, senão `ativo`.
  - A data de demissão (`resignationDate`) é devolvida junto (campo novo opcional em `ColaboradorRH`, `demissao: date | None`) para a observação do evento.
- Timeout de 30 s por chamada; até 3 tentativas com espera crescente em erro de rede ou 5xx; token nunca em log nem em mensagem.
- Falha do Tangerino (qualquer chamada essencial: ativos ou demitidos) levanta `ColaboradoresIndisponivel` e a sincronização inteira é cancelada sem mexer em nada. Falha da Sólides só deixa o setor como está (o registro vem com `setor = None` e um aviso no log) e a sincronização continua.

### Escolha da fonte e frequência
- `COLABORADORES_FONTE`: `api` | `postgres`. Padrão: `api` quando `TANGERINO_TOKEN` está definido; senão `postgres` (comportamento atual).
- Com `api`, o job `sincronizar_colaboradores` roda a cada `COLABORADORES_SYNC_MINUTOS` (padrão 15); com `postgres`, continua diário em `COLABORADORES_SYNC_HORA`.
- O botão "Sincronizar agora" do Gestor usa a fonte configurada.

### Proteções contra desligamento em massa
- Se a fonte devolve **menos ativos** do que `(1 - COLABORADORES_QUEDA_MAXIMA) ×` os colaboradores hoje ativos com `origem='rh'` (padrão `COLABORADORES_QUEDA_MAXIMA = 0.2`, ou seja, queda de mais de 20%), a sincronização é cancelada com erro "A base de colaboradores devolveu muito menos ativos que o esperado; sincronização cancelada para não desligar pessoas por engano." Nada é gravado; o erro fica no log de sincronização e aparece na tela de colaboradores, como os erros atuais.
- Com a fonte `api`, quem **some** da resposta (não está nem nos ativos nem nos demitidos) **não** vira desligado: só vira desligado quem tem `resignationDate`. (Com a fonte `postgres`, a regra antiga de "ausente vira desligado" continua.)

### Unidade
- O nome da filial do Tangerino é ligado à unidade do Patrimônio por `unidades.alias_rh` e, se não houver alias igual, pelo **nome da unidade** (comparação sem acento e sem diferença de maiúsculas). Assim "Revalle Juazeiro" casa com a unidade "Revalle Juazeiro" sem configurar nada. Filial sem correspondência deixa `unidade_id` vazio (como hoje) e entra na contagem de "sem unidade" da sincronização.
- `alias_rh` passa a aceitar **vários nomes separados por `;`** (ex.: `RV-RP; Revalle Ribeira do Pombal`), para valer nas duas fontes. A tela de Unidades explica isso no campo "Nome na base de RH".
- Conferido em produção (21/12): das 7 unidades, 5 têm o mesmo nome da filial do Tangerino; **2 não**: "Revalle Ribeira" ↔ filial "Revalle Ribeira do Pombal" e "Revalle Bonfim" ↔ filial "Revalle Senhor do Bonfim". No deploy, o Gestor completa o "Nome na base de RH" dessas duas (passo do checklist de deploy no README).

### Desligamento automático
- `sincronizar` passa a devolver, no `ResumoSync`, a lista de colaboradores que **mudaram para desligado nesta execução** (id e data de demissão).
- Depois da transação da sincronização, para cada um: se tem equipamento (`STATUS_COM_COLABORADOR`, pelo vínculo ou pelo CPF, mesma regra do alerta atual) ou acesso ativo, chama `AcessoEventoDBManager.abrir(ctx=AuditContext.sistema(), tipo="desligamento", ...)` com a observação acima. `Conflito` (já existe evento aberto) é ignorado. Qualquer outro erro é logado por colaborador e não cancela os demais nem a sincronização.
- Quem foi desligado e não tem equipamento nem acesso: nada é aberto.
- Readmissão (o CPF volta a ter registro ativo): a situação volta para `ativo` pela sincronização normal; o evento de desligamento que estiver aberto **não** é fechado sozinho (o técnico decide).
- O resumo da sincronização (tela de colaboradores e auditoria) mostra quantos eventos foram abertos automaticamente.

### Painel
- Alerta novo `acessos_a_desativar` (severidade alta), um por evento de desligamento aberto com tarefa "desativar" pendente: "Fulano (desligado) tem N acessos a desativar", com link para o evento (`/acessos/eventos/{id}`, a rota que já existe).

### Configuração (README e `backend/.env.example`)
- `TANGERINO_TOKEN`, `SOLIDES_TOKEN` (segredos; mesmos valores do Painel DP), `TANGERINO_EMPLOYER_BASE` (padrão `https://employer.tangerino.com.br`), `SOLIDES_BASE` (padrão `https://app.solides.com/pt-BR/api/v1`), `COLABORADORES_FONTE`, `COLABORADORES_SYNC_MINUTOS`, `COLABORADORES_QUEDA_MAXIMA`.

## Restrições
- Convenções do projeto (`AGENTS.md`): branch + PR, TDD, mensagens em português, `audit.record` nas escritas, migração só se precisar (aditiva, com `.down.sql`, faixa nova 1100+).
- Testes sem rede: respostas das APIs simuladas (`httpx.MockTransport`), com fixtures que reproduzem as armadilhas (paginação base 1, ativos e demitidos disjuntos, CPF repetido, cargo e filial por id).
- Nenhum token no repositório nem em log.

## Regras que fecham pontas (revisão de 21/12)
- **Data de demissão futura** (aviso prévio, demissão agendada): só vira `desligado` quando `resignationDate` (convertida para dia de Brasília, `America/Sao_Paulo`) é **hoje ou antes**. Antes disso continua `ativo`.
- **Demitidos antigos:** CPF demitido que **não existe** no cadastro do Patrimônio **não é criado** (o histórico da empresa tem milhares; só interessa quem já está no cadastro). CPF ativo novo é criado, como hoje.
- **Evento automático só para desligamento recente:** abre evento quem mudou para `desligado` nesta execução **e** tem data de demissão nos últimos `COLABORADORES_DESLIGAMENTO_DIAS` (padrão **30**) dias. Na virada da fonte antiga para a API, quem já tinha saído há mais tempo vira `desligado` sem evento automático; se estiver com equipamento, o alerta "desligado ainda está com equipamento" do painel já aparece.
- **Matrícula:** a API não sobrescreve a matrícula já gravada (1450 cadastros têm a do RH). Só preenche se o Tangerino tiver um campo de matrícula/registro de verdade e a matrícula estiver vazia; o id interno do Tangerino **não** é usado como matrícula.
- **Cargo:** o nome do cargo do Tangerino substitui o atual (mesmo padrão em maiúsculas; conferido em produção: ainda não há nenhum pacote de acesso por função nem evento de acesso, então nada quebra).
- **Desligado sem CPF válido:** fica de fora, como hoje, e entra na contagem de "ignorados" do resumo da sincronização (o Tangerino casa 100% por CPF no Painel DP).
- **Proteção de queda na virada:** compara com os ativos de hoje (1260 em 21/12); o Tangerino tem ~1380 ativos, então a virada não esbarra no limite. `COLABORADORES_QUEDA_MAXIMA` é configurável se precisar.
- **Carga na API:** chamadas ao Tangerino **uma de cada vez** (o token é o mesmo do Painel DP, que limita a 3 simultâneas), com até 3 tentativas em erro de rede, 5xx ou **429**, com espera crescente.
- **Nome da filial:** usar o mesmo campo que o Painel DP usa para o nome da filial (`lib/tangerino.ts`, `getCompanies`), que é o que mostra "Revalle Juazeiro".

## Decidido por mim (o responsável pode corrigir)
- Frequência de 15 minutos e limite de queda de 20%.
- Com a fonte `api`, sumir da resposta não desliga ninguém; só a data de demissão desliga.
- Evento automático só para quem tem equipamento ou acesso ativo.
- Readmissão não fecha o evento sozinha.
- Telefone: se a API não trouxer, o cadastro mantém o que tem.
- Unidade casada pelo nome da filial quando não há alias.

## Deixado para quem constrói
- Detalhes de chamada de cargos e filiais no Tangerino (copiar de `lib/tangerino.ts` do Painel DP, em `C:/Users/enzo.jz/dev/solides-bi-mcp`).
- Se `colaboradores` precisa de coluna nova para guardar a data de demissão (só se for útil para a tela; a observação do evento já leva a data).
- Organização interna do módulo da API e dos testes.
