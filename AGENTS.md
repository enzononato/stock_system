# AGENTS.md — contexto do projeto Patrimônio Revalle

Este arquivo é para quem chega ao projeto sem contexto: uma pessoa nova ou um agente de código (Codex, Claude Code etc.). Leia inteiro antes de mudar qualquer coisa. Os detalhes estão no `README.md`, em `docs/` e em `backend/migrations/README.md`; aqui fica o mapa e as regras.

Estado descrito: `main` em 26/11/2026 (PRs #2 a #5 mesclados e em produção).

---

## 1. Regras de trabalho (obrigatórias)

1. **Nunca trabalhe direto na `main`.** Para cada mudança, crie um branch a partir da `main` atualizada: `feat/<assunto>`, `fix/<assunto>`, `docs/<assunto>` ou `chore/<assunto>`.
2. **Commit a cada mudança, por menor que seja.** Uma mudança lógica por commit, com mensagem em português no padrão `tipo(escopo): descrição` (ex.: `fix(coletor): mensagem do servidor sem JSON cru`). Tipos usados: `feat`, `fix`, `docs`, `test`, `chore`, `ci`.
3. **Termine com um pull request para a `main`.** Quem faz o merge é o responsável pelo sistema, no GitHub. Não faça merge nem push na `main`.
4. **O CI precisa passar** (GitHub Actions, `.github/workflows/ci.yml`: testes do backend contra MySQL de teste e tipos, testes e build do frontend). Rode localmente antes de abrir o PR (seção 6).
5. **Teste antes de implementar** (TDD): escreva o teste que falha, depois o código. Mudança sem teste não entra.
6. **Segredos nunca vão para o repositório.** Senhas, tokens e chaves ficam só no `.env` do servidor e nas variáveis do EasyPanel. `backend/.env` está no `.gitignore`; use `backend/.env.example` como modelo, com valores de exemplo.
7. **Nunca rode testes nem scripts contra o banco de produção.** A suíte se recusa a rodar se as variáveis apontarem para produção. Não contorne essa trava.
8. **A base de RH (Postgres) é somente leitura.** O sistema só lê os colaboradores de lá. Nunca escreva nela.
9. **Mudanças de banco só por migração aditiva** (seção 5). Nunca apague nem renomeie coluna ou tabela existente.
10. **Mensagens para o usuário sempre em português**, claras, sem termos técnicos.
11. **Atualize este arquivo** quando mudar algo que ele descreve: módulo novo, regra nova, variável nova.

---

## 2. O que é o sistema

O **Patrimônio** é o controle de equipamentos de TI da Revalle (revendas e unidades na BA e em PE). Ele registra:
- cada equipamento (notebook, desktop, celular, impressora, tablet, switch, HD, nobreak, access point) e seus periféricos;
- com qual colaborador o equipamento está, com termo de responsabilidade assinado;
- manutenções, transferências entre unidades, baixa com apagamento de dados (LGPD), inventário físico com etiqueta QR, linhas telefônicas e os acessos do colaborador a sistemas (admissão, desligamento, mudança de função).

Ele substituiu um sistema desktop em Tkinter. `dist/Controle de Estoque.exe` é desse sistema antigo, guardado só como histórico; não mexa.

Endereço em produção: **https://patrimonio.revalle.com.br**

### Papéis
| Papel | Pode |
|---|---|
| **Gestor** | Tudo, mais: baixa, estorno, usuários, unidades, auditoria, catálogo de acessos e sincronização manual de colaboradores. 2FA obrigatório. |
| **Técnico** | Operação do dia a dia: cadastro, empréstimo, devolução, termos, manutenções, inventário, etiquetas, linhas, colaboradores, relatórios. |
| **Jovem Aprendiz** | Só leitura: painel, estoque, gráficos e linhas. Recebe o CPF mascarado e não vê e-mail nem telefone. |

As regras ficam no backend (`gestor_only`, `gestor_or_tecnico`, `require_role` em `backend/app/dependencies.py`). O frontend só esconde botões; **a permissão de verdade é a do backend**, e toda regra nova precisa de teste de API.

---

## 3. Arquitetura

```
/
├── backend/                 API FastAPI (Python 3.12)
│   ├── app/
│   │   ├── main.py          cria o app, registra routers, roda migrações e agendador no startup
│   │   ├── core/            config (Settings via pydantic-settings), security (JWT, hash)
│   │   ├── dependencies.py  autenticação, papéis, IP do cliente, rate limit (slowapi)
│   │   ├── routers/         um arquivo por módulo da API (/api/...)
│   │   ├── schemas/         modelos Pydantic de entrada e saída (validação de domínio fica aqui)
│   │   ├── db/              acesso ao MySQL com SQL puro (PyMySQL, get_cursor), um manager por módulo
│   │   ├── services/        regras de negócio e integrações (e-mail, RH, RevSign, PDF, exportações, auditoria...)
│   │   ├── templates/       e-mails (HTML) e o script do coletor (PowerShell)
│   │   └── jobs.py          tarefas agendadas
│   ├── migrations/          NNNN_*.sql + NNNN_*.down.sql
│   ├── modelos/             modelos .docx dos termos (versionados)
│   ├── scripts/             migrate, reset_2fa, marcar_assinatura, seed e diagnósticos
│   └── tests/               pytest (unitários e de integração contra MySQL de teste)
├── frontend/                SPA React 18 + TypeScript + Vite
│   └── src/
│       ├── api/             um cliente por módulo (axios em api/client.ts)
│       ├── pages/           telas (uma por rota)
│       ├── features/        partes de tela por módulo (estoque, item-detail, coletor, inventario...)
│       ├── components/      componentes comuns (ui/ do shadcn, layout/, equipment/...)
│       ├── contexts/        AuthContext (login, logout, sessão)
│       └── test/            MSW, render com React Query, setup do Vitest
├── docs/                    CI, testes, decisões e planos (docs/superpowers/specs e plans)
├── docker-compose.yml       produção local/self-hosted (backend + frontend com nginx)
└── docker-compose.test.yml  MySQL de teste efêmero (porta 3307)
```

**Backend:** FastAPI 0.115, Pydantic 2, PyMySQL (SQL escrito à mão, sem ORM), slowapi (limite de requisições), python-docx (termos), openpyxl e fpdf2 (Excel e PDF), psycopg (leitura da base de RH), pyotp e cryptography (2FA), boto3 (storage S3 opcional), LibreOffice headless na imagem (conversão de termos para PDF).

**Frontend:** React 18, React Router 7, TanStack Query 5, Tailwind 3 com componentes shadcn/ui, Vitest e Testing Library com MSW. O nginx do container do frontend serve o build, faz proxy de `/api/` para o backend e manda os cabeçalhos de segurança (`Content-Security-Policy`, `Strict-Transport-Security`): recurso de fora do site (script, fonte, imagem, chamada) só funciona se entrar na política em `frontend/nginx.conf.template`, e há teste (`src/test/nginxPolicy.test.ts`).

**Bancos:**
- **MySQL** (produção: MySQL 9; testes: MySQL 8.0.40) é o banco do sistema. As tabelas antigas (`items`, `history`, `peripherals`, `equipment_peripherals`, `usuarios`, `unidades`, `revoked_tokens`) são criadas pelos managers em `app/db/`; todo o resto vem das migrações.
- **Fontes de colaboradores:** as APIs do Tangerino e da Sólides (padrão, quando há `TANGERINO_TOKEN`) ou o **Postgres de RH** (tabela `"colaboradores-revalle"`, só leitura). Qualquer uma copia os colaboradores para a tabela `colaboradores` do MySQL.

---

## 4. Módulos e fluxos principais

### Equipamento e situação (`items.status`)
`Disponível` → empréstimo iniciado → `Pendente` (aguarda o termo assinado) → confirmado → `Indisponível` (em uso) → devolução iniciada → `Pendente Devolução` → confirmada → `Disponível`.
Também há `Em Manutenção`. A baixa marca `is_active = 0`; equipamentos de dados (notebook, desktop, celular, tablet, HD) exigem o registro do apagamento.
Toda operação grava em `history`, que também alimenta o estorno (só Gestor, com reconfirmação de senha). Os campos que cada tipo de equipamento mostra ficam em `frontend/src/components/equipment/TypeSpecificFields.tsx` (`TYPE_FIELDS`).

### Colaboradores (`/api/colaboradores`)
Vêm das APIs do Tangerino (cadastro, cargo, filial, datas) e da Sólides (setor), sincronizadas a cada `COLABORADORES_SYNC_MINUTOS` (15), ou manualmente pelo Gestor. Sem `TANGERINO_TOKEN`, vêm da base de RH (Postgres), com sincronização diária (`COLABORADORES_SYNC_HORA`). E-mail, telefone e superior imediato podem ser completados à mão, e a sincronização não sobrescreve o que foi editado. Quem sai da base vira `desligado`, sem ser apagado (fonte Postgres; na fonte API só a data de demissão desliga e quem some da resposta não é desligado). O CPF é validado pelos dígitos verificadores. As datas de admissão e desligamento vêm da mesma fonte; o Jovem Aprendiz não as vê. Salário, saúde, documentos e nascimento ficam de fora de propósito (LGPD).
  - Na fonte API o gestor **não** vem da API (o Tangerino devolve o último cadastrado, não o atual): a sincronização não toca no superior. `desligado` só vale com a demissão em data ≤ hoje (Brasília). Se vierem menos ativos que o esperado (queda acima de `COLABORADORES_QUEDA_MAXIMA`, 20%) ou a API falhar, nada é gravado. O "Nome na base de RH" da unidade aceita vários nomes separados por `;`.
  - Depois da sincronização, quem foi desligado nos últimos `COLABORADORES_DESLIGAMENTO_DIAS` (30) dias e tem equipamento ou acesso ativo ganha, sozinho, um evento de desligamento (`services/desligamento_automatico.py`), sem duplicar. A cada execução um passe de recuperação tenta de novo quem ficou sem evento (falha, deadlock, outro evento aberto); evento `desligamento` aberto a partir da data de demissão, mesmo cancelado ou concluído, não é reaberto. O painel mostra o alerta `acessos_a_desativar` enquanto houver tarefa `desativar` pendente.

  - A ficha da pessoa abre com o resumo (equipamentos, acessos, linhas e chamados em aberto) e a aba **Histórico** (`GET /api/colaboradores/{id}/historico`, `services/historico_colaborador.py`): equipamentos recebidos e devolvidos, termos, linhas, acessos, admissão, desligamento e chamados numa só lista. Fonte que falhar entra em `fontes_com_erro` e as outras aparecem. Módulo novo que envolva a pessoa precisa entrar ali.

### Termos de responsabilidade (`/api/termos`, `services/termos*.py`)
Tipos: `entrega`, `devolucao` e `uso`. O termo `uso` é pedido a qualquer momento e pode ser agendado. O termo é gerado em `.docx` a partir de `backend/modelos/`, preenchendo marcadores `{{campo}}`.
- **Integração com o RevSign** (assinatura eletrônica): o contrato está em `docs/integracoes/revsign-contrato-patrimonio.md`.
  - O termo é convertido para PDF com LibreOffice (`services/termo_pdf.py`) e enviado com o CPF do colaborador. O termo `uso` vai como `ENTREGA`, por decisão do responsável.
  - A volta chega por um webhook com HMAC (`/api/integrations/revsign/webhook`) e por consulta periódica.
  - Toda falha cai em **assinatura manual**, com o motivo na tela.
- **Estado atual:** integração **desligada** (`REVSIGN_ENABLED=false`). Os termos seguem o fluxo manual: baixar, assinar e anexar o PDF.
- Os modelos têm o marcador invisível `{{assinatura}}` (fonte branca), que o RevSign usa para posicionar o campo de assinatura. Se trocar um modelo, rode `python scripts/marcar_assinatura.py` a partir de `backend/`.

### Login e sessão (`/api/auth`, `/api/users`)
- **Entrada:** login com e-mail `@revalle.com.br` e senha. Contas antigas, que entravam por nome de usuário, confirmam o e-mail com um código no próximo acesso.
- **Etapas do login:** a resposta traz `etapa` = `ok`, `mfa`, `cadastro_2fa` ou `cadastro_email`, com um token temporário para cada etapa.
- **2FA:** TOTP, obrigatório para Gestor, com códigos de recuperação. O segredo é cifrado com `TOTP_ENCRYPTION_KEY`, que **não pode mudar**: trocar a chave invalida os autenticadores.
- **Contas novas:** o Gestor informa só o e-mail e o papel, e a pessoa recebe um convite para criar a senha. Ninguém define a senha de outra pessoa.
- **Sessão:** o access token fica em memória e o refresh token num cookie httpOnly. `usuarios.sessao_versao` permite encerrar todas as sessões de um usuário. O cookie é trocado a cada renovação e o anterior é cancelado: no frontend, toda renovação passa por `umaAbaPorVez` (`api/sessao.ts`), senão duas abas abertas juntas derrubam o login.

### Coletor de dados da máquina (`/api/coletor`, `features/coletor/`)
1. Na máquina que vai cadastrar, o técnico abre `/register/coletor` e copia um comando para o **Win+R**.
2. O comando baixa um script PowerShell (`backend/app/templates/coletor/coletor.ps1`). O script lê marca, modelo, serial, host, domínio, CPU, RAM, disco, sistema, licença (Product ID), AnyDesk e MAC, e envia em JSON.
3. O backend normaliza para os campos do formulário (`services/coletor_normalizacao.py`) e procura uma máquina já cadastrada por serial, MAC ou AnyDesk.
4. O cadastro abre preenchido. Ao salvar, a página **sai da conta do técnico** naquele computador.

Detalhes que importam:
- O código do comando é de uso único, vale 15 minutos e o banco guarda só o hash SHA-256.
- As rotas públicas do coletor são autorizadas só por esse código e têm limite de requisições.
- Adaptadores USB (dock) não identificam a máquina.
- **Pendente:** testar o Win+R numa máquina real da empresa. Até agora o script só rodou em modo "só mostrar", sem enviar.

### Outros módulos
- `manutencoes`: ordens de manutenção, envio à assistência, custo e retorno.
- `transferencias`: equipamento entre unidades.
- `linhas`: linhas telefônicas, com eventos e relatório de custo por unidade.
- `inventarios` e `etiquetas`: folha A4 de etiquetas QR (o QR aponta para `APP_PUBLIC_URL/e/{id}`), leitura pela câmera do celular e relatório de divergências.
- `painel`: indicadores e alertas calculados na hora (garantia, termo pendente, devolução atrasada, manutenção parada, desligado com equipamento). A tela junta a isso a rede do Zabbix, os sites, os chamados em aberto e quem mais caiu.
- `exportacoes`: Excel e PDF das listagens.
- `acessos`: catálogo de sistemas, pacotes por cargo e tarefas de criar ou desativar acesso. Guarda só o login, **nunca senha**.
  - O sistema tem tipo (site, programa ou serviço), endereço (link http/https sem usuário nem senha, ou caminho do programa) e suporte. A tela mostra se o site está no ar quando o mesmo host está em `sites`.
  - `GET /api/acessos/funcoes` diz, por cargo, quantas pessoas ativas há e a quem falta algum sistema do pacote (tela "Acessos por função").
- `audit`: registro de alterações (`services/audit.py`, `audit.record(...)`) em todo fluxo de escrita. Mantenha isso em funcionalidades novas.
- `locais` e `unidades`: locais físicos por unidade; a unidade tem `alias_rh` para ligar ao código da base de RH (RV-PE, RV-JZ...).
- `cameras` (`/api/cameras`, `pages/CamerasPage.tsx`, `features/cameras/`): câmeras da empresa ao vivo, só para Gestor e Técnico.
  - O vídeo vem do **go2rtc** que roda no computador do CPD (a "ponte das câmeras", instalada fora deste repositório). A VPS alcança esse computador por um túnel WireGuard (`wg-cpd`, VPS `100.70.0.1` ↔ CPD `100.70.0.2`).
  - O backend lista as câmeras (`/cameras.json` da ponte), emite um passe de 60 s (`type="passe_cameras"`) e repassa o WebSocket do vídeo (`/api/cameras/ws`), sem olhar o conteúdo. O navegador nunca fala com a ponte nem vê a senha dela; a senha das câmeras fica só no computador do CPD.
  - A lista fica à esquerda. O quadro mostra "Todas" (padrão: um quadro por câmera marcada, sem sobra, até 32) ou uma quantidade fixa: 1, 4, 9, 16, 25 ou 32 (`features/cameras/layout.ts`); para mudar uma câmera de lugar, arraste o quadro ou use o botão "Mudar de lugar" (toque e teclado), e "Salvar tela" guarda a ordem; com mais câmeras do que quadros, há páginas. Canal de gravador (DVR/NVR) tem id `cam_<ip>_c<n>`. Na primeira visita nada vem marcado: quem escolhe é a pessoa, e depois abre a última tela salva. Sem vídeo disponível, a lista usa as câmeras que o Zabbix enxerga (`features/cameras/naRede.ts`, mesmo id da ponte), e dá para marcar e salvar a tela. Um clique abre a câmera sozinha; nela, o clique dá zoom e o seguinte tira.
  - Gestor e Técnico trocam o nome de uma câmera para todos (`PUT /api/cameras/nomes/{id}`, tabela `camera_nomes`). O nome da ponte continua guardado nela e volta quando o nome trocado é apagado.
  - O frontend toca o vídeo com Media Source Extensions (`features/cameras/mse.ts`) e só transmite as câmeras do grupo aberto que estão na tela. Tudo começa mudo; só a câmera ampliada tem o botão de som (aparece desativado quando a câmera não envia áudio).

- `chamados` (`/api/chamados`, `pages/ChamadosPage.tsx`, `features/chamados/`): pedidos e problemas atendidos pela TI, só para Gestor e Técnico. A TI registra pela pessoa, ou a própria pessoa abre pelo portal (abaixo).
  - Situações: `aberto` → `em_atendimento` → `aguardando` → `resolvido` ou `cancelado`; encerrar pede um texto, e reabrir limpa a solução. O chamado liga a pessoa, o equipamento e a unidade (que vem da pessoa quando não é informada).
  - Datas em horário de Brasília (`agora_local`).
  - **Prazo** (`core/expediente.py`, `services/prazos.py`): cada prioridade tem horas de prazo, contadas no expediente ou corridas; o relógio para enquanto o chamado está `aguardando` ou encerrado. O padrão fica em `db/chamado_db.py`, e o Gestor muda no botão "Prazos" (`PUT /api/chamados/prazos`, vale também para os abertos). Perto de vencer, um e-mail vai para quem cuida ou, sem ninguém, para os e-mails dos alertas. Feriado conta como dia normal.
  - **Portal do colaborador** (`/ajuda`, `/api/portal`, `services/portal.py`, `features/portal/`): rotas públicas, **desligadas por padrão** (`CHAMADOS_PORTAL_ENABLED`). A pessoa entra com um código enviado ao e-mail da ficha e recebe um cookie que só vale ali; não é conta do sistema. Vê só os chamados que ela mesma abriu (`origem = 'portal'`), nunca os que a TI registrou por ela. A resposta da TI vai para a pessoa, também por e-mail, a menos que marque "Só para a TI" (`interno`). E-mail repetido em duas fichas não entra. Nenhuma resposta pode dizer se um e-mail existe.
- `sites` (`/api/sites`, `pages/SitesPage.tsx`, `features/sites/`): sites da empresa visitados pelo próprio backend a cada minuto (job `visitar_sites`). Gestor e Técnico cadastram e editam; só o Gestor remove, porque o histórico vai junto. Não diz quais sites as pessoas acessam: isso depende do registro do firewall.
  - **Sites e links** (`/sites`) é a área principal da TI e fica sozinha no menu, logo depois do Painel: cartões dos sites e dos links de internet, filtro por situação, busca e as quedas dos últimos 7 dias. O Painel mostra os mesmos cartões.
  - **Queda** = duas leituras seguidas sem resposta, ou mais (`services/quedas.py`, usado por sites e links). Uma falha sozinha é instabilidade. `GET /api/sites/quedas?dias=` e `GET /api/zabbix/links/quedas?dias=`; a tela agrupa por site ou link.
  - **Validade:** a visita lê o vencimento do certificado, e o job `conferir_dominios` pergunta o do domínio ao registro (`services/dominios.py`, RDAP: registro.br, .com/.net e .org), uma vez por dia. Aparecem no cartão e têm limites próprios nos alertas. Sem leitura, a tela não afirma nada.
  - O **Histórico** do site (`GET /api/sites/{id}/historico?periodo=1h|6h|24h|3d|7d|30d`) usa a mesma janela dos links (`features/monitoramento/HistoricoDialog.tsx`). As visitas ficam guardadas por 30 dias.
  - **Proxy:** com `SITES_PROXY`, as visitas saem por ele. Quando é o proxy que barra (407, 403 ou proxy fora), nada é gravado como falha: o motivo vai para `sites.aviso` e o cartão mostra "Bloqueado na rede".
- `zabbix` (`/api/zabbix`, `services/zabbix.py`, `pages/MonitoramentoPage.tsx`, `features/monitoramento/`): rede, servidores e falhas lidos do Zabbix (conferido com a versão 8.0), só para Gestor e Técnico.
  - **Só leitura:** o serviço chama apenas métodos `*.get`, e nada do Zabbix é gravado no banco. A leitura vale 30 s; até 2 minutos ela ainda é entregue na hora e uma nova é feita por trás. O token nunca sai do servidor. Sem `ZABBIX_URL` e `ZABBIX_TOKEN`, a tela avisa que não está configurada e o resto do painel segue normal.
  - O tipo e o local de cada equipamento vêm do grupo dele no Zabbix (`PCs/JUAZEIRO` → tipo "PCs", local "JUAZEIRO"). Equipamento novo aparece sozinho, desde que esteja num grupo assim.
  - "No ar" vem do ping (links, firewalls, câmeras, APs) ou do agente (computadores). Ping com mais de 15 minutos conta como "Sem dados". Computador fora aparece como "Desligado", sem alarme.
  - "Segurança" são os problemas com a marca `scope=security` dos modelos oficiais do Zabbix (antivírus, firewall do Windows, atualizações).
  - Defender desligado com outro antivírus rodando (Bitdefender, Kaspersky, McAfee: `SERVICOS_ANTIVIRUS`) não conta como falha; o problema continua na lista, com a explicação. Antivírus novo na empresa precisa entrar nessa lista. A busca do antivírus só olha as máquinas com aviso do Defender: em todas, a leitura passava do tempo limite. Em 24/12/2026 esse alerta estava desligado no Zabbix; a regra vale se ele for religado.
  - **Ligação com o cadastro:** pelo campo Host do equipamento (sem domínio e sem diferença de caixa) e, sem Host, pelo IP (impressoras, access points). Nome ou IP repetido não vira palpite: fica sem ligação. A aba "Zabbix" do equipamento usa `GET /api/zabbix/itens/{id}`.
  - **Visão geral** (aba padrão): mapa unidade × tipo, o que está fora do ar, links nas últimas 24 horas (`GET /api/zabbix/links`) e uso de processador, memória e disco dos servidores (`GET /api/zabbix/servidores`, `services/zabbix_servidores.py`).
  - **Gráficos** (`services/zabbix_graficos.py`, `AbaGraficos.tsx`): `GET /api/zabbix/graficos?grupo=servidores|links&periodo=1h|6h|24h|7d|30d`, e `GET /api/zabbix/itens/{id}/graficos` na aba "Zabbix" do equipamento. Até 24 horas usa as leituras (`history`); 7 e 30 dias, as médias por hora (`trend`). A leitura fica guardada por meio ponto do gráfico (de 1 a 10 minutos).
  - **Quem mais caiu** (`GET /api/zabbix/quedas?dias=1..30`): quantas vezes e por quanto tempo cada equipamento ficou sem responder ao ping. Aparece nos Gráficos e no Painel.
  - **Problemas por causa** (`features/monitoramento/problemas.ts`): traduz e agrupa os nomes do Zabbix; computador desligado e serviço parado ficam em "Rotina".
  - **Segurança dos PCs** (`services/zabbix_maquinas.py`, `GET /api/zabbix/maquinas`): antivírus, atualizações, BitLocker, Windows e disco, relidos a cada 10 minutos (a leitura de todas as máquinas leva vários segundos). O Zabbix só devolve valores das últimas 24 horas; sem leitura, a tela não afirma nada.
  - **Conferência** (`GET /api/zabbix/conferencia`): o que está na rede e não no cadastro, o contrário, e a mesma máquina cadastrada duas vezes. Compara só os tipos que têm Host ou IP no cadastro (`TIPOS_CONFERIDOS`: notebook, desktop, impressora, access point). O botão **Cadastrar** abre o cadastro já preenchido com o que o Zabbix sabe, pelo mesmo caminho do coletor (`features/coletor/estadoColetor.ts`).
  - **Links de internet** (`services/zabbix_links.py`, `links.ts`): vêm primeiro no Painel e na Visão geral (cartões, `CartoesLinks.tsx`), em Sites e links e nos Gráficos (`GradeLinks.tsx`), com o de mais queda na frente. O nome do link no Zabbix segue `Internet - UNIDADE - IP`; é dele que sai a unidade.
    - O botão **Histórico** (`BotaoHistoricoLink.tsx`, `GET /api/zabbix/links/{id}/historico?periodo=1h|6h|24h|3d|7d`) mostra disponibilidade, perda, latência média, menor e maior, o gráfico de média e pico e cada queda do período. Tudo sai das leituras de cada minuto, que o Zabbix guarda por 31 dias.
    - Operadora, contato e endereço do roteador são cadastrados por Gestor e Técnico (`PUT /api/zabbix/links/{id}`, tabela `links_internet`), porque o Zabbix não tem esses dados. Sem endereço, o botão Abrir usa o IP do link.
    - **Tirar da lista** (`PUT` e `DELETE /api/zabbix/links/{id}/fora-da-lista`, tabela `links_fora_da_lista`): o link some das telas, das quedas e dos alertas, mas continua no Zabbix. O filtro fica em `zabbix.resumo()`; `zabbix.leitura()` é a leitura completa. Para trazer de volta, use o botão em Sites e links.
  - Os níveis de falha (tabela `niveis_falha`, só o Gestor altera) dão nome, cor e orientação às gravidades 0 a 5 do Zabbix.

- `alertas` (`/api/alertas`, `services/alertas.py`, `features/alertas/`, aba "Alertas" do Monitoramento): limites cadastrados pelo Gestor e os alertas que eles geram, só para Gestor e Técnico.
  - Medidas: processador, memória, disco (o mais cheio), servidor fora, internet fora, internet lenta, site fora, site lento, certificado e domínio perto de vencer (aqui o valor é quantos dias antes), falta de energia e Zabbix sem resposta. As de site são conferidas mesmo sem o Zabbix. Cada limite tem valor, tempo mínimo, gravidade, e-mail e chamado automático. O limite de um equipamento (ou unidade) vale **no lugar** do geral; desligado, silencia só aquele.
  - Passou do limite: abre uma linha em `alertas` com `ativo_em` nulo; completou o tempo, vira alerta. Pico curto é apagado. **Sem leitura nada muda** (não saber não é estar bem). Mais de 5 minutos sem conferir recomeça a contagem de quem ainda não era alerta.
  - **Falta de energia é dedução:** o nobreak só responde ao ping (sem dado de bateria no Zabbix). Avisa quando a porcentagem cadastrada dos equipamentos fixos da unidade (sem PCs, links e máquinas virtuais; mínimo de 3) para de responder junto, e diz se a internet da unidade também caiu. Com SNMP no nobreak dá para medir de verdade.
  - E-mail: uma mensagem para tudo que começou e outra para tudo que terminou; o que falhou é tentado no minuto seguinte. Chamado automático: um por problema enquanto ele estiver aberto; a repetição vira comentário.
  - Sininho no topo (`SinoAlertas`), primeiro lugar em "Precisa de atenção" e linha de limite nos gráficos e medidores.

- **Tela para TV** (`/tv`, `pages/TvPage.tsx`): o que parou, links, sites e chamados em letras grandes, sem menu, para deixar aberta na sala da TI. Usa a mesma lista de "Precisa de atenção" do Painel (`features/painel/useAtencao.ts`). Só diz "Tudo no ar" com leitura completa e recente.
- `copias` (`/api/copias`, `services/copia_seguranca.py`, `pages/CopiasPage.tsx`): cópia diária do banco e dos arquivos num `.zip`, só para o Gestor.
  - Sai às `COPIA_HORA`, ficam as `COPIA_MANTER` últimas no servidor e, com `COPIA_S3_BUCKET`, uma fora dele. Sem lugar externo, a tela e o Painel avisam: se o servidor se perder, as cópias vão junto.
  - Uma trava no banco (`GET_LOCK`) mostra se alguém ainda está copiando; cópia interrompida é encerrada sozinha.
  - O arquivo tem dados pessoais: o bucket precisa ser privado, e baixar fica na auditoria.
  - Para voltar uma cópia: `python -m scripts.restaurar_copia <arquivo>`, a partir de `backend/`. Ele recusa um banco que já tem dados, a menos que receba a opção de substituir.

### Tarefas agendadas (`app/jobs.py`, `services/scheduler.py`)
Um tique a cada 60 s, e cada job roda sob `GET_LOCK` (são 2 workers). Os jobs são:
- `sincronizar_colaboradores` (a cada `COLABORADORES_SYNC_MINUTOS` na fonte API; diário, em `COLABORADORES_SYNC_HORA`, na fonte Postgres);
- `limpar_coletas` (diário, 03:30) e `limpar_sessoes` (diário, 03:40: sessões encerradas que já venceram);
- `visitar_sites` (a cada minuto);
- `avaliar_alertas` (a cada minuto);
- `prazos_chamados` (a cada 5 minutos);
- `conferir_dominios` (a cada hora; cada domínio, uma vez por dia);
- `copia_de_seguranca` (diário, em `COPIA_HORA`);
- `termos_envios_agendados` e `termos_consulta_revsign` (só com o RevSign ligado).

`SCHEDULER_ENABLED=false` desliga todos; `SCHEDULER_JOBS_DESLIGADOS` desliga só os citados.

---

## 5. Banco de dados e migrações

- Arquivos em `backend/migrations/`: `NNNN_descricao.sql` e o par **obrigatório** `NNNN_descricao.down.sql`.
- Rodam sozinhas na subida da API, sob trava, e também por `python -m scripts.migrate [aplicar|pendentes|reverter]` a partir de `backend/`.
- Regras:
  - somente mudanças aditivas;
  - `IF NOT EXISTS` / `IF EXISTS`, porque a migração precisa poder ser reaplicada;
  - `CREATE TABLE` **sem** charset ou collation, para herdar o padrão do banco;
  - cada comando termina com `;` no fim da linha;
  - para alterar uma coluna condicionalmente, use o padrão `information_schema` + `PREPARE`, como em `0900_usuarios_email_login.sql`.
- Faixas já usadas: 0001–0899 (fases 0 a 8), 0900 (login por e-mail), 1000 (coletor), 1100 (câmeras), 1200 (monitoramento), 1300 a 1302 (sites), 1400 (sistemas), 1500 (datas do RH), 1600 a 1602 (chamados), 1700 a 1702 (alertas), 1800 e 1801 (links de internet), 1900 (cópias de segurança). **Use o próximo número livre de uma faixa nova (ex.: 2000) para cada funcionalidade nova.** Detalhes em `backend/migrations/README.md`.
- A API sobe mesmo se uma migração falhar; o erro só vai para o log. Por isso, depois de todo deploy, confira `python -m scripts.migrate pendentes` → "nenhuma".

---

## 6. Rodar e testar

### Backend
```bash
cd backend
cp .env.example .env        # preencha com valores de DESENVOLVIMENTO, nunca os de produção
pip install -r requirements-dev.txt
uvicorn app.main:app --reload --port 8000      # docs em http://localhost:8000/api/docs
```

**Testes:** `pytest` contra um MySQL de teste descartável. Veja `docs/TESTES.md`.
```bash
docker compose -f docker-compose.test.yml up -d          # MySQL 8 em 127.0.0.1:3307, dados em memória
export TEST_DB_HOST=127.0.0.1 TEST_DB_PORT=3307 TEST_DB_NAME=stock_sys_test \
       TEST_DB_USER=stock_test TEST_DB_PASSWORD=stock_test_pw \
       JWT_SECRET=teste-jwt-secret-com-mais-de-32-caracteres
cd backend && python -m pytest -m "not mudanca_esperada"
docker compose -f docker-compose.test.yml down -v       # ao terminar
```
- Sem `TEST_DB_HOST`/`TEST_DB_NAME`, os testes de integração são **pulados**. Só os marcados `unit` rodam (`python -m pytest -m unit`).
- Os testes da conversão para PDF precisam do LibreOffice (`soffice`) e do `pdftotext` (poppler). Sem eles, esses testes são pulados.
- Os testes que leem a base de RH usam um Postgres temporário (`COLAB_TEST_PG_ADMIN_URL`); sem ele, são pulados.
- Fixtures úteis em `backend/tests/conftest.py`: `client`, `client_gestor`, `client_tecnico`, `client_aprendiz`, `criar_item`, `criar_usuario`, `executar_sql`. O banco é zerado entre testes.
- Ambiente sem Docker (ex.: Codex na nuvem): instale um MySQL 8 no script de setup, crie o banco e o usuário de teste e exporte as variáveis acima. Se não for possível, rode pelo menos `-m unit` e diga no PR que a integração ficou para o CI.

### Frontend
```bash
cd frontend
npm ci
npm run dev                 # http://localhost:5173, proxy /api → localhost:8000
npx tsc --noEmit && npm run test:run && npm run build   # o mesmo que o CI roda
```
O MSW simula todas as chamadas: rota sem handler é erro de teste. Use os helpers de `src/test/`.

---

## 7. Produção (só para entender; quem publica é o responsável)

- **Onde roda:** VPS com **EasyPanel** (Docker Swarm), projeto `agente_revalle`, serviços `stock-sys-backend` e `stock-sys-frontend`. O EasyPanel publica a partir da **`main`** do GitHub quando o responsável clica em Deploy.
- **Serviços que o backend usa** (pela rede interna do EasyPanel):
  - MySQL `agente_revalle_mysql`, banco `stock_sys_db`, usuário próprio do sistema;
  - Postgres de RH `agente_revalle_postgres`, com usuário de leitura;
  - RevSign `agente_revalle_revsign`, em https://assinatura.revalle.com.br.
- A porta do MySQL está fechada para a internet.
- **Usuário do container:** o backend começa como root só para acertar o dono da pasta de arquivos (`backend/entrada.sh`) e roda como `app`. Se a pasta não deixar trocar o dono, ele continua como root e avisa no log.
- **Câmeras:** a VPS tem o túnel WireGuard `wg-cpd` (serviço `wg-quick@wg-cpd`, porta UDP 51820) até o computador do CPD. O backend usa `GO2RTC_URL=http://100.70.0.2:1984`, `GO2RTC_USUARIO` e `GO2RTC_SENHA`. Sem `GO2RTC_URL`, a tela de câmeras mostra que não está configurada.
- **Zabbix:** fica na rede da empresa (o endereço fica só em `ZABBIX_URL`). A VPS só o alcança se houver rota até lá, por exemplo pelo mesmo túnel das câmeras; **essa rota ainda não foi criada**. Use em `ZABBIX_TOKEN` o token de um usuário só de leitura.
- **Variáveis:** lista completa e comentada em `backend/.env.example` e na tabela do `README.md`. Novas variáveis precisam de valor padrão seguro, para o sistema não parar de subir quando faltarem.
- **Lista de rotas da API** (`/api/docs`): só abre fora de produção (`ENVIRONMENT`).
- **E-mail:** SMTP `mail.revalle.com.br:465`, conta `naoresponda@revalle.com.br`.
- **Depois de um deploy:** `python -m scripts.migrate pendentes` dentro do container do backend precisa responder "nenhuma".
- **Antes de migração arriscada:** o responsável faz backup do banco. Se a sua mudança tem migração que reconstrói tabela ou mexe em dados, diga isso no PR.

---

## 8. Convenções de código

- **Backend:**
  - um router, um manager em `app/db/` e schemas próprios por módulo;
  - validação de domínio nos schemas Pydantic (erro 422);
  - SQL sempre parametrizado, nunca com f-string de valor;
  - grave auditoria em toda escrita;
  - horários: o container roda com `TZ=America/Sao_Paulo`; os módulos antigos e os termos gravam horário de Brasília, e algumas tabelas novas (coletas, códigos de e-mail) gravam UTC. Siga o que o módulo que você está mexendo já usa e deixe isso claro no nome ou no comentário da coluna;
  - não logue segredos, tokens, senhas nem dados pessoais completos (CPF mascarado).
- **Frontend:**
  - telas em `pages/`, partes de módulo em `features/<modulo>/`, chamadas em `api/<modulo>.ts` com React Query;
  - tela nova entra no `App.tsx` por `telaSobDemanda(() => import(...))`: cada tela é baixada só quando aberta;
  - área com rolagem lateral leva `relative overflow-x-auto` (há teste);
  - use os componentes existentes: `Button` com `loading`, `StatusPill`, `Pagination`, `PageHeader`, `ErrorState`;
  - o menu é por área, uma aberta por vez (`components/layout/navigation.ts`); as ações ficam no botão "Novo" e na busca (Ctrl+K);
  - consulta que alimenta lista ou seletor sem aviso próprio de erro leva `meta: { avisarFalha: true }`: o `AvisoDeFalha` avisa no topo da tela;
  - nomes de unidade e revenda em CAIXA ALTA na exibição (`upper()`).
- **Textos:** em português, curtos e claros. Erros dizem o que fazer ("Cadastre o e-mail desta conta primeiro.").
- **Segurança:**
  - rotas públicas (sem login) precisam de limite de requisições, limite de tamanho e respostas que não revelem se um código ou usuário existe;
  - toda entrada vinda de fora (webhook, coletor, RH) é dado não confiável.

---

## 9. Pendências e ideias conhecidas

- **Coletor:** testar o comando do Win+R numa máquina real da empresa (usuário sem administrador, notebook na dock, VPN, AnyDesk ausente). Ajustar se o Windows ou o antivírus bloquearem.
- **RevSign:** para ligar, é preciso:
  1. criar a caixa `patrimonio@revalle.com.br`;
  2. criar a conta remetente no RevSign com esse e-mail;
  3. configurar as variáveis dos dois lados (README, seção RevSign);
  4. fazer um termo de teste.
  
  A chave e o segredo ficam com o responsável.
- **Agente das máquinas** (programas instalados, instalação à distância, acesso remoto): recomendação em `docs/superpowers/specs/2026-12-24-agente-das-maquinas.md`, à espera de aprovação. Por enquanto, a ficha do equipamento abre o AnyDesk pelo número cadastrado (`BotaoAnydesk`).
- **Fora de escopo até agora** (cartão "Patrimônio – Ajustes e melhorias" no Trello): gestão de telefonia (MDM), envio de termo por WhatsApp, travar o equipamento até a assinatura, restrição de visão por unidade, revisão periódica de acessos pelo superior.
- O histórico das decisões de cada entrega está em `docs/superpowers/specs/` (desenho) e `docs/superpowers/plans/` (plano). Leia o da área que for mexer.
