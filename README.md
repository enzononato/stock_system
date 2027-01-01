# Controle de Estoque Revalle — Sistema Web

Aplicação web de controle de estoque de TI da Revalle: **FastAPI** (backend) +
**React** (frontend), substituindo o antigo sistema desktop em Tkinter. O
banco MySQL existente é reaproveitado sem alterações de schema.

---

## Estrutura

```
/
├── backend/           ← API FastAPI (Python)
│   ├── app/            ← Código da aplicação
│   ├── modelos/         ← Modelos .docx dos termos (versionados no git)
│   └── requirements*.txt
├── frontend/          ← SPA React (TypeScript + Vite + Shadcn/ui)
├── docs/              ← Documentação complementar
│   └── REMOCAO_HISTORICO_GIT.md
└── docker-compose.yml
```

---

## Como Rodar (Desenvolvimento Local)

### Backend

```bash
cd backend

# Crie o .env a partir do exemplo e preencha os valores reais
cp .env.example .env
# Edite o .env — cada variável está documentada com um comentário no próprio
# arquivo. DB_HOST, DB_USER, DB_PASSWORD, DB_NAME e JWT_SECRET são
# obrigatórios: o backend recusa subir sem eles (mensagem de erro clara).

# Instale as dependências (recomenda-se virtualenv)
pip install -r requirements.txt
# Para rodar testes, use o arquivo de dependências de desenvolvimento:
# pip install -r requirements-dev.txt

# Inicie o servidor
uvicorn app.main:app --reload --host 0.0.0.0 --port 8000
```

Os modelos de termo (.docx) já estão versionados em `backend/modelos/` — não é
necessário copiá-los de nenhum outro lugar.

A documentação automática da API estará em: **http://localhost:8000/api/docs**

### Frontend

```bash
cd frontend

# Instale as dependências
npm install

# Inicie o servidor de desenvolvimento (proxy /api/ → localhost:8000)
npm run dev
```

Acesse: **http://localhost:5173**

---

## Deploy em Produção (Internet)

### Pré-requisitos
- Servidor Linux com Docker + Docker Compose
- Domínio apontando para o IP do servidor

### Passo a passo

**1. Clone o repositório no servidor**
```bash
git clone <seu-repo> /opt/revalle
cd /opt/revalle
```

**2. Configure o backend**
```bash
cp backend/.env.example backend/.env
nano backend/.env
```

Preencha pelo menos:
```env
DB_HOST=<endereço do seu servidor MySQL>
DB_USER=<usuário>
DB_PASSWORD=<senha>
DB_NAME=<banco>

# Gere com: python -c "import secrets; print(secrets.token_urlsafe(48))"
JWT_SECRET=<chave-aleatória-de-32+-caracteres>

ENVIRONMENT=production

# Para produção, prefira S3 em vez de storage local
STORAGE_BACKEND=s3
S3_BUCKET=<seu-bucket>
AWS_ACCESS_KEY_ID=<sua-key>
AWS_SECRET_ACCESS_KEY=<seu-secret>

# Domínio do frontend
CORS_ORIGINS=https://estoque.revalle.com.br
```

> Veja `backend/.env.example` para a lista completa de variáveis (pool de
> conexões do banco, rate limiting do login, paginação, cookies etc.) — cada
> uma está documentada com um comentário no próprio arquivo.

**3. Suba os containers**
```bash
docker compose up -d --build
```

O backend não publica porta no host (`expose`, não `ports`): só é acessível
através do proxy reverso do Nginx no serviço `frontend`.

**4. Configure HTTPS com Caddy (recomendado — TLS automático)**

Instale Caddy no servidor:
```bash
apt install -y debian-keyring debian-archive-keyring apt-transport-https
curl -1sLf 'https://dl.cloudsmith.io/public/caddy/stable/gpg.key' | gpg --dearmor -o /usr/share/keyrings/caddy-stable-archive-keyring.gpg
curl -1sLf 'https://dl.cloudsmith.io/public/caddy/stable/debian.deb.txt' | tee /etc/apt/sources.list.d/caddy-stable.list
apt update && apt install caddy
```

Crie `/etc/caddy/Caddyfile`:
```
estoque.revalle.com.br {
    reverse_proxy localhost:80
}
```

```bash
systemctl enable --now caddy
```

---

## Variáveis de ambiente novas

Acrescentadas nesta rodada de melhorias. A lista completa, com comentários, está em
`backend/.env.example`; aqui fica o resumo do que cada uma faz. Nenhum valor real de
segredo vai para o repositório: senhas, tokens e chaves só existem no `.env` do servidor.

| Variável | Para que serve |
|----------|----------------|
| `APP_PUBLIC_URL` | URL pública do frontend (ex.: `https://patrimonio.revalle.com.br`, sem `/` no fim). Monta os links dos e-mails (redefinição de senha, termos) **e é a base do QR code das etiquetas** (`APP_PUBLIC_URL/e/{id}`): com valor errado, as etiquetas impressas apontam para lugar nenhum e precisam ser reimpressas. |
| `MAIL_BACKEND` | `smtp` envia de verdade; `memory` só guarda em memória (testes). |
| `SMTP_HOST`, `SMTP_PORT` | Servidor de e-mail (`mail.revalle.com.br`, porta `465`, SSL implícito). |
| `SMTP_USER`, `SMTP_PASS`, `SMTP_FROM` | Conta que envia os e-mails; a senha só vai no `.env` do servidor. `SMTP_FROM` vazio usa `SMTP_USER`. |
| `SMTP_VERIFY_TLS` | Verifica o certificado do servidor SMTP (padrão `true`; só desligue se o certificado não bater com o nome do host). |
| `COLABORADORES_DATABASE_URL` | Conexão (somente leitura) com o Postgres da base de RH. Use um usuário de leitura. |
| `COLABORADORES_TABLE`, `COLABORADORES_SCHEMA` | Tabela e schema dos colaboradores na base de RH. |
| `COLABORADORES_COLUMNS` | Mapeamento opcional de colunas; vazio usa o padrão. |
| `COLABORADORES_SYNC_HORA` | Horário (`HH:MM`) da sincronização diária de colaboradores (só na fonte `postgres`). |
| `COLABORADORES_FONTE` | `api` (Tangerino + Sólides) ou `postgres` (base de RH). Vazio = `api` se `TANGERINO_TOKEN` estiver preenchido, senão `postgres`. |
| `TANGERINO_TOKEN` | Token da API do Tangerino (segredo), enviado em `Authorization` sem `Bearer`. |
| `SOLIDES_TOKEN` | Token da API da Sólides (segredo), enviado como `Token token=<valor>`. Dá o setor (departamento) de cada pessoa. |
| `TANGERINO_EMPLOYER_BASE` | Base da API do Tangerino (padrão `https://employer.tangerino.com.br`). |
| `SOLIDES_BASE` | Base da API da Sólides (padrão `https://app.solides.com/pt-BR/api/v1`). |
| `COLABORADORES_SYNC_MINUTOS` | Intervalo da sincronização pela API, em minutos (padrão `15`). |
| `COLABORADORES_QUEDA_MAXIMA` | Proteção de queda: se a API devolver menos ativos que o esperado por mais que essa fração (padrão `0.2` = 20%), a sincronização é cancelada e ninguém é desligado. |
| `COLABORADORES_DESLIGAMENTO_DIAS` | Janela, em dias, dos desligamentos que abrem evento automático (padrão `30`). |
| `COLETOR_RATE_LIMIT` | Limite por IP das rotas públicas do coletor de dados da máquina (padrão `30/minute`). |
| `COLETOR_VALIDADE_MINUTOS` | Minutos de validade do código do coletor (padrão `15`); cada código aceita um único envio. |
| `SCHEDULER_ENABLED` | `False` desliga o agendador de tarefas (sincronização, envio agendado de termos, consulta ao RevSign, alertas). |
| `SCHEDULER_JOBS_DESLIGADOS` | Nomes de tarefas que não devem rodar neste servidor, separados por vírgula (ex.: `visitar_sites`). Vazio = todas rodam. |
| `TOTP_ENCRYPTION_KEY` | Chave Fernet que cifra o segredo do 2FA no banco. Gere com `python -c "from cryptography.fernet import Fernet; print(Fernet.generate_key().decode())"`. **Vazia = 2FA desligado.** Trocar a chave invalida os autenticadores já cadastrados. Com a chave definida, todo Gestor é levado a cadastrar o 2FA no primeiro login. |
| `LOGIN_EMAIL_DOMINIO` | Domínio dos e-mails aceitos no login (padrão `revalle.com.br`). Só entra quem tem e-mail `@` desse domínio; contas antigas confirmam o e-mail no próximo login. |
| `REVSIGN_ENABLED` | Padrão `False`: a integração com o RevSign fica desligada, e os termos seguem o fluxo manual (baixar, assinar, anexar o PDF). Com `True`, o termo é convertido em PDF e enviado ao RevSign; se faltar CPF válido ou e-mail do colaborador, ou se a conversão ou o envio falharem, o termo cai em assinatura manual com o motivo na tela. |
| `REVSIGN_BASE_URL` | Base completa da API de contrato do RevSign, sem `/` no fim. Internamente: `http://agente_revalle_revsign:3000/api/revalle/patrimonio/v1`. |
| `REVSIGN_API_TOKEN` | Chave da API (segredo). É o valor de `NEXT_PRIVATE_REVALLE_PATRIMONIO_API_KEY` no RevSign. |
| `REVSIGN_WEBHOOK_SECRET` | Segredo que valida os webhooks recebidos (segredo). É o valor de `NEXT_PRIVATE_REVALLE_PATRIMONIO_WEBHOOK_SECRET` no RevSign. |
| `GO2RTC_URL` | Endereço do go2rtc no computador do CPD, alcançado pelo túnel WireGuard da VPS (em produção: `http://100.70.0.2:1984`). **Vazio = tela de câmeras desligada.** |
| `GO2RTC_USUARIO` | Usuário da ponte das câmeras (padrão `patrimonio`). |
| `GO2RTC_SENHA` | Senha da ponte (segredo), mostrada pelo `instalar-ponte.bat` no computador do CPD. |
| `ZABBIX_URL` | Endereço do Zabbix que abre no navegador, sem `/api_jsonrpc.php`. **Vazio = monitoramento desligado.** |
| `ZABBIX_TOKEN` | Token de API do Zabbix (segredo). Use um usuário só de leitura. |
| `ZABBIX_VERIFY_TLS` | Verifica o certificado quando o endereço é `https` (padrão `true`). |
| `SITES_PROXY` | Proxy por onde saem as visitas aos sites acompanhados. Vazio (padrão) = saída direta. Com usuário e senha no endereço, é segredo. |
| `CHAMADOS_PORTAL_ENABLED` | `True` liga o portal em que o colaborador abre o próprio chamado (`APP_PUBLIC_URL/ajuda`). Padrão `False`. Precisa do SMTP, porque a entrada é por um código enviado ao e-mail da ficha. |
| `PORTAL_RATE_LIMIT` | Limite por IP das rotas públicas do portal (padrão `60/minute`; a empresa inteira costuma sair pelo mesmo IP). |
| `COPIA_HORA`, `COPIA_MANTER` | Horário da cópia de segurança diária (padrão `02:30`) e quantas ficam no servidor (padrão `7`). |
| `COPIA_PASTA` | Pasta das cópias. Vazio = `copias` dentro da pasta de arquivos do sistema. |
| `COPIA_S3_BUCKET`, `COPIA_S3_ENDERECO`, `COPIA_S3_REGIAO`, `COPIA_S3_CHAVE`, `COPIA_S3_SEGREDO` | Lugar fora do servidor para guardar as cópias (S3 ou compatível). O bucket precisa ser privado. Chave e segredo só no `.env` do servidor. |
| `ALERTA_GARANTIA_DIAS` | Garantia que vence em até N dias entra nos alertas do painel (padrão `30`). |
| `ALERTA_TERMO_PENDENTE_DIAS` | Termo sem assinatura há mais de N dias (padrão `3`). |
| `ALERTA_DEVOLUCAO_PENDENTE_DIAS` | Devolução pendente há mais de N dias (padrão `7`). |
| `ALERTA_MANUTENCAO_DIAS` | Manutenção parada há mais de N dias (padrão `15`). |

**RevSign (assinatura eletrônica):**

- **Webhook:** cadastre no RevSign a URL `http://agente_revalle_stock-sys-backend:8000/api/integrations/revsign/webhook` (rede interna do EasyPanel; fora dela, `<APP_PUBLIC_URL>/api/integrations/revsign/webhook`), com o mesmo segredo de `REVSIGN_WEBHOOK_SECRET`.
- **Modelos de termo:** cada `.docx` em `backend/modelos` traz o marcador `{{assinatura}}` (fonte branca, não aparece na impressão). O RevSign o procura no PDF para posicionar o campo de assinatura. Se um modelo for substituído, rode `python scripts/marcar_assinatura.py` a partir de `backend/` para marcá-lo de novo.
- **PDF:** a API só aceita PDF, então a imagem do backend inclui o LibreOffice (conversão do termo `.docx`). Depois de atualizar o `Dockerfile`, refaça o build da imagem.

### Colaboradores pela API (Tangerino e Sólides)

Com `TANGERINO_TOKEN` preenchido (e `COLABORADORES_FONTE` vazio ou `api`), os colaboradores vêm direto
das APIs do Tangerino (cadastro, cargo, filial, admissão e demissão) e da Sólides (setor), e a
sincronização roda a cada `COLABORADORES_SYNC_MINUTOS` minutos. Sem o token, continua a base de RH
(Postgres), como antes.

- **Gestor:** não vem da API. O Tangerino devolve o último gestor cadastrado, que não é
  necessariamente o atual; por isso a sincronização pela API não toca no superior imediato.
  Preencha-o à mão. Matrícula, telefone e e-mail que a API não traz também não são apagados.
- **Desligamento:** a data de demissão no futuro só vale a partir desse dia. O evento de
  desligamento abre sozinho só para quem foi desligado nos últimos 30 dias
  (`COLABORADORES_DESLIGAMENTO_DIAS`) **e** está com equipamento ou acesso ativo; quem já tem
  evento aberto não ganha outro. Se o evento não abrir numa execução (falha, ou a pessoa ainda
  tinha outro evento aberto, como uma admissão), a sincronização seguinte tenta de novo; um evento
  de desligamento aberto depois da demissão, mesmo cancelado por um técnico, não é reaberto.
  Enquanto houver acesso a desativar, o painel mostra o alerta "Acessos a desativar de
  desligado" (sem e-mail).
- **Proteção de queda (20%):** se a API devolver bem menos ativos que o esperado, ou uma página
  vier faltando, dar timeout ou o token for recusado, a sincronização é cancelada e nada é
  gravado nem desligado.
- **Deploy:** (1) defina `TANGERINO_TOKEN` e `SOLIDES_TOKEN` no `.env` do servidor; (2) em
  Unidades, o "Nome na base de RH" aceita mais de um nome, separados por `;`. Na unidade
  **Revalle Ribeira**, acrescente `; Revalle Ribeira do Pombal` ao Nome na base de RH que já existe
  (ex.: `RV-RP; Revalle Ribeira do Pombal`); na **Revalle Bonfim**, acrescente
  `; Revalle Senhor do Bonfim`; (3) reinicie o backend.
- **Depois da troca de fonte:** a API não tem "afastado", então quem estava afastado passa a
  aparecer como ativo. A primeira execução atualiza nome, cargo e e-mail de cerca de 1.260
  cadastros, numa única linha grande de auditoria (`colaborador` / `sincronizar`).

Os alertas do painel são calculados na hora, a cada consulta; mudar um `ALERTA_*` no `.env`
vale depois de reiniciar o backend e não grava nada no banco.

---

## Deploy no EasyPanel

- **Rede**: o container do backend precisa estar na mesma rede do EasyPanel em que o host
  `agente_revalle_postgres` resolve (base de RH, somente leitura). Use um usuário de leitura
  em `COLABORADORES_DATABASE_URL`.
- **HTTPS**: a leitura de QR code com a câmera do celular (inventário) exige HTTPS. O proxy com TLS
  já atende; confira antes de usar no celular.
- **E-mail**: SMTP `mail.revalle.com.br:465`, com a senha (`SMTP_PASS`) só no `.env` do servidor.
- **Fuso horário**: o `docker-compose.yml` define `TZ=America/Sao_Paulo` no serviço do backend.
  A partir deste deploy, os registros gravados com o relógio do servidor (por exemplo
  `history.data_operacao`, escrito com `datetime.now()`) passam a ficar em horário de Brasília;
  antes, dentro do container, eram gravados em UTC. Os termos de responsabilidade já gravavam em
  horário de Brasília. Registros antigos não são alterados: os anteriores ao deploy continuam como
  foram gravados (UTC). **Se o backend for publicado fora deste compose (por exemplo, direto no
  EasyPanel), defina `TZ=America/Sao_Paulo` nas variáveis de ambiente do serviço.** Sem isso,
  a linha do tempo pode mostrar eventos de termo com 3 horas de diferença em relação aos demais.

---

## Migrações

As migrações do banco rodam sozinhas na subida do backend (com trava, para os 2 workers não
migrarem ao mesmo tempo) e também por linha de comando, de dentro do container:

```bash
docker compose exec backend python -m scripts.migrate pendentes   # lista o que falta aplicar
docker compose exec backend python -m scripts.migrate             # aplica as pendentes
docker compose exec backend python -m scripts.migrate reverter    # reverte a última aplicada
```

As convenções (nomes, faixas por fase, pares `.sql`/`.down.sql`) estão em
`backend/migrations/README.md`.

---

## 2FA: Gestor sem acesso

Se um Gestor perdeu o autenticador e os códigos de recuperação, outro administrador com acesso
ao servidor zera o 2FA dele. O comando grava a ação na auditoria:

```bash
docker compose exec backend python -m scripts.reset_2fa <usuario>
```

No próximo login o Gestor cadastra um autenticador novo.

---

## Antes de publicar (checklist)

- [ ] **1. Backup completo do MySQL**: `mysqldump --single-transaction --routines <banco> > backup.sql`.
- [ ] **2. Ensaio em uma cópia**: restaure o backup num banco separado, rode `python -m scripts.migrate`
  apontando para a cópia e confira o sistema nela antes de tocar na produção.
- [ ] **3. Conferir o ENUM de status**: em produção, `SHOW CREATE TABLE items` deve mostrar a coluna
  `status` como `enum('Disponível','Indisponível','Pendente','Pendente Devolução') DEFAULT 'Disponível'`.
  A migração 0402 redefine a coluna com essa base mais `'Em Manutenção'`; se a definição for diferente
  (por exemplo `NOT NULL` ou outro padrão), ajuste a 0402 antes do deploy.
  Confira também collation e engine das tabelas:
  `SELECT @@collation_database, table_name, table_collation, engine FROM information_schema.tables WHERE table_schema = DATABASE();`
  — `engine` precisa ser `InnoDB` em `usuarios`, `items`, `history` e `unidades` (as tabelas novas têm
  chave estrangeira para elas; com MyISAM a migração falha). As tabelas novas são criadas com o padrão
  do banco (`@@collation_database`), como as antigas.
- [ ] **4. Janela de manutenção**: as migrações 0004 e 0401 adicionam colunas com chave estrangeira e
  reconstroem a tabela `items`, o que bloqueia escritas durante a cópia. Agende o horário.
- [ ] **5. Preencher o `.env`** com as variáveis novas (tabela acima) e conferir `TZ` se não for usar este compose.
  Confira com atenção o `APP_PUBLIC_URL`: é a base do QR code das etiquetas (`APP_PUBLIC_URL/e/{id}`).
  Antes de imprimir etiquetas em lote, imprima uma, leia o QR com o celular e confirme que abre o equipamento.
- [ ] **6. Confirmar a rede do EasyPanel** (host `agente_revalle_postgres`) e o HTTPS.
- [ ] **7. Depois da subida (OBRIGATÓRIO)**: rode `python -m scripts.migrate pendentes` e confirme que
  responde "nenhuma". A API sobe mesmo se uma migração falhar (o erro só vai para o log), então a
  tela abrir não prova que o banco está atualizado. Se houver pendente, leia o log, corrija e rode
  `python -m scripts.migrate` antes de liberar o uso. Depois sincronize os colaboradores pela tela e
  confira o painel inicial.

---

## Roles e Permissões

| Role | Acesso |
|------|--------|
| **Gestor** | Tudo o que o Técnico faz, mais: Baixa de ativos, Estorno de lançamentos, Usuários, Unidades, Auditoria, Cópias de segurança, Prazos dos chamados, Sistemas e Pacotes por função (acessos), sincronização manual de colaboradores |
| **Técnico** | Painel (indicadores e alertas), Estoque, Cadastrar/Editar, Periféricos, Vincular, Empréstimos, Devoluções, Termos, Histórico (e a aba Histórico do equipamento), Relatórios, Gráficos, Manutenções, Colaboradores, Chamados, Monitoramento, Sites, Câmeras, Locais, Etiquetas, Inventários, Linhas (com edição e relatório), Eventos de acesso |
| **Jovem Aprendiz** | Somente leitura: indicadores do Painel, Estoque (e o detalhe do equipamento, sem a aba Histórico), Gráficos e Linhas. Na lista de colaboradores recebe o CPF mascarado (`***.456.789-**`) e sem e-mail/telefone; não abre o cadastro de colaborador |

---

## Endpoints da API

Documentação interativa (Swagger): `http://localhost:8000/api/docs` (fechada quando `ENVIRONMENT=production`)

| Grupo | Base |
|-------|------|
| Autenticação | `/api/auth/` |
| Itens/Equipamentos | `/api/items/` |
| Periféricos | `/api/peripherals/` |
| Empréstimos | `/api/loans/` |
| Documentos | `/api/documents/` |
| Histórico | `/api/history/` |
| Relatórios | `/api/reports/` |
| Usuários | `/api/users/` |
| Constantes | `/api/constants/` |
| Painel: indicadores | `/api/painel/resumo` (todos os papéis) |
| Painel: alertas | `/api/painel/alertas` (Gestor e Técnico) |
| Sites acompanhados | `/api/sites`, `/api/sites/quedas`, `/api/sites/{id}/historico` (Gestor e Técnico) |
| Chamados | `/api/chamados` (Gestor e Técnico) |
| Prazos dos chamados | `/api/chamados/prazos` (Gestor e Técnico; só o Gestor altera) |
| Portal do colaborador | `/api/portal/*` (público, desligado por padrão; entrada por código no e-mail) |
| Cópias de segurança | `/api/copias` (Gestor) |
| Histórico do colaborador | `/api/colaboradores/{id}/historico` (Gestor e Técnico) |
| Zabbix (rede, links, servidores, gráficos, quedas, segurança dos PCs) | `/api/zabbix/*` (Gestor e Técnico; o Zabbix é só lido) |
| Histórico e operadora de um link de internet | `/api/zabbix/links/{id}/historico` e `/api/zabbix/links/{id}` (Gestor e Técnico) |
| Alertas da rede, limites e e-mails avisados | `/api/alertas/*` (Gestor e Técnico; só o Gestor altera) |
| Sistemas e acessos por função | `/api/acessos/*` |
| Exportações Excel/PDF | `/api/exportacoes/*` (`estoque`, `historico`, `manutencoes`, `linhas`, `termos-pendentes`; `relatorio-mensal` só Gestor) |

---

## Segurança

- **Nunca** commite o arquivo `backend/.env` — ele contém credenciais reais.
  Use `backend/.env.example` como modelo (já está no `.gitignore`).
- Este repositório **não publica usuário ou senha padrão**. O primeiro
  usuário Gestor deve ser criado diretamente no banco (veja "Schema herdado"
  abaixo), com hash bcrypt de uma senha própria — nunca em texto plano.
- Se alguma credencial (senha do banco, chave JWT, chave AWS) já foi
  commitada no histórico do git em algum momento — mesmo que depois removida
  do código —, trate-a como comprometida e **rotacione-a no servidor**.
  Trocar o valor no código não desfaz a exposição anterior. Veja
  `docs/REMOCAO_HISTORICO_GIT.md`.

---

## Schema herdado

A tabela `usuarios` é criada/reaproveitada pelo backend com o mesmo schema do
sistema desktop original, para não exigir migração do banco existente:

```sql
CREATE TABLE IF NOT EXISTS usuarios (
    id INT AUTO_INCREMENT PRIMARY KEY,
    username VARCHAR(100) UNIQUE NOT NULL,
    password VARCHAR(255) NOT NULL,
    role ENUM('Gestor', 'Técnico', 'Jovem Aprendiz') NOT NULL
)
```

`password` guarda sempre o hash bcrypt, nunca a senha em texto plano.
