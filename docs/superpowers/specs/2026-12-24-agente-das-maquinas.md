# Agente das máquinas: ver o que há em cada PC, instalar e acessar à distância

Pedido do responsável em 24/12/2026: um agente que capte o que está nas máquinas e um agente que instale e
remova programas, force atualizações do Windows e dê acesso remoto a qualquer PC ou servidor do domínio.
**Situação: recomendação. Nada foi instalado; depende da aprovação do responsável.**

## Recomendação

**Tactical RMM**, num servidor próprio **dentro da rede**, sem abrir para a internet. Um agente só faz as duas
coisas. O Zabbix continua com o monitoramento.

| Preciso de | Zabbix (já temos) | Tactical RMM |
|---|---|---|
| Saber se está no ar, disco, memória, alertas | Sim | Tem, mas não é preciso duplicar |
| Lista de programas instalados no Windows | Não de forma pronta | Sim |
| Usuário conectado na máquina | Só com script | Sim |
| Instalar, remover e atualizar programas | Não | Sim |
| Aprovar e forçar atualização do Windows | Não | Sim |
| Tela remota e terminal | Não | Sim (pelo MeshCentral, que vem junto) |

O agente do Zabbix até executa comandos, mas só os liberados um a um com `AllowKey`. Não é um instalador, e
liberar comandos nele enfraquece a segurança da ferramenta que hoje só lê.

### Alternativas descartadas

- **MeshCentral sozinho:** tela remota boa, sem gestão de programas e atualizações. É o plano B.
- **Action1:** resolve atualizações e é grátis até 200 máquinas, mas não é código aberto e fica na nuvem de terceiros.
  A Revalle tem mais de 200 computadores no Zabbix.
- **RustDesk Pro:** só acesso remoto.
- **GLPI / OCS Inventory:** repetiriam o cadastro que o Patrimônio já faz.
- **Wazuh:** é segurança, não gestão. A versão 5.0 acabou de sair; reavaliar depois.
- **ActivityWatch:** feito para uso pessoal.

## O que precisa

- Máquina virtual com Debian 13 ou Ubuntu 26.04; sugestão de 4 processadores, 8 GB de memória e 100 GB de disco.
  Não usar Docker nem EasyPanel: os autores não dão suporte.
- Três subdomínios, porta 443 e certificado validado por DNS.
- Licença: o uso interno é gratuito e o código é visível, mas não é permitido revender como serviço. O agente **assinado**
  (que o antivírus aceita melhor) exige patrocínio: a partir de US$ 55/mês, ou US$ 80/mês até 400 máquinas.

## Riscos e travas

Quem controla esse servidor controla todas as máquinas. Por isso:

1. Fora da internet, acesso só pela rede interna ou VPN, um login por técnico, com verificação em duas etapas.
2. Não passar do piloto enquanto a versão do MeshCentral embutida estiver atrasada: a correção urgente é a 1.3.1 (23/10/2026)
   e já existe a 1.3.3 (23/12/2026); o Tactical ainda usa a 1.3.1. Conferir antes de ampliar.
3. Instalar o agente **desliga a atualização automática do Windows**. A política de atualizações precisa estar pronta antes.
4. A chave de API do Tactical ignora a verificação em duas etapas. O Patrimônio deve abrir o endereço do acesso remoto
   (`/takecontrol/<id>`), e cada técnico entra com o próprio login.
5. No Patrimônio, só uma lista de ações prontas, com registro em auditoria. Nunca um campo de comando livre.
6. Servidores por último, e só para quem o responsável autorizar.

## O que as pessoas fazem nas máquinas

Pode: programas instalados, usuário conectado, atualizações, uso do equipamento e **ranking de sites por unidade**.
Não fazer: gravar teclado, capturar tela, ligar webcam ou ler conversas pessoais. Além da LGPD, o TST anulou em julho
de 2026 uma justa causa baseada em WhatsApp visto durante manutenção.

É preciso uma política interna assinada, aviso na tela durante o acesso remoto e prazo curto de guarda.

**Sites mais acessados e bloqueados** não vêm desse agente: vêm do registro do firewall ou do proxy, enviado para o Loki e
visto no Grafana, por domínio e unidade, sem nome de pessoa.

## Etapas

1. Política interna e servidor na rede, com backup e verificação em duas etapas.
2. Piloto de duas semanas em 2 ou 3 computadores da TI.
3. Conferir correções de segurança e o comportamento do antivírus.
4. Patrimônio: botão "Acessar" e lista de programas na ficha do equipamento.
5. 10 a 20 computadores e o catálogo de instalação.
6. Uma cidade por vez, pelo domínio (GPO). Servidores no fim.

Até lá, a ficha do equipamento já tem o botão **Acessar com AnyDesk**, que usa o número cadastrado.

## Perguntas em aberto

- Onde criar a máquina virtual, e quem aprova o custo mensal?
- Qual é o firewall ou proxy, e as filiais saem para a internet pela matriz?
- Já existe WSUS ou GPO de atualização? Qual antivírus há em cada máquina?
- Qual é o plano para o Windows 10, sem suporte desde 14/10/2025?
- Quem pode acessar servidores? A pessoa precisa autorizar cada acesso remoto?
- Quem assina a política e responde pela LGPD?

## Fontes

docs.tacticalrmm.com (instalação, API, antivírus, assinatura de código, patrocínio); licença em
github.com/amidaware/tacticalrmm; versões em github.com/Ylianst/MeshCentral/releases; documentação do Zabbix;
learn.microsoft.com (suporte do Windows 10); LGPD em planalto.gov.br; tst.jus.br. Consultadas em 24/12/2026.
