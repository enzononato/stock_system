# Novo visual e nova organização do sistema

Pedido do responsável em 24/12/2026: repaginar todo o sistema, que hoje ele acha feio, e transformá-lo num
SaaS de gestão de TI apoiado no que o Zabbix (e a forma do Grafana de mostrar) já oferece. Foco no frontend.

## Diagnóstico (24 telas olhadas lado a lado)

| O que incomoda | Por quê |
|---|---|
| Menu com 28 itens, parte fora da tela | Mistura lugares ("Estoque") com ações ("Vincular Periférico") e repete assuntos |
| "Tudo preto" | Fundo, menu e painel quase da mesma cor; a linha entre eles tem contraste de 1,3:1 |
| Cor sem regra | Cabeçalho azul só em algumas tabelas; o item do menu em verde-limão chama mais atenção que um alerta |
| Cansa de ler | Frases inteiras em CAIXA ALTA; rótulo decorativo em cima de cada título |
| "Estoque" mostra tudo | A pessoa espera ver só o que está disponível |
| Monitoramento com 575 problemas soltos | 159 são só computador desligado e mais de 100 são dois serviços da Intel; nomes em inglês |
| Painel sem história | Mostra o agora, sem dizer se piorou, e repete a tela de monitoramento |

## Decisões

1. **Menu por área, uma aberta por vez:** Painel, Monitoramento, Equipamentos, Movimentações, Pessoas e acessos,
   Relatórios, Configurações. As **ações** saem do menu e vão para o botão "Novo" e para a busca (Ctrl+K).
   Nenhum endereço muda: favoritos, e-mails e etiquetas QR continuam valendo.
2. **Cores em camadas, a partir do azul da marca:** menu azul Revalle nos dois temas; no escuro, fundo, painel e
   destaque em três tons de azul-marinho que se distinguem. O verde-limão vira só a marca do "você está aqui".
   Vermelho, laranja e amarelo ficam reservados para problema.
3. **Texto normal:** sem frases em caixa alta e sem rótulo decorativo. Nome de unidade continua em CAIXA ALTA
   (regra do projeto). A área aparece uma vez, no caminho do topo.
4. **Letra:** Archivo (mais larga nos títulos e números). Mono só para IP, série e código.
5. **Elemento marcante: o mapa da rede**, unidade × tipo de equipamento, em Rede e servidores
   (saiu do Painel para não repetir a mesma tela). É o que só a Revalle tem:
   sete cidades e tudo o que está ligado nelas, numa olhada.
6. **Problemas por causa:** o nome do Zabbix é traduzido e agrupado; computador desligado e serviço parado ficam
   em "Rotina", fora do que precisa de atenção. A lista completa continua a um clique.
7. **Sites:** o próprio Patrimônio visita cada site cadastrado a cada minuto e guarda 30 dias.
8. **Equipamentos** abre com as situações (Todos, Em estoque, Em uso...) e a contagem de cada uma.

## Fora desta entrega

- **Sites mais e menos acessados:** o Zabbix não tem esse dado (dos firewalls, só ping). Precisa do registro de
  navegação do proxy ou do firewall, e de uma decisão sobre privacidade: ver por unidade ou por pessoa.
- **Chamados e histórico de atendimento:** módulo próprio, com banco e regras; vem depois desta base.

## Alternativas descartadas

- *Só trocar as cores:* não resolve o menu nem o excesso de problemas.
- *Embutir o Grafana:* outro login, outra cara, e sem ligação com equipamento, pessoa e termo.
