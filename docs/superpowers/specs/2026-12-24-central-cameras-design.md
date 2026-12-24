# Central de câmeras e papel "Agente de portaria" — desenho

Aprovado pelo responsável em 24/12/2026.

## Por quê

A portaria precisa acompanhar as câmeras o dia todo num computador fixo, montando a própria tela com as câmeras
que importam, sem acesso ao resto do Patrimônio. Hoje a página Câmeras mostra uma aba por cidade com todas as
câmeras dela (53 em Juazeiro, 21 em Petrolina) e só amplia uma câmera numa janela; não há escolha de câmeras,
tela cheia, zoom nem tela salva. Também não existe papel que veja só câmeras.

## Objetivos

1. **Central de câmeras** (página `/cameras`):
   - Lista lateral com busca, separada por cidade (grupo da ponte), onde a pessoa marca as câmeras da tela.
   - Grade que se divide pela quantidade escolhida (1, 4, 9 ou 16 quadros; automático pelo número de câmeras e
     trocável na mão). No máximo 16 câmeras por tela (internet: cada quadro é um vídeo passando pela VPS).
   - Zoom com a roda do mouse no ponto do cursor (1× a 8×), arrastar para mover a imagem ampliada, botão/duplo
     clique para voltar ao normal.
   - Duplo clique num quadro abre só essa câmera, com a imagem principal (HD); Esc ou o botão volta à grade.
   - Tela cheia da grade inteira (API Fullscreen do navegador); Esc sai.
   - Telas salvas por pessoa, com nome (ex.: "Portaria Juazeiro"), guardadas no servidor (aparecem em qualquer
     computador). A última usada abre sozinha.
2. **Papel "Agente de portaria"** (valor no banco: `Portaria`):
   - O Gestor cria o usuário como hoje (só e-mail e tipo, por convite) e marca as cidades de câmeras que ele vê.
   - Ao entrar cai direto em Câmeras; o menu só tem Câmeras e Meu perfil.
   - O servidor recusa qualquer rota que não seja câmeras, login/sessão e o próprio perfil (bloqueio por padrão:
     rota nova também fica fechada para ele).
   - Vê só as câmeras das cidades liberadas para ele (lista, passe e vídeo conferem). Sem cidade liberada, não vê
     câmera nenhuma.
   - Sem áudio: o botão de som não aparece e o servidor tira os codecs de áudio do pedido de vídeo dele.
   - Não cadastra nada além das próprias telas salvas.

## Não-objetivos

- Gravações, perfis de câmera combináveis (checklist 20 do Trello) e cadastro de gravadores (checklist 19).
- Liberação por câmera individual (só por cidade/grupo).
- Mudar o papel de um usuário existente (o sistema não tem essa função; para virar porteiro cria-se outro usuário).

## Anti-objetivos

- O porteiro conseguir ler qualquer dado do Patrimônio pela API, mesmo sem menu.
- A grade derrubar a internet: quadros fora da tela ou com a aba escondida continuam sem transmitir (como hoje).

## Abordagem escolhida

Evoluir a página e o backend atuais (go2rtc via ponte WireGuard, repasse WebSocket pelo backend, passe de 60 s).

- **Bloqueio do porteiro:** `get_current_user` passa a recusar `Portaria` (403). Uma dependência nova,
  `usuario_logado_qualquer_papel`, é usada só em `/api/auth/me`, `/api/perfil/*` e nas rotas de câmeras. Assim
  toda rota existente e futura fica fechada para ele sem mexer em cada router.
- **Cidades liberadas:** tabela `usuario_camera_grupos (usuario_id, grupo)`. Gestor e Técnico veem tudo; Portaria
  vê só os grupos da tabela. O vídeo confere que o `src` pertence a uma câmera de grupo liberado (lista da ponte
  com cache curto).
- **Telas salvas:** tabela `camera_telas (id, usuario_id, nome, divisao, cameras JSON, atualizado_em)`, único por
  (usuario_id, nome). CRUD em `/api/cameras/telas`, cada um só vê e mexe nas próprias. A "última usada" fica no
  navegador (localStorage por usuário).
- **Sem áudio:** no repasse, a primeira mensagem `{"type":"mse","value":"codecs"}` do navegador tem os codecs de
  áudio removidos quando o papel não tem áudio.

Alternativas descartadas: esconder só no menu (o porteiro ainda leria a API); telas só no navegador (perdem-se ao
trocar de computador, e a portaria pode ter mais de um posto).

## Decisões do construtor (calls)

- Limite de 16 câmeras por tela e divisões 1/4/9/16.
- Zoom 1×–8×, passo de 1,2× por giro.
- Papel guardado como `Portaria` no banco e exibido como "Agente de portaria".
- Grade usa a imagem leve (`cam_x`); câmera sozinha usa a HD (`cam_x_hd`).
