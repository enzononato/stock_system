# Continuidade do Patrimônio — 15/12/2026

Trabalhar na branch `develop`. As alterações anteriores a este registro estão nos commits `b6a499c` (coletor), `78982a5` (permissões por unidade), `5271de6` (movimentações de acesso) e `96d45a9` (testes de isolamento).

## Implementado

- Corrigido erro no andamento do coletor ao consultar o usuário Windows.
- Gestores e Técnicos veem todas as unidades; contas restritas veem sua unidade nas consultas cobertas. Gestor pode vincular unidade em Usuários, com auditoria.
- Em Acessos → Eventos de acesso → Movimentações, Gestores e Técnicos registram tarefas manuais de férias, afastamento, bloqueio temporário e rotina Promax, com tarefas futuras de liberação e auditoria. Não há alteração automática em sistemas externos.

## Pendências

- [ ] Revisão periódica de acessos: o superior deve confirmar com conta própria vinculada pelo TI. Implementar vínculo confiável da conta ao colaborador, acesso somente aos subordinados e auditoria.
- [ ] Validar o botão do coletor em Windows real, com coletor instalado pelo TI e HTTPS de teste; conferir dados e número de série.
- [ ] Homologar permissões e movimentações e concluir a suíte completa. Houve testes focados aprovados; a execução integral mais recente foi interrompida e não tem resultado conclusivo.
- [ ] Câmeras e catracas foram adiadas; farol mensal é opção futura; RevSign está pausado.

O cofre Obsidian original fica fora do repositório. Atualizar suas notas e histórico quando o projeto mudar, preservando anotações; este arquivo permite continuar o trabalho em outra máquina mesmo sem o cofre local. A cópia integral do cofre não acompanha este registro.
