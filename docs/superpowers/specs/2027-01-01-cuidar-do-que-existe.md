# Cópia, prazos, validades, TV e portal do colaborador

Entrega de 01/01/2027. Fecha a lista de melhorias que dependia só de código.

## O que entrou e por quê

| Entrega | Motivo |
|---|---|
| Cópia de segurança diária | O sistema não guardava cópia do banco nem dos termos assinados. |
| Prazo dos chamados | A fila mostrava o que estava aberto, não o que estava atrasado. |
| Validade de certificado e domínio | Site parado por vencimento é evitável, e ninguém acompanhava a data. |
| Cadastrar a partir da Conferência | O Zabbix já sabe nome, IP e local: redigitar gera erro. |
| Tela para TV | A equipe vê o que parou sem abrir o sistema. |
| Portal do colaborador | A TI deixa de registrar por telefone o que a própria pessoa pode contar. |

## Decisões

- **Padrão no código, mudança no banco.** Prazos e expediente só viram linha na tabela quando o Gestor altera.
- **Não saber não é estar bem.** Certificado ou domínio sem leitura não aparece como válido, e a TV não diz "Tudo no ar" com leitura velha ou incompleta.
- **Cópia sem `mysqldump`.** Sai pelo próprio sistema, numa transação de leitura, e não exige programa novo no container. A volta é testada na suíte.
- **Domínio consultado direto no registro** (registro.br e Verisign), sem passar por serviço de terceiros.

### Portal do colaborador

- **Entrada por código no e-mail da ficha.** Alternativas descartadas: CPF e data de nascimento (qualquer colega sabe) e criar conta para todos (mais de mil senhas para a TI cuidar).
- **Desligado por padrão.** É a única tela aberta a quem não tem conta: o responsável liga quando quiser, com `CHAMADOS_PORTAL_ENABLED=true`.
- **A pessoa só vê o que abriu por ali.** O que a TI registrou por ela foi escrito para a própria equipe.
- **Nada revela quem é funcionário.** O pedido de código responde sempre igual, e o e-mail sai depois da resposta, para a demora não denunciar.
- **Limites:** código de 6 números, 15 minutos, 5 tentativas, 1 por minuto e 10 por dia; até 10 chamados em aberto por pessoa.

## Ficou de fora

- Feriados no cálculo do prazo.
- Anexar foto no chamado do portal: abrir envio de arquivo ao público pede antivírus e limite de espaço.
- Consumo de banda e bateria do nobreak: dependem de SNMP nos equipamentos.
