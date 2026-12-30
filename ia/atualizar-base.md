# Agente 2: ler as respostas do RH e atualizar a base

Tarefa agendada, de hora em hora, que lê os e-mails recebidos. Versão resumida e sem dados da empresa.

## Respostas às dúvidas

1. Aceitar **apenas remetentes autorizados** e só respostas posteriores à pergunta.
2. Ligar cada resposta à pessoa certa pelo número, nome e linha do e-mail original.
3. Gravar a decisão: dados confirmados, dado corrigido ou solicitação não aprovada, com o motivo.
4. **Não entendeu, pergunta de novo.** Nunca adivinha e nunca recusa alguém com base em uma resposta duvidosa. Depois de três tentativas, para e avisa.

## Relatório de funcionários

1. Ler as colunas pelo título, porque a ordem muda conforme o usuário do ERP.
2. Ignorar salário, data de nascimento e qualquer coluna que não seja necessária.
3. **Não gravar nada** se o arquivo parecer errado: coluna faltando, muito menos registros que a base atual ou mudanças demais de uma vez.
4. Gravar só as diferenças e, por último, a data do relatório. É essa data que faz o script parar de cobrar o envio.
5. Avisar se algum pedido em aberto é de alguém que foi desligado.
