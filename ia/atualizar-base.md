# Agente 2: atualizar a base de funcionários

Tarefa agendada que lê o relatório do ERP recebido por e-mail e atualiza a base. Versão resumida e sem dados da empresa.

1. Procurar o relatório mais recente, aceitando **apenas remetentes autorizados**.
2. Ler as colunas pelo título, porque a ordem muda conforme o usuário do ERP.
3. Ignorar salário, data de nascimento e qualquer coluna que não seja necessária.
4. **Não gravar nada** se o arquivo parecer errado: coluna faltando, muito menos registros que a base atual ou mudanças demais de uma vez.
5. Gravar só as diferenças e, por último, a data do relatório. É essa data que faz o script parar de cobrar o envio.
6. Avisar se algum pedido em aberto é de alguém que foi desligado.
