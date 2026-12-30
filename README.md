<p align="center">
  <img src="docs/fluxo.svg" alt="Ilustração da conferência de pedidos de crachá" width="100%">
</p>

<h1 align="center">Automação de Crachás</h1>

<p align="center">Do formulário ao pedido na gráfica: a IA confere os dados e a foto, e o RH só decide as dúvidas.</p>

<p align="center">
  <img src="https://img.shields.io/badge/Google_Apps_Script-4285F4?style=flat-square&logo=googleappsscript&logoColor=white" alt="Google Apps Script">
  <img src="https://img.shields.io/badge/JavaScript-323330?style=flat-square&logo=javascript&logoColor=white" alt="JavaScript">
  <img src="https://img.shields.io/badge/Google_Sheets-34A853?style=flat-square&logo=googlesheets&logoColor=white" alt="Google Sheets">
  <img src="https://img.shields.io/badge/Claude-D97757?style=flat-square&logo=claude&logoColor=white" alt="Claude">
  <img src="https://img.shields.io/badge/Node.js-5FA04E?style=flat-square&logo=nodedotjs&logoColor=white" alt="Node.js">
</p>

<p align="center">
<a href="#sobre">Sobre</a> · <a href="#como-funciona">Como funciona</a> · <a href="#funcionalidades">Funcionalidades</a> · <a href="#tecnologias">Tecnologias</a> · <a href="#como-rodar">Como rodar</a>
</p>

<br>

## Sobre

Numa rede varejista com mais de 40 lojas, os pedidos de crachá chegavam por formulário e eram conferidos à mão: nomes incompletos, matrículas erradas, fotos sem condição de impressão e pedidos de quem já tinha saído da empresa. A automação confere cada pedido, responde ao funcionário e monta a compra na gráfica.

## Como funciona

```mermaid
flowchart TD
    A[Formulário] --> B[Planilha de pedidos]
    R[Relatório do ERP] --> C[Base de funcionários]
    B --> D[IA corrige os dados e avalia a foto]
    C --> D
    D -->|Foto ruim| E[E-mail pede nova foto]
    E -->|Resposta com a foto em anexo| D
    D -->|Não está na base| L[Espera a lista de segunda]
    L -->|Continua sem aparecer| F
    L -->|Apareceu| D
    D -->|Dúvida| F[Uma pessoa do RH decide]
    D -->|Tudo certo| M[E-mail de solicitação aprovada]
    F -->|Confirmado| M
    F -->|Não aprovado| N[E-mail explica o motivo]
    M --> H{20 pedidos prontos?}
    H -->|Sim| J[Confere de novo com a base]
    J -->|Divergência| F
    J -->|Tudo certo| K[Envia a planilha à gráfica]
```

## Funcionalidades

- Correção de nome, matrícula, cargo e filial a partir da base do ERP
- Avaliação da qualidade da foto, sem reconhecimento facial
- Resposta ao funcionário só depois de conferir a foto e os dados, com o motivo quando não é aprovada
- Foto nova enviada na resposta do e-mail e trocada sozinha na planilha
- Dúvidas enviadas a uma pessoa do RH, que resolve respondendo o e-mail
- Espera pela lista semanal antes de questionar quem ainda não aparece no sistema
- Pedido à gráfica a cada 20 crachás, com planilha pronta e proteção contra envio duplicado
- Lembrete semanal do relatório de funcionários

## Tecnologias

- **Automação:** Google Apps Script (JavaScript)
- **Dados:** Google Forms, Google Sheets e relatório JasperReports do ERP
- **IA:** Claude, em tarefas agendadas (instruções na pasta [`ia`](ia))
- **Testes:** Node.js, com planilha e e-mail simulados

## Como rodar

Para rodar os testes (Node.js 20 ou mais recente):

```bash
git clone https://github.com/HMach4do/automacao-crachas-rh.git
cd automacao-crachas-rh
node --test
```

Para usar na planilha, copie os arquivos de `src` para **Extensões > Apps Script**, troque os e-mails e IDs de exemplo e ligue o envio pelo menu **Crachás**. A pasta `src/foto-por-email` é um projeto separado do Apps Script: execute a função `ligar` uma vez.

> Repositório de portfólio: nomes, e-mails e IDs são fictícios. Código desenvolvido com apoio de IA (Claude).

<br>

<p align="center"><sub>Desenvolvido por <a href="https://github.com/HMach4do">Heleonora Machado</a></sub></p>
