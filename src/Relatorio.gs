// ---------- relatório de funcionários ----------

const RELATORIO = {
  PEDIR_PARA: 'responsavel@exemplo.com.br',
  RECEBER_EM: 'formulario@exemplo.com.br',
  HORA: 8 // a partir desta hora, de segunda a sexta
};

// Na segunda pede o relatório da semana. De terça a sexta cobra uma vez por dia, até a base ser atualizada.
function pedirRelatorio_() {
  const agora = new Date();
  const f = function (data, formato) { return Utilities.formatDate(data, 'America/Sao_Paulo', formato); };
  const dia = Number(f(agora, 'u')); // 1 = segunda
  const hoje = f(agora, 'yyyy-MM-dd');
  const memoria = PropertiesService.getScriptProperties();
  const ultimo = memoria.getProperty('PEDIU_RELATORIO') || '';
  if (dia > 5 || Number(f(agora, 'H')) < RELATORIO.HORA || ultimo === hoje) return 0;

  const segunda = f(new Date(agora.getTime() - (dia - 1) * 86400000), 'yyyy-MM-dd');
  const texto = SpreadsheetApp.openById(GRAFICA.BASE).getSheetByName('BASE').getRange('A2').getDisplayValue();
  const p = texto.match(/(\d{2})\/(\d{2})\/(\d{4})/);
  if (!p) throw new Error('Data de emissão da BASE FUNCIONARIOS não encontrada');
  if (p[3] + '-' + p[2] + '-' + p[1] >= segunda) return 0; // o relatório desta semana já chegou

  memoria.setProperty('PEDIU_RELATORIO', hoje); // marca antes, para nunca mandar dois no mesmo dia
  const cobranca = ultimo >= segunda;
  MailApp.sendEmail({
    to: RELATORIO.PEDIR_PARA, replyTo: RELATORIO.RECEBER_EM, name: CONFIG.NOME_REMETENTE,
    subject: (cobranca ? 'Lembrete: r' : 'R') + 'elatório de funcionários da semana (crachás)',
    body: textoRelatorio_(cobranca, p[0])
  });
  return 1;
}

function textoRelatorio_(cobranca, data) {
  return ['Oi! Tudo bem?', ''].concat(cobranca
    ? ['O relatório de funcionários desta semana ainda não chegou. Consegue mandar hoje, por favor? Sem ele, os crachás de quem acabou de entrar ficam parados.']
    : ['Começou a semana, e precisamos do relatório de funcionários atualizado para conferir os pedidos de crachá. Pode nos mandar hoje, por favor?']
  ).concat([
    'É só responder este e-mail com o arquivo em anexo. A última lista que temos é de ' + data + '.',
    '',
    'Agradecemos a ajuda!',
    '',
    'Recursos Humanos',
    'Empresa Exemplo'
  ]).join('\n');
}
