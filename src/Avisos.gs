/**
 * Automação de crachás do RH (Google Apps Script).
 * Roda dentro da planilha de respostas do Google Forms, a cada 10 minutos.
 * E-mails, IDs e nomes deste arquivo são de exemplo.
 */
const CONFIG = {
  ABA_PEDIDOS: 'Respostas ao formulário 1',
  ABA_AVISOS: 'Avisos de foto',
  LINK_FORMULARIO: 'https://forms.gle/SEU_FORMULARIO',
  RESPONDER_PARA: 'rh@exemplo.com.br',
  EMAIL_DE_TESTE: 'rh@exemplo.com.br',
  NOME_REMETENTE: 'RH Empresa Exemplo',
  TELEFONE: '',
  ASSUNTO: 'Precisamos de uma nova foto para o seu crachá',
  ASSUNTO_OK: 'Sua solicitação de crachá foi aprovada',
  ASSUNTO_RECUSA: 'Sua solicitação de crachá não foi aprovada'
};

// Motivos aceitos na coluna "Motivo". Pode usar mais de um, separado por vírgula.
const MOTIVOS = {
  'ESCURA': 'a foto está escura',
  'TREMIDA': 'a foto está tremida ou sem nitidez',
  'PEQUENA': 'a imagem é muito pequena para imprimir',
  'CORPO INTEIRO': 'a foto mostra o corpo inteiro, e precisamos só do rosto e dos ombros',
  'CABECA CORTADA': 'a cabeça ficou cortada na foto',
  'ROSTO VIRADO': 'o rosto não está de frente para a câmera',
  'CRACHA ANTIGO': 'a imagem é uma foto do crachá antigo',
  'NAO ABRE': 'não conseguimos abrir o arquivo da foto',
  'BONE': 'você está de boné ou chapéu na foto',
  'OCULOS ESCUROS': 'você está de óculos de sol na foto',
  'GESTO': 'você está fazendo um gesto ou símbolo com a mão na foto',
  'MARCA DAGUA': 'a foto tem marca d\'água ou texto por cima do rosto',
  'FILTRO': 'a foto está com filtro ou efeito',
  'OUTRA PESSOA': 'aparece mais de uma pessoa na foto'
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Crachás')
    .addItem('1. Mandar e-mail de teste', 'enviarTeste')
    .addItem('2. Ligar envio automático', 'ligarAutomatico')
    .addItem('Enviar avisos pendentes agora', 'enviarAgora')
    .addItem('Desligar envio automático', 'desligarAutomatico')
    .addToUi();
}

function enviarTeste() {
  prepararAba_();
  enviarEmail_(CONFIG.EMAIL_DE_TESTE, 'MARIA', traduzirMotivos_('ESCURA, TREMIDA'));
  avisar_('E-mail de teste enviado para ' + CONFIG.EMAIL_DE_TESTE +
    '. Confira também a caixa de spam.');
}

function enviarTesteConfirmacao() {
  enviarConfirmacao_(CONFIG.EMAIL_DE_TESTE, 'MARIA');
  avisar_('Teste de confirmação enviado para ' + CONFIG.EMAIL_DE_TESTE);
}

function ligarAutomatico() {
  prepararAba_();
  removerGatilhos_();
  ScriptApp.newTrigger('enviarAvisosPendentes').timeBased().everyMinutes(10).create();
  avisar_('Envio automático ligado. A planilha verifica os avisos a cada 10 minutos.');
}

function desligarAutomatico() {
  removerGatilhos_();
  avisar_('Envio automático desligado.');
}

function enviarAgora() {
  avisar_(enviarAvisosPendentes() + ' e-mail(s) enviado(s).');
}

// Roda a cada 10 minutos.
function enviarAvisosPendentes() {
  const enviados = enviarAvisosFoto_(); // aprovado ou não, e por quê, para quem pediu
  solicitarCrachas_();                  // lote completo vai para a gráfica
  perguntarDuvidas_();                  // casos em dúvida vão para uma pessoa
  pedirRelatorio_();                    // relatório semanal do ERP
  return enviados;
}

function enviarAvisosFoto_() {
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(10000)) return 0; // outro envio já está rodando
  try {
    const aba = prepararAba_();
    const ultima = aba.getLastRow();
    if (ultima < 2) return 0;
    const avisos = aba.getRange(2, 1, ultima - 1, 5).getDisplayValues();
    if (!avisos.some(precisaEnviar_)) return 0;

    const pedidos = lerPedidos_();
    let enviados = 0;
    for (let i = 0; i < avisos.length; i++) {
      if (!precisaEnviar_(avisos[i])) continue;
      const situacao = aba.getRange(i + 2, 4);
      const pedido = pedidos[chave_(avisos[i][0], avisos[i][1])] || pedidos[avisos[i][0].trim()];
      const resposta = decidirResposta_(avisos[i]);
      const motivos = traduzirMotivos_(avisos[i][2]);

      if (!pedido) { situacao.setValue('Não enviado: pedido não encontrado'); continue; }
      if ((pedido.status === 'Falta Dados') === (resposta === 'APROVADA')) { situacao.setValue('Não enviado: status mudou'); continue; }
      if (resposta === 'FOTO' && !motivos) { situacao.setValue('Não enviado: motivo não reconhecido'); continue; }
      if (!emailValido_(pedido.email)) { situacao.setValue('Não enviado: sem e-mail válido'); continue; }
      if (MailApp.getRemainingDailyQuota() < 1) break; // tenta de novo depois

      // Marca antes de enviar, para nunca mandar o mesmo aviso duas vezes.
      situacao.setValue('Enviando');
      SpreadsheetApp.flush();
      try {
        if (resposta === 'APROVADA') enviarConfirmacao_(pedido.email, pedido.nome);
        else if (resposta !== 'FOTO') enviarRecusa_(pedido.email, pedido.nome, resposta, avisos[i][4]);
        else enviarEmail_(pedido.email, pedido.nome, motivos);
        situacao.setValue('Enviado em ' +
          Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm'));
        enviados++;
      } catch (erro) {
        situacao.setValue('Erro no envio: ' + erro.message);
      }
    }
    return enviados;
  } finally {
    trava.releaseLock();
  }
}

// ---------- funções internas ----------

function avisar_(mensagem) {
  try { SpreadsheetApp.getUi().alert(mensagem); } catch (e) { console.log(mensagem); }
}

function precisaEnviar_(aviso) {
  return aviso[0].trim() !== '' && aviso[3].trim() === '' && decidirResposta_(aviso) !== '';
}

// Só aprova com a foto E os dados conferidos. Vazio = ainda não dá para responder à pessoa.
function decidirResposta_(aviso) {
  const foto = normalizar_(aviso[2]);
  const dados = normalizar_(aviso[4]);
  if (foto === '' || foto === 'DUVIDA' || foto === 'NOVA FOTO') return '';
  if (foto !== 'OK') return 'FOTO';
  if (/^(OK|CONFIRMADO)$/.test(dados)) return 'APROVADA';
  if (/^NAO CADASTRADO/.test(dados)) return 'CADASTRO';
  return /^NAO APROVADO: ?\S/.test(dados) ? 'OUTRO' : '';
}

function enviarEmail_(para, nome, motivos) {
  const primeiro = nome.trim().split(/\s+/)[0].toLowerCase();
  const saudacao = primeiro.charAt(0).toUpperCase() + primeiro.slice(1);
  const corpo = [
    'Oi, ' + saudacao + '. Tudo bem?',
    '',
    'Aqui é do RH da Empresa Exemplo. Conferimos a sua solicitação de crachá, e ela ainda não foi aprovada, porque a foto enviada não ficou apropriada para a impressão.',
    '',
    'O que aconteceu:',
    motivos.map(function (m) { return '- ' + m + ';'; }).join('\n').replace(/;$/, '.'),
    '',
    'Para continuarmos com o seu crachá, responda este e-mail com a nova foto em anexo. Use este mesmo endereço de e-mail, para sabermos que a foto é sua.',
    '',
    'Se preferir, preencha o formulário novamente: ' + CONFIG.LINK_FORMULARIO,
    '',
    'A foto segue as mesmas regras de uma foto 3x4:',
    '- de frente, olhando para a câmera, com a cabeça reta;',
    '- rosto centralizado, com a cabeça inteira e os ombros aparecendo;',
    '- lugar bem iluminado, sem sombra no rosto;',
    '- foto nítida, recente e sem filtro;',
    '- sem boné, chapéu ou óculos de sol;',
    '- sem gestos ou símbolos com a mão, e sem marca d\'água;',
    '- só você na foto, e sem ser foto de outro crachá ou documento.',
    '',
    'O fundo não precisa ser branco: nós ajustamos isso na impressão.',
    '',
    'Assim que conferirmos a nova foto, respondemos por aqui. Se tiver alguma dúvida, é só responder este e-mail.',
    '',
    'Atenciosamente,',
    '',
    'Recursos Humanos',
    'Empresa Exemplo'
  ].concat(CONFIG.TELEFONE ? ['Contato: ' + CONFIG.TELEFONE] : []).join('\n');
  MailApp.sendEmail({
    to: para, subject: CONFIG.ASSUNTO, body: corpo,
    name: CONFIG.NOME_REMETENTE, replyTo: CONFIG.RESPONDER_PARA
  });
}

function enviarConfirmacao_(para, nome) {
  const primeiro = nome.trim().split(/\s+/)[0].toLowerCase();
  const corpo = [
    'Oi, ' + primeiro.charAt(0).toUpperCase() + primeiro.slice(1) + '. Tudo bem?',
    '',
    'Aqui é do RH da Empresa Exemplo. Conferimos os seus dados, e a sua solicitação de crachá foi aprovada!',
    '',
    'Agora vamos dar andamento ao pedido. Nas próximas semanas, o crachá chegará no seu local de trabalho. Você não precisa preencher o formulário de novo.',
    '',
    'Se tiver alguma dúvida, é só responder este e-mail.',
    '',
    'Atenciosamente,',
    '',
    'Recursos Humanos',
    'Empresa Exemplo'
  ].concat(CONFIG.TELEFONE ? ['Contato: ' + CONFIG.TELEFONE] : []).join('\n');
  MailApp.sendEmail({
    to: para, subject: CONFIG.ASSUNTO_OK, body: corpo,
    name: CONFIG.NOME_REMETENTE, replyTo: CONFIG.RESPONDER_PARA
  });
}

// Só sai depois que uma pessoa do RH responde que o crachá não deve ser feito.
function enviarRecusa_(para, nome, tipo, dados) {
  const primeiro = nome.trim().split(/\s+/)[0].toLowerCase();
  const cadastro = tipo === 'CADASTRO';
  const motivo = cadastro ? 'não encontramos o seu cadastro no sistema de funcionários da empresa'
    : dados.replace(/^[^:]*:\s*/, '').trim().replace(/\.$/, '');
  const corpo = [
    'Oi, ' + primeiro.charAt(0).toUpperCase() + primeiro.slice(1) + '. Tudo bem?',
    '',
    'Aqui é do RH da Empresa Exemplo. Conferimos a sua solicitação de crachá, e ela não foi aprovada.',
    '',
    'O motivo:',
    '- ' + motivo + '.',
    ''
  ].concat(cadastro ? [
    'O que fazer:',
    '- se você digitou o nome ou o CPF errado, preencha o formulário novamente: ' + CONFIG.LINK_FORMULARIO,
    '- se os dados estão certos, fale com o seu gestor ou responda este e-mail, para verificarmos o seu cadastro.'
  ] : ['Se tiver alguma dúvida, é só responder este e-mail.'], [
    '', 'Atenciosamente,', '', 'Recursos Humanos', 'Empresa Exemplo'
  ]).join('\n');
  MailApp.sendEmail({
    to: para, subject: CONFIG.ASSUNTO_RECUSA, body: corpo,
    name: CONFIG.NOME_REMETENTE, replyTo: CONFIG.RESPONDER_PARA
  });
}

function lerPedidos_() {
  const aba = SpreadsheetApp.getActive().getSheetByName(CONFIG.ABA_PEDIDOS);
  const dados = aba.getDataRange().getDisplayValues();
  const titulos = dados[0].map(normalizar_);
  const coluna = function (titulo) {
    const i = titulos.indexOf(normalizar_(titulo));
    if (i < 0) throw new Error('Coluna não encontrada: ' + titulo);
    return i;
  };
  const cData = coluna('Carimbo de data/hora'), cStatus = coluna('STATUS');
  const cNome = coluna('Nome Completo'), cEmail = coluna('Endereço de e-mail');
  const mapa = {};
  const vezes = {};
  dados.slice(1).forEach(function (l) {
    const data = l[cData].trim();
    if (!data) return;
    const pedido = { nome: l[cNome], status: l[cStatus].trim(), email: l[cEmail].trim() };
    mapa[chave_(data, l[cNome])] = pedido;
    // Se o nome foi corrigido depois, acha só pelo carimbo, desde que ele não se repita.
    vezes[data] = (vezes[data] || 0) + 1;
    mapa[data] = vezes[data] === 1 ? pedido : undefined;
  });
  return mapa;
}

function traduzirMotivos_(texto) {
  const lista = texto.split(',').map(normalizar_).filter(String);
  if (!lista.length || lista.some(function (m) { return !MOTIVOS[m]; })) return null;
  return lista.map(function (m) { return MOTIVOS[m]; });
}

function prepararAba_() {
  const planilha = SpreadsheetApp.getActive();
  let aba = planilha.getSheetByName(CONFIG.ABA_AVISOS);
  if (!aba) {
    aba = planilha.insertSheet(CONFIG.ABA_AVISOS, planilha.getNumSheets());
    aba.getRange('A:G').setNumberFormat('@');
    aba.getRange('A1:G1').setValues([['Carimbo do pedido', 'Nome Completo', 'Motivo', 'Situação do envio',
      'Dados do pedido', 'Pedido à gráfica', 'Dúvida enviada']])
      .setFontWeight('bold').setBackground('#5b3f86').setFontColor('#ffffff');
    aba.setFrozenRows(1);
    aba.setColumnWidth(1, 160).setColumnWidth(2, 320).setColumnWidth(3, 240).setColumnWidth(4, 260);
  }
  return aba;
}

function removerGatilhos_() {
  ScriptApp.getProjectTriggers().forEach(function (g) {
    if (g.getHandlerFunction() === 'enviarAvisosPendentes') ScriptApp.deleteTrigger(g);
  });
}

function chave_(carimbo, nome) { return carimbo.trim() + '|' + normalizar_(nome); }

function normalizar_(t) {
  return String(t).normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().replace(/\s+/g, ' ').toUpperCase();
}

function emailValido_(e) { return /^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(e); }
