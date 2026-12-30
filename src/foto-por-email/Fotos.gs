/**
 * CRACHÁS - FOTO NOVA PELO E-MAIL
 * Quem teve a foto recusada pode responder o e-mail com a foto nova em anexo.
 * Este script pega a foto, guarda na mesma pasta das fotos do formulário e troca o link na planilha.
 * Só lê os e-mails: não envia, não altera e não apaga nenhum.
 */
const CFG = {
  PLANILHA: 'ID_DA_PLANILHA_DE_PEDIDOS',
  ABA_PEDIDOS: 'Respostas ao formulário 1',
  ABA_AVISOS: 'Avisos de foto',
  TAMANHO_MINIMO: 20000 // menor que isso costuma ser logotipo de assinatura
};

// Use uma vez, para autorizar e ligar a verificação a cada 10 minutos.
function ligar() {
  desligar();
  ScriptApp.newTrigger('lerFotosPorEmail').timeBased().everyMinutes(10).create();
  console.log('Ligado. Fotos trocadas agora: ' + lerFotosPorEmail());
}

function desligar() {
  ScriptApp.getProjectTriggers().forEach(function (g) { ScriptApp.deleteTrigger(g); });
}

function lerFotosPorEmail() {
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(10000)) return 0;
  try {
    const planilha = SpreadsheetApp.openById(CFG.PLANILHA);
    const avisos = planilha.getSheetByName(CFG.ABA_AVISOS);
    const pedidos = planilha.getSheetByName(CFG.ABA_PEDIDOS);
    if (avisos.getLastRow() < 2) return 0;
    const linhas = avisos.getRange(2, 1, avisos.getLastRow() - 1, 7).getDisplayValues();
    if (!linhas.some(fotoRecusada_)) return 0;
    let trocadas = 0;
    esperandoFoto_(linhas, pedidos.getDataRange().getDisplayValues()).forEach(function (p) {
      try {
        const foto = acharFoto_(p);
        if (foto && trocarFoto_(p, foto, avisos, pedidos)) trocadas++;
      } catch (erro) {
        console.error(p.nome + ': ' + erro.message); // os outros pedidos continuam
      }
    });
    return trocadas;
  } finally {
    trava.releaseLock();
  }
}

function fotoRecusada_(a) {
  return /^Enviado em \d{2}\/\d{2}\/\d{4} \d{2}:\d{2}$/.test(a[3].trim()) && !a[5].trim() &&
    ['', 'OK', 'DUVIDA', 'NOVA FOTO'].indexOf(normalizar_(a[2])) < 0;
}

// Pedidos em Falta Dados que já receberam o aviso e ainda não mandaram outro formulário.
function esperandoFoto_(avisos, dados) {
  const col = colunas_(dados[0]);
  const lista = [];
  avisos.forEach(function (a, i) {
    if (!fotoRecusada_(a)) return;
    const achados = [];
    dados.forEach(function (l, k) {
      if (k > 0 && chave_(l[col('Carimbo de data/hora')], l[col('Nome Completo')]) === chave_(a[0], a[1])) achados.push(k);
    });
    if (achados.length !== 1) return;
    const n = achados[0];
    const l = dados[n];
    const email = l[col('Endereço de e-mail')].trim().toLowerCase();
    const cpf = l[col('CPF')].replace(/\D/g, '');
    if (l[col('STATUS')].trim() !== 'Falta Dados' || !/^[\w.+-]+@[\w-]+(\.[\w-]+)+$/.test(email)) return;
    if (cpf && dados.slice(n + 1).some(function (o) { return o[col('CPF')].replace(/\D/g, '') === cpf; })) return;
    lista.push({
      aviso: i + 2, linha: n + 1, chave: chave_(a[0], a[1]), carimbo: a[0], nome: l[col('Nome Completo')].trim(),
      matricula: l[col('N° de Matrícula')].trim(), email: email, link: l[col('FOTO para crachá')].trim(), desde: dataHora_(a[3])
    });
  });
  // E-mail usado em mais de um pedido: não dá para saber de quem é a foto.
  return lista.filter(function (p) {
    return lista.filter(function (o) { return mesmoEmail_(o.email, p.email); }).length === 1;
  });
}

// A maior imagem da mensagem mais recente que a própria pessoa mandou depois do aviso.
function acharFoto_(p) {
  const busca = 'from:' + p.email + ' has:attachment after:' + Math.floor(p.desde.getTime() / 1000);
  const achadas = (Gmail.Users.Messages.list('me', { q: busca, maxResults: 10 }).messages || []);
  const mensagens = achadas.map(function (m) { return Gmail.Users.Messages.get('me', m.id); }).filter(function (m) {
    const de = (m.payload.headers.filter(function (h) { return h.name.toLowerCase() === 'from'; })[0] || { value: '' }).value;
    const endereco = (de.match(/<([^<>]+)>\s*$/) || [null, de])[1].trim().toLowerCase();
    return mesmoEmail_(endereco, p.email) && Number(m.internalDate) > p.desde.getTime();
  }).sort(function (a, b) { return Number(b.internalDate) - Number(a.internalDate); });
  for (let i = 0; i < mensagens.length; i++) {
    const imagens = [];
    juntarImagens_(mensagens[i].payload, imagens);
    if (!imagens.length) continue;
    const maior = imagens.sort(function (a, b) { return b.body.size - a.body.size; })[0];
    const dados = Gmail.Users.Messages.Attachments.get('me', mensagens[i].id, maior.body.attachmentId).data;
    return { bytes: typeof dados === 'string' ? Utilities.base64DecodeWebSafe(dados) : dados, tipo: tipoImagem_(maior) };
  }
  return null;
}

function juntarImagens_(parte, lista) {
  if (parte.body && parte.body.attachmentId && parte.body.size >= CFG.TAMANHO_MINIMO && tipoImagem_(parte)) lista.push(parte);
  (parte.parts || []).forEach(function (f) { juntarImagens_(f, lista); });
}

function tipoImagem_(parte) {
  const tipos = { jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', webp: 'image/webp', heic: 'image/heic', heif: 'image/heif' };
  const tipo = String(parte.mimeType || '').toLowerCase();
  if (Object.keys(tipos).some(function (k) { return tipos[k] === tipo; })) return tipo;
  return tipos[(String(parte.filename || '').toLowerCase().match(/\.(\w+)$/) || [])[1]] || '';
}

function trocarFoto_(p, foto, avisos, pedidos) {
  const antiga = (p.link.match(/[-\w]{25,}/) || [])[0];
  if (!antiga) throw new Error('link da foto antiga não reconhecido');
  const pastas = DriveApp.getFileById(antiga).getParents();
  if (!pastas.hasNext()) throw new Error('pasta das fotos não encontrada');

  // Confere de novo antes de gravar, porque outras pessoas editam a planilha.
  const titulos = pedidos.getRange(1, 1, 1, pedidos.getLastColumn()).getDisplayValues()[0];
  const col = colunas_(titulos);
  const l = pedidos.getRange(p.linha, 1, 1, titulos.length).getDisplayValues()[0];
  const a = avisos.getRange(p.aviso, 1, 1, 7).getDisplayValues()[0];
  if (chave_(l[col('Carimbo de data/hora')], l[col('Nome Completo')]) !== p.chave || l[col('STATUS')].trim() !== 'Falta Dados' ||
    chave_(a[0], a[1]) !== p.chave || !fotoRecusada_(a)) return false;

  const extensao = foto.tipo === 'image/jpeg' ? 'jpg' : foto.tipo.split('/')[1];
  const nome = p.nome + ' - ' + p.matricula + ' - foto nova.' + extensao;
  const arquivo = pastas.next().createFile(Utilities.newBlob(foto.bytes, foto.tipo, nome));

  // Sai da situação antiga primeiro, para a mesma foto nunca ser usada duas vezes.
  avisos.getRange(p.aviso, 3, 1, 2).setValues([['NOVA FOTO', 'Foto nova recebida por e-mail, em avaliação']]);
  pedidos.getRange(p.linha, col('FOTO para crachá') + 1).setValue('https://drive.google.com/open?id=' + arquivo.getId());
  pedidos.getRange(p.linha, col('STATUS') + 1).setValue('');
  SpreadsheetApp.flush();
  console.log('Foto trocada: linha ' + p.linha);
  return true;
}

function dataHora_(texto) {
  const p = texto.match(/(\d{2})\/(\d{2})\/(\d{4}) (\d{2}):(\d{2})/);
  return new Date(p[3] + '-' + p[2] + '-' + p[1] + 'T' + p[4] + ':' + p[5] + ':00-03:00');
}

// No Gmail, pontos e o que vem depois do + não mudam o endereço.
function mesmoEmail_(a, b) {
  const n = function (e) {
    const [conta, dominio] = e.trim().toLowerCase().split('@');
    return /^(gmail|googlemail)\.com$/.test(dominio) ? conta.split('+')[0].replace(/\./g, '') + '@gmail.com' : conta + '@' + dominio;
  };
  return n(a) === n(b);
}

function chave_(carimbo, nome) { return carimbo.trim() + '|' + normalizar_(nome); }

function normalizar_(t) {
  return String(t).normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().replace(/\s+/g, ' ').toUpperCase();
}

function colunas_(titulos) {
  const lista = titulos.map(normalizar_);
  return function (titulo) {
    const i = lista.indexOf(normalizar_(titulo));
    if (i < 0) throw new Error('Coluna não encontrada: ' + titulo);
    return i;
  };
}
