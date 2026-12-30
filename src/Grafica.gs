// ---------- pedido de impressão para a gráfica ----------

const GRAFICA = {
  EMAIL: 'grafica@exemplo.com.br', // vazio = não envia nada
  COPIA: 'rh@exemplo.com.br',
  DUVIDAS: 'responsavel@exemplo.com.br', // quem confirma as dúvidas
  QUANTIDADE: 20,
  BASE: 'ID_DA_PLANILHA_BASE', // planilha BASE FUNCIONARIOS, só para consulta
  COLUNAS: ['Nome Completo', 'CPF', 'N° de Matrícula', 'Data de Admissão', 'Nome para Crachá', 'Função', 'Filial', 'FOTO para crachá', 'Aproximação']
};

// Pedido pronto = foto OK (coluna C), dados OK (coluna E) e STATUS vazio.
function solicitarCrachas_() {
  if (!GRAFICA.EMAIL) return 0;
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(10000)) return 0;
  try {
    const avisos = prepararAba_();
    if (avisos.getLastRow() < 2) return 0;
    const linhas = avisos.getRange(2, 1, avisos.getLastRow() - 1, 6).getDisplayValues();
    const aba = SpreadsheetApp.getActive().getSheetByName(CONFIG.ABA_PEDIDOS);
    let prontos = separarProntos_(linhas, aba.getDataRange().getDisplayValues());
    if (prontos.length < GRAFICA.QUANTIDADE) return 0;

    // Última conferência: compara cada pessoa com a base. Quem não bate sai do lote e volta para correção.
    const base = lerBase_();
    prontos = prontos.filter(function (p) {
      if (p.confirmado) return true; // já confirmado por uma pessoa
      const problema = conferirPessoa_(p.dados, base);
      if (problema) {
        avisos.getRange(p.aviso, 5).setValue('Verificar: ' + problema);
        avisos.getRange(p.aviso, 7).setValue('');
      }
      return !problema;
    });
    if (prontos.length < GRAFICA.QUANTIDADE || MailApp.getRemainingDailyQuota() < (GRAFICA.EMAIL + ',' + GRAFICA.COPIA).split(',').length) return 0;

    const hoje = Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy');
    const marcar = function (texto) {
      prontos.forEach(function (p) { avisos.getRange(p.aviso, 6).setValue(texto); });
      SpreadsheetApp.flush();
    };
    marcar('Enviando'); // marca antes, para nunca pedir o mesmo crachá duas vezes
    try {
      MailApp.sendEmail({
        to: GRAFICA.EMAIL, cc: GRAFICA.COPIA, replyTo: CONFIG.RESPONDER_PARA, name: CONFIG.NOME_REMETENTE,
        subject: 'Solicitação de crachás - Empresa Exemplo - ' + hoje,
        body: textoGrafica_(prontos.length),
        attachments: [montarPlanilha_([GRAFICA.COLUNAS].concat(prontos.map(function (p) { return p.dados; })),
          'Solicitacao de crachas ' + hoje.replace(/\//g, '-') + '.xlsx')]
      });
    } catch (erro) {
      marcar('Erro no envio: ' + erro.message);
      return 0;
    }
    // Relê a planilha antes de gravar, caso alguém tenha mexido nas linhas.
    const agora = aba.getDataRange().getDisplayValues();
    const col = colunas_(agora[0]);
    prontos.forEach(function (p) {
      let n = -1;
      for (let i = 1; i < agora.length; i++) {
        if (chave_(agora[i][col('Carimbo de data/hora')], agora[i][col('Nome Completo')]) === p.chave) { n = i; break; }
      }
      if (n < 0) return;
      aba.getRange(n + 1, col('STATUS') + 1).setValue('Nova solicitação');
      const [d, m, a] = hoje.split('/').map(Number);
      aba.getRange(n + 1, col('Solicitação') + 1).setValue(new Date(a, m - 1, d)).setNumberFormat('dd/MM/yyyy');
    });
    marcar('Pedido à gráfica em ' + hoje);
    return prontos.length;
  } finally {
    trava.releaseLock();
  }
}

// Junta as dúvidas novas (coluna E com "Verificar" ou foto com DUVIDA) e pergunta uma vez só. A coluna G guarda quando perguntou.
function perguntarDuvidas_() {
  if (!GRAFICA.DUVIDAS) return 0;
  const trava = LockService.getScriptLock();
  if (!trava.tryLock(10000)) return 0;
  try {
    const avisos = prepararAba_();
    if (avisos.getLastRow() < 2) return 0;
    const linhas = avisos.getRange(2, 1, avisos.getLastRow() - 1, 7).getDisplayValues();
    if (!linhas.some(temDuvida_)) return 0;
    const planilha = SpreadsheetApp.getActive();
    const duvidas = listarDuvidas_(linhas, planilha.getSheetByName(CONFIG.ABA_PEDIDOS).getDataRange().getDisplayValues());
    if (!duvidas.length || MailApp.getRemainingDailyQuota() < 1) return 0;
    const marcar = function (texto) {
      duvidas.forEach(function (d) { avisos.getRange(d.aviso, 7).setValue(texto); });
      SpreadsheetApp.flush();
    };
    marcar('Enviando');
    try {
      MailApp.sendEmail({
        to: GRAFICA.DUVIDAS, replyTo: CONFIG.RESPONDER_PARA, name: CONFIG.NOME_REMETENTE,
        subject: 'Crachás: ' + (duvidas.length === 1 ? 'uma dúvida' : duvidas.length + ' dúvidas') + ' para você confirmar',
        body: textoDuvidas_(duvidas, planilha.getUrl())
      });
    } catch (erro) {
      marcar('Erro no envio: ' + erro.message);
      return 0;
    }
    marcar('Perguntado em ' + Utilities.formatDate(new Date(), 'America/Sao_Paulo', 'dd/MM/yyyy HH:mm'));
    return duvidas.length;
  } finally {
    trava.releaseLock();
  }
}

function temDuvida_(a) {
  const foto = normalizar_(a[2]);
  return !a[5].trim() && !a[6].trim() && (foto === 'DUVIDA' || (foto === 'OK' && /^VERIFICAR/.test(normalizar_(a[4]))));
}

function listarDuvidas_(avisos, dados) {
  const col = colunas_(dados[0]);
  const lista = [];
  avisos.forEach(function (a, i) {
    if (!temDuvida_(a)) return;
    const n = dados.findIndex(function (l, k) {
      return k > 0 && chave_(l[col('Carimbo de data/hora')], l[col('Nome Completo')]) === chave_(a[0], a[1]);
    });
    if (n < 0 || dados[n][col('STATUS')].trim()) return;
    const l = dados[n];
    lista.push({
      aviso: i + 2, linha: n + 1, nome: l[col('Nome Completo')].trim(), matricula: l[col('N° de Matrícula')].trim(),
      filial: l[col('Filial')].trim(), foto: normalizar_(a[2]) === 'DUVIDA' ? l[col('FOTO para crachá')].trim() : '',
      dados: /^VERIFICAR/.test(normalizar_(a[4])) ? a[4].replace(/^\s*verificar\s*:?\s*/i, '') : ''
    });
  });
  return lista;
}

function textoDuvidas_(duvidas, link) {
  const texto = ['Oi! Tudo bem?', '',
    'Este é o aviso automático dos pedidos de crachá. ' + (duvidas.length === 1 ? 'Um pedido de crachá ficou' : 'Alguns pedidos de crachá ficaram') +
    ' com uma dúvida que só alguém da equipe consegue resolver. Pode nos ajudar? O pedido só segue para a gráfica depois da sua confirmação.', ''];
  duvidas.forEach(function (d, i) {
    texto.push((i + 1) + ') ' + d.nome + ' - matrícula ' + d.matricula + ' - ' + d.filial + ' (linha ' + d.linha + ')');
    if (d.dados) texto.push('   Dúvida: ' + d.dados);
    if (d.foto) texto.push('   A foto serve para o crachá? ' + d.foto);
    texto.push('');
  });
  texto.push('Para confirmar, basta responder este e-mail, com o número de cada dúvida. A resposta é lida sozinha. Se algo não ficar claro, perguntamos de novo por aqui.');
  if (duvidas.some(function (d) { return d.dados; })) {
    texto.push('- Dados certos: escreva "1) certo". Se algo mudou, escreva só o que muda, por exemplo "1) a filial certa é 0025".');
    texto.push('- Se a pessoa não é funcionária, escreva "1) não é funcionária". Se o crachá não deve ser feito por outro motivo, escreva qual é.');
  }
  if (duvidas.some(function (d) { return d.foto; })) {
    texto.push('- Foto: escreva "1) a foto serve" ou "1) a foto não serve, está escura".');
  }
  texto.push('Se preferir, a planilha está aqui: ' + link);
  return texto.concat(['', 'Agradecemos a ajuda!', '', 'Recursos Humanos', 'Empresa Exemplo']).join('\n');
}

function separarProntos_(avisos, dados) {
  const col = colunas_(dados[0]);
  const pedidos = {};
  dados.slice(1).forEach(function (l) {
    const c = chave_(l[col('Carimbo de data/hora')], l[col('Nome Completo')]);
    pedidos[c] = pedidos[c] ? 'repetido' : l;
  });
  const cpfs = {};
  const prontos = [];
  avisos.forEach(function (a, i) {
    if (normalizar_(a[2]) !== 'OK' || !/^(OK|CONFIRMADO)$/.test(normalizar_(a[4])) || a[5].trim()) return;
    const c = chave_(a[0], a[1]);
    const l = pedidos[c];
    if (!l || l === 'repetido' || l[col('STATUS')].trim()) return;
    if (GRAFICA.COLUNAS.some(function (t) { return !l[col(t)].trim(); })) return;
    const cpf = l[col('CPF')].replace(/\D/g, '');
    if (cpfs[cpf]) return;
    cpfs[cpf] = true;
    prontos.push({ aviso: i + 2, chave: c, confirmado: normalizar_(a[4]) === 'CONFIRMADO', dados: GRAFICA.COLUNAS.map(function (t) { return l[col(t)].trim(); }) });
  });
  return prontos;
}

function lerBase_() {
  const dados = SpreadsheetApp.openById(GRAFICA.BASE).getSheetByName('BASE').getDataRange().getDisplayValues();
  const col = colunas_(dados[2]);
  const base = {};
  dados.slice(3).forEach(function (l) {
    const cpf = l[col('CPF')].replace(/\D/g, '').padStart(11, '0');
    (base[cpf] = base[cpf] || []).push({
      matricula: Number(l[col('Código')]), nome: normalizar_(l[col('Funcionário')]),
      admissao: l[col('Admissão')].trim(), ativo: !/DEMITIDO|TRANSFERIDO/.test(normalizar_(l[col('Situação')]))
    });
  });
  if (Object.keys(base).length < 500) throw new Error('BASE FUNCIONARIOS está incompleta');
  return base;
}

// Devolve o problema encontrado, ou vazio se os dados batem. Na admissão, só o ano pode diferir (erro conhecido do sistema).
function conferirPessoa_(dados, base) {
  const valor = function (titulo) { return dados[GRAFICA.COLUNAS.indexOf(titulo)]; };
  const registros = base[valor('CPF').replace(/\D/g, '')];
  if (!registros) return 'não está na base';
  const ativos = registros.filter(function (r) { return r.ativo; });
  if (!ativos.length) return 'demitido';
  const certo = ativos.filter(function (r) { return r.matricula === Number(valor('N° de Matrícula')); })[0];
  if (!certo) return 'matrícula mudou';
  if (certo.nome !== normalizar_(valor('Nome Completo'))) return 'nome diferente da base';
  if (certo.admissao.slice(0, 5) !== valor('Data de Admissão').slice(0, 5)) return 'data de admissão diferente da base';
  return '';
}

function colunas_(titulos) {
  const lista = titulos.map(normalizar_);
  return function (titulo) {
    const i = lista.indexOf(normalizar_(titulo));
    if (i < 0) throw new Error('Coluna não encontrada: ' + titulo);
    return i;
  };
}

function textoGrafica_(quantidade) {
  return [
    'Olá! Tudo bem?',
    '',
    'Segue em anexo a planilha com ' + quantidade + ' crachás da Empresa Exemplo para impressão. Os dados já foram conferidos.',
    '',
    'A foto de cada pessoa está no link da coluna "FOTO para crachá". Para abrir, entre com a conta do Google que já tem acesso à pasta das fotos.',
    '',
    'Podem confirmar o recebimento e nos passar o valor e o prazo de entrega, por favor? Assim conseguimos avisar as lojas.',
    '',
    'Atenciosamente,',
    '',
    'Recursos Humanos',
    'Empresa Exemplo'
  ].concat(CONFIG.TELEFONE ? ['Contato: ' + CONFIG.TELEFONE] : []).join('\n');
}
