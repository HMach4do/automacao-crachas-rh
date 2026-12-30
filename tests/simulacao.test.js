// Simula a planilha, o relógio e o e-mail do Google para testar o script fora do Apps Script.
// Uso: node --test
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const TITULOS = ['Carimbo de data/hora', 'STATUS', 'Nome Completo', 'CPF', 'N° de Matrícula', 'Data de Admissão', 'Nome para Crachá',
  'Função', 'Filial', 'FOTO para crachá', 'Aproximação', 'Motivo da Solicitação', 'Endereço de e-mail', 'Solicitação'];

function criar(quantidade, agora = '2027-01-05T10:00:00-03:00', emissao = '04/01/2027') {
  const pedidos = [TITULOS.slice()];
  const avisos = [['Carimbo', 'Nome', 'Motivo', 'Situação', 'Dados', 'Gráfica', 'Dúvida']];
  const base = [['BASE'], ['Emissão:' + emissao + ' 08:00:00'], ['Empresa', 'Código', 'Funcionário', 'Admissão', 'Cargo', 'Situação', 'CPF']];
  const cpf = i => String(10000000000 + i);
  for (let i = 0; i < 600; i++) base.push(['10', String(100 + i), 'PESSOA ' + i, '04/01/2027', 'VENDEDOR', 'ATIVIDADE NORMAL', cpf(i)]);
  for (let i = 0; i < quantidade; i++) {
    pedidos.push(['c' + i, '', 'PESSOA ' + i, cpf(i), String(100 + i).padStart(4, '0'), '04/01/2027', 'PESSOA ' + i, 'VENDEDOR',
      '0010 - LOJA', 'https://drive.google.com/open?id=' + i, 'NÃO', '1ª Via', 'p' + i + '@exemplo.com.br', '']);
    avisos.push(['c' + i, 'PESSOA ' + i, 'OK', 'Enviado', 'OK', '', '']);
  }
  const folha = g => ({
    getLastRow: () => g.length,
    getDataRange: () => ({ getDisplayValues: () => g.map(l => TITULOS.map((_, i) => String(l[i] ?? ''))) }),
    getRange: (l, c, n = 1, m = 1) => (l === 'A2' ? { getDisplayValue: () => g[1][0] } : {
      getDisplayValues: () => g.slice(l - 1, l - 1 + n).map(x => Array.from({ length: m }, (_, i) => String(x[c - 1 + i] ?? ''))),
      setValue(v) { g[l - 1][c - 1] = Object.prototype.toString.call(v) === '[object Date]' ? 'DATA' : v; return this; },
      setNumberFormat() { return this; }
    })
  });
  const mundo = { pedidos, avisos, base, emails: [], memoria: {}, agora: new Date(agora).getTime() };
  class Relogio extends Date { constructor(...a) { super(...(a.length ? a : [mundo.agora])); } }
  const local = d => new Date(d.getTime() - 3 * 3600000);
  const ctx = {
    console, Date: Relogio,
    SpreadsheetApp: {
      getActive: () => ({ getSheetByName: n => folha(n === 'Avisos de foto' ? avisos : pedidos), getUrl: () => 'https://planilha' }),
      openById: () => ({ getSheetByName: () => folha(base) }), flush() {}
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    MailApp: { getRemainingDailyQuota: () => 100, sendEmail: m => mundo.emails.push(m) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => mundo.memoria[k] || null, setProperty: (k, v) => { mundo.memoria[k] = v; } }) },
    Utilities: {
      formatDate: (d, _, f) => { const x = local(d), iso = x.toISOString(); return f === 'u' ? String(x.getUTCDay() || 7) : f === 'H' ? String(x.getUTCHours()) : f.startsWith('yyyy') ? iso.slice(0, 10) : iso.slice(8, 10) + '/' + iso.slice(5, 7) + '/' + iso.slice(0, 4); },
      newBlob: (dados, tipo, nome) => ({ dados, nome }),
      zip: partes => ({ partes, setContentType() { return this; }, setName(n) { this.nome = n; return this; } })
    }
  };
  vm.createContext(ctx);
  const src = path.join(__dirname, '../src');
  for (const f of fs.readdirSync(src).filter(f => f.endsWith('.gs'))) vm.runInContext(fs.readFileSync(path.join(src, f), 'utf8'), ctx);
  mundo.rodar = () => ctx.enviarAvisosPendentes();
  return mundo;
}

test('só aprova quando a foto e os dados estão conferidos', () => {
  const casos = [['OK', 'OK', '', /foi aprovada/], ['OK', 'Aguardando lista: x', ''], ['OK', 'Verificar: x', ''], ['NOVA FOTO', 'OK', ''],
    ['ESCURA', 'Aguardando lista: x', 'Falta Dados', /nova foto/], ['OK', 'Não cadastrado: x', 'Falta Dados', /não foi aprovada/]];
  casos.forEach(([foto, dados, status, assunto]) => {
    const m = criar(1);
    m.pedidos[1][1] = status;
    m.avisos[1] = ['c0', 'PESSOA 0', foto, '', dados, '', 'Perguntado'];
    m.rodar(); m.rodar();
    assert.equal(m.emails.length, assunto ? 1 : 0, foto + ' + ' + dados);
    if (assunto) assert.match(m.emails[0].subject, assunto);
  });
});

test('com 19 pedidos prontos, nada vai para a gráfica', () => {
  const m = criar(19); m.rodar();
  assert.equal(m.emails.length, 0);
});

test('com 20, envia uma vez, muda o status e põe a data', () => {
  const m = criar(20); m.rodar(); m.rodar();
  assert.equal(m.emails.length, 1);
  assert.equal(m.emails[0].to, 'grafica@exemplo.com.br');
  assert.ok(m.pedidos.slice(1).every(l => l[1] === 'Nova solicitação' && l[13] === 'DATA'));
});

test('quem foi desligado segura o lote e vira pergunta', () => {
  const m = criar(20); m.base[5][5] = '0 - DEMITIDO'; m.rodar(); m.rodar();
  assert.equal(m.emails.length, 1);
  assert.equal(m.emails[0].to, 'responsavel@exemplo.com.br');
  assert.match(m.emails[0].body, /demitido/);
  assert.equal(m.pedidos[1][1], '');
});

test('depois de CONFIRMADO por uma pessoa, o lote segue', () => {
  const m = criar(20); m.base[5][5] = '0 - DEMITIDO'; m.avisos[3][4] = 'CONFIRMADO'; m.rodar();
  assert.equal(m.emails[0].to, 'grafica@exemplo.com.br');
});

test('foto recusada gera e-mail com o motivo', () => {
  const m = criar(1); m.pedidos[1][1] = 'Falta Dados'; Object.assign(m.avisos[1], { 2: 'ESCURA, TREMIDA', 3: '' }); m.rodar();
  assert.equal(m.emails[0].to, 'p0@exemplo.com.br');
  assert.match(m.emails[0].body, /escura[\s\S]*tremida/);
});

test('foto em dúvida vai para uma pessoa decidir, não para quem pediu', () => {
  const m = criar(1); Object.assign(m.avisos[1], { 2: 'DUVIDA', 3: '' }); m.rodar();
  assert.deepEqual(m.emails.map(e => e.to), ['responsavel@exemplo.com.br']);
});

test('relatório: pede na segunda, cobra na terça e para quando chega', () => {
  const m = criar(1, '2027-01-11T08:05:00-03:00', '04/01/2027'); m.rodar(); m.rodar();
  assert.deepEqual(m.emails.map(e => e.subject.slice(0, 8)), ['Relatóri']);
  m.agora = new Date('2027-01-12T08:05:00-03:00').getTime(); m.rodar();
  assert.match(m.emails[1].subject, /^Lembrete/);
  m.base[1][0] = 'Emissão:12/01/2027 09:00:00'; m.agora = new Date('2027-01-13T08:05:00-03:00').getTime(); m.rodar();
  assert.equal(m.emails.length, 2);
});
