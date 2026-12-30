// Monta o arquivo do Excel na hora, sem salvar nada no Drive.
function montarPlanilha_(linhas, nome) {
  const tipo = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  return Utilities.zip(partesPlanilha_(linhas).map(function (p) {
    return Utilities.newBlob(p[1], 'application/xml', p[0]);
  }), nome).setContentType(tipo).setName(nome);
}

// Mesmo modelo da planilha "Crachá": cabeçalho roxo, Calibri e link clicável na foto.
function partesPlanilha_(linhas) {
  const topo = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const ns = 'http://schemas.openxmlformats.org/';
  const doc = ns + 'officeDocument/2006/relationships';
  const folha = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  const esc = function (t) {
    return String(t).replace(/[\u0000-\u001f]/g, ' ').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  };
  const larguras = [48, 16, 17, 18, 28, 32, 36, 70, 14];
  const links = [];
  const corpo = linhas.map(function (l, i) {
    return '<row r="' + (i + 1) + '" ht="15" customHeight="1">' + l.map(function (v, j) {
      const celula = String.fromCharCode(65 + j) + (i + 1);
      const link = i && /^https:\/\//.test(v);
      if (link) links.push([celula, v]);
      const estilo = i === 0 ? 1 : link ? 4 : j === 0 ? 2 : 3;
      return '<c r="' + celula + '" s="' + estilo + '" t="inlineStr"><is><t>' + esc(v) + '</t></is></c>';
    }).join('') + '</row>';
  }).join('');
  const xf = function (fonte, fundo, horizontal) {
    return '<xf numFmtId="49" fontId="' + fonte + '" fillId="' + fundo + '" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"' + (horizontal ? ' horizontal="center"' : '') + '/></xf>';
  };
  return [
    ['[Content_Types].xml', topo + '<Types xmlns="' + ns + 'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' + folha + 'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="' + folha + 'worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="' + folha + 'styles+xml"/></Types>'],
    ['_rels/.rels', topo + '<Relationships xmlns="' + ns + 'package/2006/relationships"><Relationship Id="rId1" Type="' + doc + '/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
    ['xl/workbook.xml', topo + '<workbook xmlns="' + ns + 'spreadsheetml/2006/main" xmlns:r="' + doc + '"><sheets><sheet name="Planilha1" sheetId="1" r:id="rId1"/></sheets></workbook>'],
    ['xl/_rels/workbook.xml.rels', topo + '<Relationships xmlns="' + ns + 'package/2006/relationships"><Relationship Id="rId1" Type="' + doc + '/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="' + doc + '/styles" Target="styles.xml"/></Relationships>'],
    ['xl/styles.xml', topo + '<styleSheet xmlns="' + ns + 'spreadsheetml/2006/main"><fonts count="3"><font><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><u/><sz val="10"/><color rgb="FF0563C1"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF7030A0"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' + xf(1, 2, true) + xf(0, 0, false) + xf(0, 0, true) + xf(2, 0, true) + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'],
    ['xl/worksheets/sheet1.xml', topo + '<worksheet xmlns="' + ns + 'spreadsheetml/2006/main" xmlns:r="' + doc + '"><cols>' + larguras.map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') + '</cols><sheetData>' + corpo + '</sheetData>' + (links.length ? '<hyperlinks>' + links.map(function (k, i) { return '<hyperlink ref="' + k[0] + '" r:id="rId' + (i + 1) + '"/>'; }).join('') + '</hyperlinks>' : '') + '</worksheet>'],
    ['xl/worksheets/_rels/sheet1.xml.rels', topo + '<Relationships xmlns="' + ns + 'package/2006/relationships">' + links.map(function (k, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="' + doc + '/hyperlink" Target="' + esc(k[1]) + '" TargetMode="External"/>'; }).join('') + '</Relationships>']
  ];
}

// Manda um exemplo só para o RH, com os 5 últimos pedidos já solicitados. Não altera a planilha.
function enviarTesteGrafica() {
  const d = SpreadsheetApp.getActive().getSheetByName(CONFIG.ABA_PEDIDOS).getDataRange().getDisplayValues();
  const col = colunas_(d[0]);
  const linhas = d.slice(1).filter(function (l) { return l[col('STATUS')].trim() === 'Nova solicitação'; }).slice(-5)
    .map(function (l) { return GRAFICA.COLUNAS.map(function (t) { return l[col(t)].trim(); }); });
  MailApp.sendEmail({
    to: CONFIG.EMAIL_DE_TESTE, name: CONFIG.NOME_REMETENTE, replyTo: CONFIG.RESPONDER_PARA,
    subject: 'TESTE - Solicitação de crachás - Empresa Exemplo',
    body: textoGrafica_(linhas.length),
    attachments: [montarPlanilha_([GRAFICA.COLUNAS].concat(linhas), 'TESTE Solicitacao de crachas.xlsx')]
  });
  avisar_('Teste do pedido à gráfica enviado para ' + CONFIG.EMAIL_DE_TESTE);
}

// Só confere se a planilha consegue ler a base. Não altera nem envia nada.
function testarBase() {
  console.log(Object.keys(lerBase_()).length + ' pessoas na base');
}
