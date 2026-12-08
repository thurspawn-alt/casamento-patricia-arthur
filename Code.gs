const SHEET_NAME = 'Confirmacoes';

function doGet(e) {
  const sheet = getOrCreateSheet();
  const data = sheet.getDataRange().getValues();
  const rows = data.slice(1).map(r => ({
    id: String(r[0]),
    createdAt: Number(r[1]) || Date.now(),
    attending: r[2] === 'Sim',
    mainName: String(r[3] || ''),
    totalPeople: Number(r[4]) || 0,
    allGuests: r[5] ? String(r[5]).split(' | ') : [],
    companions: r[5] ? String(r[5]).split(' | ').slice(1) : [],
    phone: String(r[6] || ''),
    giftTitle: String(r[7] || ''),
    giftAmount: Number(r[8]) || 0,
    message: String(r[9] || '')
  }));
  return ContentService.createTextOutput(JSON.stringify({ status: 'ok', rows }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const sheet = getOrCreateSheet();
  const body = JSON.parse(e.postData.contents);

  if (body.action === 'delete') {
    const data = sheet.getDataRange().getValues();
    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][0]) === String(body.id)) {
        sheet.deleteRow(i + 1);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ status: 'deleted' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  sheet.appendRow([
    String(body.id || Date.now()),
    body.createdAt || Date.now(),
    body.attending ? 'Sim' : 'Não',
    body.mainName || '',
    body.totalPeople || 0,
    (body.allGuests || []).join(' | '),
    body.phone || '',
    body.giftTitle || '',
    body.giftAmount || 0,
    body.message || ''
  ]);

  return ContentService.createTextOutput(JSON.stringify({ status: 'saved' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'ID', 'Timestamp', 'Vai?', 'Nome Principal', 'Qtd Pessoas',
      'Todos os Nomes', 'Telefone', 'Presente Escolhido', 'Valor Sugerido (R$)', 'Recado'
    ]);
    sheet.getRange('1:1').setFontWeight('bold');
  }
  return sheet;
}

