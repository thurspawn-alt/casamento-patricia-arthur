const SHEET_NAME = 'Confirmacoes';

// Public health check exposes no guest data.
function doGet() {
  return jsonResponse_({ status: 'ok' });
}

// The public endpoint accepts RSVP submissions only. Guest rows remain private
// in the spreadsheet; there is no public list or delete operation.
function doPost(e) {
  if (!e || !e.postData || !e.postData.contents) {
    return jsonResponse_({ status: 'error', message: 'Missing request body' });
  }

  let body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return jsonResponse_({ status: 'error', message: 'Invalid JSON' });
  }

  const mainName = cleanText_(body.mainName, 120);
  if (!mainName) {
    return jsonResponse_({ status: 'error', message: 'Name is required' });
  }

  const attending = body.attending === true;
  const allGuests = attending && Array.isArray(body.allGuests)
    ? body.allGuests.slice(0, 10).map(name => cleanText_(name, 120)).filter(Boolean)
    : [];
  const totalPeople = attending ? Math.max(1, Math.min(10, allGuests.length || 1)) : 0;
  const giftAmount = Number(body.giftAmount);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOrCreateSheet_();
    sheet.appendRow([
      cleanText_(body.id, 80) || String(Date.now()),
      Number(body.createdAt) || Date.now(),
      attending ? 'Sim' : 'Não',
      mainName,
      totalPeople,
      allGuests.join(' | '),
      cleanText_(body.phone, 40),
      cleanText_(body.giftTitle, 160),
      Number.isFinite(giftAmount) && giftAmount > 0 ? giftAmount : 0,
      cleanText_(body.message, 500)
    ].map(safeCell_));
  } finally {
    lock.releaseLock();
  }

  return jsonResponse_({ status: 'saved' });
}

function getOrCreateSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = spreadsheet.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'ID', 'Timestamp', 'Vai?', 'Nome Principal', 'Qtd Pessoas',
      'Todos os Nomes', 'Telefone', 'Presente Escolhido',
      'Valor Sugerido (R$)', 'Recado'
    ]);
    sheet.getRange('1:1').setFontWeight('bold');
  }
  return sheet;
}

function cleanText_(value, maxLength) {
  return String(value == null ? '' : value).replace(/[\u0000-\u001F\u007F]/g, ' ').trim().slice(0, maxLength);
}

function safeCell_(value) {
  const text = String(value == null ? '' : value);
  return /^[=+@\-]/.test(text) ? "'" + text : text;
}

function jsonResponse_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

