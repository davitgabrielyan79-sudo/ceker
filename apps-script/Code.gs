/**
 * Չեկերի գրանցամատյան — Google Apps Script
 * Տվյալները պահվում են այս Google Sheet-ում («Չեկեր» թերթ),
 * լուսանկարները՝ Google Drive-ի «Չեկերի լուսանկարներ» թղթապանակում։
 */

const SHEET_NAME = 'Չեկեր';
const FOLDER_NAME = 'Չեկերի լուսանկարներ';
const HEADERS = ['ID', 'Ավելացվել է', 'Չեկի համար', 'Ամսաթիվ', 'Գումար', 'Նշում', 'Ավելացրել է', 'Լուսանկար ID', 'Լուսանկարի հղում'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Չեկերի գրանցամատյան')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** API GitHub-ի կայքի համար (POST, JSON) */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.action === 'list') out = { ok: true, data: getReceipts() };
    else if (req.action === 'save') out = { ok: true, data: saveReceipt(req.data || {}) };
    else throw new Error('Անհայտ գործողություն');
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) {}
  }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

/** Նոր չեկ */
function saveReceipt(r) {
  const number = String(r.number || '').trim();
  if (!number) throw new Error('Չեկի համարը պարտադիր է');
  if (!r.image) throw new Error('Չեկի լուսանկարը պարտադիր է');

  const id = Utilities.getUuid();
  const blob = Utilities.newBlob(Utilities.base64Decode(r.image), r.mime || 'image/jpeg',
    'chek_' + number.replace(/[^\w\-]+/g, '_') + '_' + id.slice(0, 8) + '.jpg');
  const file = folder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const amount = r.amount === '' || r.amount == null ? '' : Number(r.amount);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet_().appendRow([id, new Date(), "'" + number, r.date || '', amount,
      String(r.note || '').trim(), String(r.name || '').trim(), file.getId(), file.getUrl()]);
  } finally {
    lock.releaseLock();
  }
  return { id: id };
}

/** Բոլոր չեկերը (նորերը վերևում) */
function getReceipts() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getRange(2, 1, n, HEADERS.length).getValues()
    .filter(v => v[0])
    .map(v => ({
      id: String(v[0]),
      created: v[1] instanceof Date ? Utilities.formatDate(v[1], tz, 'dd.MM.yyyy HH:mm') : String(v[1]),
      ts: v[1] instanceof Date ? v[1].getTime() : 0,
      number: String(v[2]),
      date: v[3] instanceof Date ? Utilities.formatDate(v[3], tz, 'yyyy-MM-dd') : String(v[3]),
      amount: v[4] === '' ? null : Number(v[4]),
      note: String(v[5]),
      name: String(v[6]),
      fileId: String(v[7])
    }))
    .reverse();
}
