const PASSWORD = 'ganti-password-ini';

function sheet_(name) {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function out_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function readForm_() {
  const s = sheet_('_config'), n = s.getLastRow();
  if (!n) return { title: 'Form Baru', desc: '', items: [] };
  return JSON.parse(s.getRange(1, 1, n, 1).getValues().map(r => r[0].slice(1)).join(''));
}
function doGet() {
  return out_(readForm_());
}
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const body = JSON.parse(e.postData.contents);
    if (body.action === 'save') {
      if (body.password !== PASSWORD) throw new Error('Password salah');
      const chunks = JSON.stringify(body.form).match(/[\s\S]{1,45000}/g);
      const s = sheet_('_config');
      s.clear();
      s.getRange(1, 1, chunks.length, 1).setValues(chunks.map(c => ['~' + c]));
    } else {
      saveAnswer_(body.answers);
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ error: err.message });
  } finally {
    lock.releaseLock();
  }
}
function safe_(v) {
  v = String(v || '').slice(0, 45000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
function upload_(dataUrl) {
  if (!dataUrl) return '';
  if (dataUrl.indexOf('data:image/jpeg;base64,') !== 0 || dataUrl.length > 3000000) throw new Error('File tidak valid');
  const folders = DriveApp.getFoldersByName('Upload Form');
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('Upload Form');
  const bytes = Utilities.base64Decode(dataUrl.split(',')[1]);
  return folder.createFile(Utilities.newBlob(bytes, 'image/jpeg', Date.now() + '.jpg')).getUrl();
}
// Tiap pertanyaan punya kolom sendiri (ditandai lewat catatan di header)
function saveAnswer_(answers) {
  const s = sheet_('Jawaban');
  if (!s.getLastRow()) s.getRange(1, 1).setValue('Waktu');
  const ids = s.getRange(1, 1, 1, s.getLastColumn()).getNotes()[0];
  const row = [new Date()];
  readForm_().items
    .filter(q => ['header', 'sub', 'info', 'image'].indexOf(q.type) < 0)
    .forEach(q => {
      let c = ids.indexOf(q.id);
      if (c < 0) {
        c = ids.push(q.id) - 1;
        if (c >= s.getMaxColumns()) s.insertColumnAfter(s.getMaxColumns());
        s.getRange(1, c + 1).setNote(q.id);
      }
      s.getRange(1, c + 1).setValue(safe_(q.label));
      row[c] = q.type === 'file' ? upload_(answers[q.id]) : safe_(answers[q.id]);
    });
  for (let i = 0; i < ids.length; i++) if (row[i] === undefined) row[i] = '';
  s.appendRow(row);
}
