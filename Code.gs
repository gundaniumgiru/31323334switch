/**
 * Penerima unggahan: Misi Museum Pancasila Sakti (PKBM Windsor Cibubur)
 *
 * LANGKAH:
 * 1. Buka script.google.com > Proyek baru > tempel seluruh kode ini (ganti isi Code.gs).
 * 2. Pilih fungsi "setup" lalu klik Jalankan. Setujui izin akses Drive dan Sheets.
 *    Folder "Tugas Lubang Buaya 10 Des 2026" dan Sheet "Rekap Tugas Lubang Buaya" dibuat otomatis.
 * 3. Klik Terapkan (Deploy) > Deployment baru > jenis "Aplikasi web".
 *      Jalankan sebagai: Saya
 *      Yang memiliki akses: Siapa saja
 * 4. Salin URL aplikasi web (berakhiran /exec) dan tempel ke CONFIG.API_URL di index.html.
 * 5. Setiap kode ini diubah, buat Deployment baru (atau "Kelola deployment" > edit > versi baru).
 */

var JENJANG_OK = { SD: 1, SMP: 1, SMA: 1 };
var HEADERS = ['ID', 'Diperbarui', 'Jenjang', 'Kelas', 'Nama', 'Skor otomatis', 'Misi selesai', 'Video dikirim ke grup', 'Folder Drive'];

function setup() {
  var props = PropertiesService.getScriptProperties();
  var folderId = props.getProperty('FOLDER_ID');
  if (!folderId) {
    folderId = DriveApp.createFolder('Tugas Lubang Buaya 10 Des 2026').getId();
    props.setProperty('FOLDER_ID', folderId);
  }
  var ssId = props.getProperty('SHEET_ID');
  if (!ssId) {
    var ss = SpreadsheetApp.create('Rekap Tugas Lubang Buaya');
    ssId = ss.getId();
    props.setProperty('SHEET_ID', ssId);
    var sh = ss.getSheets()[0];
    sh.setName('Rekap');
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    DriveApp.getFileById(ssId).moveTo(DriveApp.getFolderById(folderId));
  }
  Logger.log('Folder: ' + DriveApp.getFolderById(folderId).getUrl());
  Logger.log('Sheet : ' + SpreadsheetApp.openById(ssId).getUrl());
}

function doGet() {
  return out_({ ok: true, pesan: 'Penerima aktif' });
}

function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    validate_(d);
    if (d.action === 'photo') return out_(savePhoto_(d));
    if (d.action === 'answers') return out_(saveAnswers_(d));
    return out_({ ok: false, error: 'aksi tidak dikenal' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function validate_(d) {
  if (!d || !/^[A-Za-z0-9-]{8,64}$/.test(String(d.id))) throw new Error('id tidak valid');
  if (!JENJANG_OK[d.jenjang]) throw new Error('jenjang tidak valid');
  if (!/^\d{1,2}$/.test(String(d.kelas))) throw new Error('kelas tidak valid');
  if (!d.nama || String(d.nama).length > 80) throw new Error('nama tidak valid');
}

function clean_(s) {
  return String(s).replace(/[\\\/:*?"<>|\r\n]/g, '').replace(/\s+/g, ' ').trim().substring(0, 40) || 'Tanpa nama';
}

function getOrCreate_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

// Folder per anak: Jenjang / Kelas X / Nama - xxxx
function kidFolder_(d) {
  var cache = CacheService.getScriptCache();
  var ck = 'f_' + d.id;
  var cached = cache.get(ck);
  if (cached) {
    try { return DriveApp.getFolderById(cached); } catch (e) { /* lanjut cari ulang */ }
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var root = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
    var f = getOrCreate_(getOrCreate_(getOrCreate_(root, d.jenjang), 'Kelas ' + d.kelas), clean_(d.nama) + ' - ' + String(d.id).substring(0, 4));
    cache.put(ck, f.getId(), 21600);
    return f;
  } finally {
    lock.releaseLock();
  }
}

function replaceFile_(folder, name, blob) {
  var it = folder.getFilesByName(name);
  while (it.hasNext()) it.next().setTrashed(true);
  return folder.createFile(blob);
}

function savePhoto_(d) {
  if (!/^\d{2}_[A-Za-z0-9_]+\.jpg$/.test(String(d.filename))) throw new Error('nama file tidak valid');
  var bytes = Utilities.base64Decode(String(d.data));
  if (bytes.length > 3 * 1024 * 1024) throw new Error('foto terlalu besar');
  var folder = kidFolder_(d);
  replaceFile_(folder, d.filename, Utilities.newBlob(bytes, 'image/jpeg', d.filename));
  return { ok: true };
}

function saveAnswers_(d) {
  var folder = kidFolder_(d);
  replaceFile_(folder, 'jawaban.txt', Utilities.newBlob(String(d.text || ''), 'text/plain', 'jawaban.txt'));
  var s = d.summary || {};
  var row = [
    d.id, new Date(), d.jenjang, 'Kelas ' + d.kelas, d.nama,
    (s.score || 0) + '/' + (s.max || 0),
    (s.done || 0) + '/' + (s.total || 0),
    s.video || 0,
    folder.getUrl()
  ];
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    var sh = ss.getSheetByName('Rekap');
    var f = sh.getRange('A:A').createTextFinder(d.id).matchEntireCell(true).findNext();
    if (f) sh.getRange(f.getRow(), 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}
