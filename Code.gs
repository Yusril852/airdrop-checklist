/**
 * Airdrop Checklist - backend Google Apps Script.
 * Database: Google Sheet (tab "Airdrop").
 * Dua jalur masuk data dari Telegram:
 *  1) Impor riwayat (JSON export Telegram / tempel teks) lewat UI.
 *  2) Webhook bot Telegram untuk postingan baru (opsional, lihat setWebhook).
 */

var SHEET_NAME = 'Airdrop';
var HEAD = ['id', 'tanggal', 'judul', 'link', 'isi', 'sumber', 'status', 'catatan', 'dibuat', 'selesai'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Airdrop Checklist')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- Webhook Telegram (opsional) ---------- */

function doPost(e) {
  try {
    var body = {};
    try { body = JSON.parse(e.postData.contents); } catch (x) {}
    // Panggilan API dari halaman yang di-host di luar Apps Script (mis. GitHub Pages)
    if (body && body.action) return api_(body);
    var key = PropertiesService.getScriptProperties().getProperty('WEBHOOK_KEY');
    if (!key || !e.parameter || e.parameter.key !== key) return ok_('forbidden');
    var u = body;
    var m = u.channel_post || u.message;
    if (!m) return ok_('skip');
    var text = m.text || m.caption || '';
    if (!text) return ok_('empty');
    var ents = m.entities || m.caption_entities || [];
    var links = [];
    ents.forEach(function (en) {
      if (en.type === 'url') links.push(text.substr(en.offset, en.length));
      if (en.type === 'text_link' && en.url) links.push(en.url);
    });
    var chat = (m.chat && (m.chat.username || m.chat.title || m.chat.id)) || 'telegram';
    addItems([{
      id: 'tg-' + m.chat.id + '-' + m.message_id,
      tanggal: Utilities.formatDate(new Date(m.date * 1000), 'Asia/Jakarta', 'yyyy-MM-dd'),
      judul: firstLine_(text),
      link: uniq_(links).join('\n'),
      isi: text,
      sumber: 'tg:' + chat
    }]);
    return ok_('saved');
  } catch (err) {
    return ok_('error: ' + err);
  }
}

/**
 * Jalankan SEKALI dari editor setelah isi Script Properties:
 * BOT_TOKEN, WEBAPP_URL (URL /exec hasil deploy), WEBHOOK_KEY (string acak bebas).
 * Bot harus jadi admin di channel/grup sumber airdrop.
 */
function setWebhook() {
  var p = PropertiesService.getScriptProperties();
  var token = p.getProperty('BOT_TOKEN');
  var url = p.getProperty('WEBAPP_URL');
  var key = p.getProperty('WEBHOOK_KEY');
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/setWebhook' +
    '?url=' + encodeURIComponent(url + '?key=' + key) +
    '&allowed_updates=' + encodeURIComponent('["channel_post","message"]'));
  Logger.log(res.getContentText());
}

/* ---------- API JSON untuk halaman di luar Apps Script (GitHub Pages) ---------- */
/** Wajib isi Script Property API_KEY (string acak panjang). Halaman mengirim kunci yang sama. */
function api_(b) {
  var key = PropertiesService.getScriptProperties().getProperty('API_KEY');
  if (!key) return json_({ ok: false, error: 'API_KEY belum diisi di Script Properties' });
  if (b.key !== key) return json_({ ok: false, error: 'Kunci akses salah' });
  var a = b.args || [];
  try {
    var data;
    switch (b.action) {
      case 'getAll': data = getAll(); break;
      case 'addItems': data = addItems(a[0]); break;
      case 'setStatus': data = setStatus(a[0], a[1]); break;
      case 'setNote': data = setNote(a[0], a[1]); break;
      case 'removeItem': data = removeItem(a[0]); break;
      default: return json_({ ok: false, error: 'aksi tidak dikenal' });
    }
    return json_({ ok: true, data: data });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- API untuk UI (google.script.run) ---------- */

function getAll() {
  var sh = sheet_();
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var rows = sh.getRange(2, 1, n, HEAD.length).getValues();
  return rows.map(function (r) {
    var o = {};
    HEAD.forEach(function (h, i) { o[h] = String(r[i]); });
    return o;
  });
}

/** Tambah banyak item. Item dengan id yang sudah ada dilewati. Return jumlah baru. */
function addItems(items) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_();
    var n = sh.getLastRow() - 1;
    var seen = {};
    if (n > 0) sh.getRange(2, 1, n, 1).getValues().forEach(function (r) { seen[String(r[0])] = 1; });
    var now = Utilities.formatDate(new Date(), 'Asia/Jakarta', "yyyy-MM-dd'T'HH:mm:ss");
    var rows = [];
    (items || []).forEach(function (it) {
      var id = it.id || hash_((it.tanggal || '') + '|' + (it.isi || it.judul || ''));
      if (seen[id]) return;
      seen[id] = 1;
      rows.push([
        id,
        it.tanggal || now.slice(0, 10),
        it.judul || firstLine_(it.isi || ''),
        it.link || '',
        it.isi || '',
        it.sumber || 'manual',
        it.status === 'sudah' ? 'sudah' : 'belum',
        it.catatan || '',
        now,
        ''
      ]);
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD.length).setValues(rows);
    return rows.length;
  } finally {
    lock.releaseLock();
  }
}

function setStatus(id, status) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var r = rowOf_(id);
    if (!r) return false;
    var sh = sheet_();
    // status: belum | proses (kuning) | sudah (hijau) | gagal (merah)
    var st = ['belum', 'proses', 'sudah', 'gagal'].indexOf(status) >= 0 ? status : 'belum';
    sh.getRange(r, 7).setValue(st);
    sh.getRange(r, 10).setValue(st === 'sudah' ? Utilities.formatDate(new Date(), 'Asia/Jakarta', "yyyy-MM-dd'T'HH:mm:ss") : '');
    return true;
  } finally {
    lock.releaseLock();
  }
}

function setNote(id, note) {
  var r = rowOf_(id);
  if (!r) return false;
  sheet_().getRange(r, 8).setValue(note || '');
  return true;
}

function removeItem(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var r = rowOf_(id);
    if (!r) return false;
    sheet_().deleteRow(r);
    return true;
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Helper ---------- */

function ss_() {
  var p = PropertiesService.getScriptProperties();
  var id = p.getProperty('SS_ID');
  if (id) return SpreadsheetApp.openById(id);
  var active = null;
  try { active = SpreadsheetApp.getActive(); } catch (e) {}
  if (active) { p.setProperty('SS_ID', active.getId()); return active; }
  var created = SpreadsheetApp.create('Airdrop Checklist DB');
  p.setProperty('SS_ID', created.getId());
  return created;
}

function sheet_() {
  var ss = ss_();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:J').setNumberFormat('@'); // teks polos, cegah konversi tanggal otomatis
  }
  return sh;
}

function rowOf_(id) {
  var sh = sheet_();
  var n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  var ids = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function firstLine_(text) {
  var l = String(text).split('\n').map(function (s) { return s.trim(); }).filter(Boolean)[0] || '(tanpa judul)';
  return l.length > 90 ? l.slice(0, 87) + '...' : l;
}

function uniq_(a) {
  return a.filter(function (x, i) { return x && a.indexOf(x) === i; });
}

function hash_(s) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8);
  return 'h-' + d.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('').slice(0, 16);
}

function ok_(msg) {
  return ContentService.createTextOutput(msg);
}
