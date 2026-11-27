/** Sistem Presensi & Manajemen Santri - backend Google Sheet.
 *  Pasang di spreadsheet: Extensions > Apps Script. File HTML bernama "index". */
const H = {
  Santri: ['id', 'nama', 'kelas', 'kamar'],
  Presensi: ['tanggal', 'id', 'nama', 'status', 'jam', 'sumber'],
  Pengaturan: ['kunci', 'nilai']
};
const TZ = () => Session.getScriptTimeZone();

const API_FN = ['getData', 'login', 'markPresent', 'seedSantri', 'saveSantri', 'saveSettings', 'saveDay'];

/** Mode GitHub Pages: halaman memanggil fungsi di atas lewat POST (teks JSON). */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (API_FN.indexOf(req.fn) < 0) throw new Error('Fungsi tidak dikenal');
    out = { ok: true, data: this[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Presensi & Manajemen Santri')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sh_(n) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(n);
  if (!s) {
    s = ss.insertSheet(n);
    s.getRange(1, 1, s.getMaxRows(), H[n].length).setNumberFormat('@'); // simpan sebagai teks
    s.appendRow(H[n]);
    s.setFrozenRows(1);
  }
  return s;
}
function rows_(n) { const v = sh_(n).getDataRange().getValues(); v.shift(); return v; }
function tgl_(x) { return x instanceof Date ? Utilities.formatDate(x, TZ(), 'yyyy-MM-dd') : String(x); }
function jam_(x) { return x instanceof Date ? Utilities.formatDate(x, TZ(), 'HH:mm') : String(x); }
function write_(s, rows) { if (rows.length) s.getRange(s.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows); }
function clear_(s, cols) { if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, cols).clearContent(); }
function pin_() { const r = rows_('Pengaturan').find(x => x[0] === 'pin'); return r ? String(r[1]) : '1828'; }
function auth_(p) { if (String(p) !== pin_()) throw new Error('PIN salah'); }
function locked_(fn) { const l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }

/** Dibaca terminal & admin. PIN tidak pernah dikirim ke browser. */
function getData() {
  const set = { ponpes: 'PP. APIS AL IDRISY 2 JEMBER', alamat: 'Jember, Jawa Timur', pengasuh: '', pengurus: '' };
  rows_('Pengaturan').forEach(r => { if (r[0] !== 'pin') set[r[0]] = String(r[1]); });
  const santri = rows_('Santri').map(r => ({ id: String(r[0]), nama: String(r[1]), kelas: String(r[2]), kamar: String(r[3]) }));
  const log = {};
  rows_('Presensi').forEach(r => {
    const d = tgl_(r[0]);
    (log[d] = log[d] || {})[String(r[1])] = { s: String(r[3]), t: jam_(r[4]), src: String(r[5]) };
  });
  return { santri, set, log };
}

function login(p) { return String(p) === pin_(); }

/** Terminal santri: tanpa PIN. Tanggal & jam diambil dari server. */
function markPresent(id) {
  return locked_(() => {
    const nm = rows_('Santri').find(r => String(r[0]) === String(id));
    if (!nm) return 'tidak ditemukan';
    const now = new Date(), d = Utilities.formatDate(now, TZ(), 'yyyy-MM-dd'), t = Utilities.formatDate(now, TZ(), 'HH:mm');
    if (rows_('Presensi').some(r => tgl_(r[0]) === d && String(r[1]) === String(id))) return 'sudah ada';
    sh_('Presensi').appendRow([d, String(id), nm[1], 'H', t, 'terminal']);
    return 'ok';
  });
}

function seedSantri(list) { // hanya jika sheet Santri masih kosong
  locked_(() => { const s = sh_('Santri'); if (s.getLastRow() <= 1) write_(s, list.map(x => [x.id, x.nama, x.kelas, x.kamar])); });
}
function saveSantri(p, list) {
  auth_(p);
  locked_(() => { const s = sh_('Santri'); clear_(s, 4); write_(s, list.map(x => [x.id, x.nama, x.kelas, x.kamar])); });
}
function saveSettings(p, set) {
  auth_(p);
  locked_(() => {
    const pin = set.pin ? String(set.pin) : pin_(), s = sh_('Pengaturan');
    clear_(s, 2);
    write_(s, ['ponpes', 'alamat', 'pengasuh', 'pengurus'].map(k => [k, String(set[k] || '')]).concat([['pin', pin]]));
  });
}
function saveDay(p, tgl, m) { // ganti seluruh absensi satu tanggal
  auth_(p);
  locked_(() => {
    const s = sh_('Presensi'), nm = {};
    rows_('Santri').forEach(r => nm[String(r[0])] = r[1]);
    const keep = rows_('Presensi').filter(r => tgl_(r[0]) !== tgl).map(r => [tgl_(r[0]), r[1], r[2], r[3], jam_(r[4]), r[5]]);
    Object.keys(m).forEach(id => keep.push([tgl, id, nm[id] || id, m[id].s, m[id].t || '', m[id].src || 'admin']));
    clear_(s, 6); write_(s, keep);
  });
}
