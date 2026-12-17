/*************************************************************
 * 21_AuditLog.gs
 * Audit Log: mencatat & membaca histori aksi admin/user.
 * Sheet "AuditLog": [Timestamp, Username, Nama, Role, Aksi, Modul, Target, Detail].
 *
 * Cara pakai dari modul lain:
 *   catatAuditLog_(session, 'Approve', 'Pengajuan Izin', id, 'Disetujui admin');
 * session = { username, nama, role } dari verifySession_(token).
 *************************************************************/

const AUDIT_LOG_SHEET_NAME_ = 'AuditLog';
const AUDIT_LOG_HEADER_ = ['Timestamp', 'Username', 'Nama', 'Role', 'Aksi', 'Modul', 'Target', 'Detail'];
const AUDIT_LOG_DEFAULT_LIMIT_ = 300;
const AUDIT_LOG_MAX_LIMIT_ = 5000;

/** Pastikan sheet AuditLog ada dan header-nya benar. Aman dipanggil berkali-kali. */
function ensureAuditLogSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(AUDIT_LOG_SHEET_NAME_);
  if (!sheet) {
    sheet = ss.insertSheet(AUDIT_LOG_SHEET_NAME_);
    sheet.appendRow(AUDIT_LOG_HEADER_);
    return sheet;
  }
  const firstRow = sheet.getRange(1, 1, 1, AUDIT_LOG_HEADER_.length).getValues()[0];
  const isHeaderValid = firstRow[0] === 'Timestamp' && firstRow[1] === 'Username';
  if (!isHeaderValid) {
    sheet.insertRowBefore(1);
    sheet.getRange(1, 1, 1, AUDIT_LOG_HEADER_.length).setValues([AUDIT_LOG_HEADER_]);
  }
  return sheet;
}

/**
 * Catat satu baris histori. Dibungkus try-catch: bila pencatatan gagal, aksi
 * utama pengguna (mis. simpan jadwal) TETAP berhasil dan hanya masuk Logger.
 * Teks dari pengguna (nama, catatan, JSON setting) dijaga agar tidak menjadi
 * rumus dan tidak melewati batas panjang sel.
 */
function catatAuditLog_(session, aksi, modul, target, detail) {
  try {
    const sheet = ensureAuditLogSheet_();
    sheet.appendRow([
      new Date(),
      guardSheetText_((session && session.username) || ''),
      guardSheetText_((session && session.nama) || ''),
      guardSheetText_((session && session.role) || ''),
      guardSheetText_(aksi || ''),
      guardSheetText_(modul || ''),
      guardSheetText_(target || ''),
      guardSheetText_(detail || '')
    ]);
    try { CacheService.getScriptCache().remove(NOTIF_CACHE_KEY_); } catch (e2) {}   // notifikasi langsung memuat entri baru
  } catch (e) {
    Logger.log('Gagal mencatat audit log: ' + e.message);
  }
}

/* ---- Deskripsi perubahan sel yang mudah dibaca (nama karyawan, tanggal, dari -> jadi) ---- */

/** [1,2,3,5] -> "1-3, 5" */
function ringkasTanggal_(days1) {
  const d = days1.slice().sort((a, b) => a - b);
  const out = [];
  for (let i = 0; i < d.length; ) {
    let j = i;
    while (j + 1 < d.length && d[j + 1] === d[j] + 1) j++;
    out.push(j > i ? d[i] + '-' + d[j] : String(d[i]));
    i = j + 1;
  }
  return out.join(', ');
}

/**
 * changes: [{nama, day (0-based), lama, baru}] -> teks, mis.
 * "Nurul Anwar: tgl 1-5 P→MD, tgl 8 OFF→P | Dimas: tgl 3 (kosong)→S". Dipotong agar tidak kepanjangan.
 */
function deskripsiPerubahanSel_(changes, maxLen) {
  maxLen = maxLen || 380;
  const label = v => (v === '' || v === null || v === undefined) ? '(kosong)' : String(v).trim();
  const byNama = {}, order = [];
  changes.forEach(c => {
    const nama = String(c.nama || '').trim() || '(tanpa nama)';
    if (!byNama[nama]) { byNama[nama] = {}; order.push(nama); }
    const key = label(c.lama) + '\u2192' + label(c.baru);
    (byNama[nama][key] = byNama[nama][key] || []).push(Number(c.day) + 1);
  });
  const parts = [];
  let used = 0, shown = 0;
  for (let i = 0; i < order.length; i++) {
    const nama = order[i];
    const text = nama + ': ' + Object.keys(byNama[nama]).map(k => 'tgl ' + ringkasTanggal_(byNama[nama][k]) + ' ' + k).join(', ');
    if (shown > 0 && used + text.length > maxLen) break;
    parts.push(text); used += text.length + 3; shown++;
  }
  let s = parts.join(' | ');
  if (shown < order.length) s += ' | dan ' + (order.length - shown) + ' karyawan lainnya';
  return s;
}

/** Baca nama + nilai lama sel-sel yang akan diubah. items: [{row, day, kode}]. Gagal -> []. Panggil SEBELUM menulis. */
function bacaPerubahanSel_(sheet, items) {
  try {
    const first = CONFIG.DATA_START_ROW;
    const n = getLastEmployeeRow_(sheet) - first + 1;
    if (n <= 0) return [];
    const names = sheet.getRange(first, 2, n, 1).getValues();
    const grid = sheet.getRange(first, CONFIG.FIRST_DAY_COL, n, getDayColCount_(sheet)).getValues();
    return items.map(it => ({
      nama: names[it.row - first] ? names[it.row - first][0] : '',
      day: it.day,
      lama: grid[it.row - first] ? grid[it.row - first][it.day] : '',
      baru: it.kode
    }));
  } catch (e) { return []; }
}

function labelPeriodeSheet_(sheet) {
  try { return String(sheet.getRange(2, 1).getValue() || '').trim(); } catch (e) { return ''; }
}

/** "yyyy-MM-dd" -> Date jam 00:00 WAKTU LOKAL script; null bila kosong; error bila format salah. */
function parseAuditFilterDate_(text, label) {
  if (!text) return null;
  const m = String(text).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) throw new Error('Format ' + label + ' tidak valid (harus yyyy-MM-dd).');
  return new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
}

/**
 * Super Admin saja. filter = { modul: 'ALL'|string, tanggalMulai: 'yyyy-MM-dd'|null,
 * tanggalAkhir: 'yyyy-MM-dd'|null, limit: number }. Hasil diurutkan terbaru di atas.
 */
function getAuditLog(token, filter) {
  requireSuperAdmin_(token, 'Hanya Super Admin yang boleh melihat Audit Log.');

  filter = filter || {};
  const sheet = ensureAuditLogSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { logs: [], modulList: [], total: 0 };

  const data = sheet.getRange(2, 1, lastRow - 1, AUDIT_LOG_HEADER_.length).getValues();

  const tglMulai = parseAuditFilterDate_(filter.tanggalMulai, 'tanggal mulai');
  const tglAkhir = parseAuditFilterDate_(filter.tanggalAkhir, 'tanggal akhir');
  if (tglAkhir) tglAkhir.setHours(23, 59, 59, 999);

  const modulSet = {};
  const rows = [];

  data.forEach(function (r) {
    const ts = r[0], modul = r[5];

    if (modul) modulSet[modul] = true;
    if (filter.modul && filter.modul !== 'ALL' && modul !== filter.modul) return;
    if (tglMulai && ts < tglMulai) return;
    if (tglAkhir && ts > tglAkhir) return;

    rows.push({
      timestamp: ts instanceof Date ? ts.toISOString() : ts,
      username: r[1],
      nama: r[2],
      role: r[3],
      aksi: r[4],
      modul: modul,
      target: r[6],
      detail: r[7]
    });
  });

  rows.sort(function (a, b) { return new Date(b.timestamp) - new Date(a.timestamp); });

  const limit = Math.min(parseInt(filter.limit, 10) || AUDIT_LOG_DEFAULT_LIMIT_, AUDIT_LOG_MAX_LIMIT_);
  return {
    logs: rows.slice(0, limit),
    modulList: Object.keys(modulSet).sort(),
    total: rows.length
  };
}
