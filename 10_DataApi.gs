/*************************************************************
 * 10_DataApi.gs
 * Agregasi data untuk web app: getAllData, ringkasan dashboard,
 * tren harian, dan sinkronisasi otomatis OFF Jadwal -> Realisasi.
 * Mendukung filter opsional per Department.
 *
 * Performa:
 *  - syncOffFromJadwal_ dibatasi max 1x per THROTTLE_SYNC_SEC.
 *  - hasil getAllDataInternal_ di-cache per department selama
 *    CACHE_ALLDATA_SEC. User lain bisa melihat data tersimpan dengan
 *    jeda sampai CACHE_ALLDATA_SEC detik (self-refresh di poll berikutnya).
 *************************************************************/

const THROTTLE_SYNC_SEC = 45;
const CACHE_ALLDATA_SEC = 600;   // umur cache data utama; dibatalkan lebih awal oleh bumpDataVersion_() tiap ada penulisan
const CACHE_ALLDATA_PREFIX_ = 'alldata_v1_';
const OFFSYNC_THROTTLE_KEY_ = 'offsync_throttle';

/* ============================ HELPER ============================ */

function nameKey_(name) {
  return String(name).trim().toLowerCase();
}

function round2_(n) {
  return Math.round(n * 100) / 100;
}

function filterGridByNames_(grid, allowedSet) {
  return Object.assign({}, grid, {
    employees: grid.employees.filter(e => allowedSet.has(nameKey_(e.nama)))
  });
}

function isNameAllowed_(nama, allowedSet) {
  return !allowedSet || allowedSet.has(nameKey_(nama));
}

/** Kode sel -> huruf besar tanpa spasi; null/undefined -> ''. */
function cellCode_(val) {
  return (val || '').toString().trim().toUpperCase();
}

/* ============================ ENTRY ============================ */

/**
 * force=true (tombol Refresh manual) melewati cache. Selain itu data diambil dari cache bila masih
 * berlaku. Cache dibatalkan otomatis setiap ada penulisan (bumpDataVersion_ dipanggil oleh
 * withScriptLock_); edit langsung di Google Sheet baru terlihat setelah CACHE_ALLDATA_SEC detik
 * atau saat Refresh manual.
 */
function getAllData(token, department, force) {
  verifySession_(token);
  return getCachedAllData_(effectiveDept_(department), force === true || force === 'true');
}

function getCachedAllData_(department, force) {
  if (!force) {
    const hit = readAllDataCache_(allDataKeyBase_(getDataVersion_(), department));
    if (hit) return hit;
  }
  return getAllDataInternal_(false, department);   // menyimpan hasilnya ke cache
}

/* ---- cache data utama: dipecah beberapa kunci (batas CacheService 100KB/kunci) ---- */
const ALLDATA_VER_KEY_ = 'alldata_ver_v2';
const ALLDATA_CHUNK_CHARS_ = 60000;     // konservatif: aman terhadap karakter multibyte
const ALLDATA_MAX_CHUNKS_ = 14;

function getDataVersion_() {
  try { return CacheService.getScriptCache().get(ALLDATA_VER_KEY_) || '0'; } catch (e) { return '0'; }
}

/** Cache turunan (master karyawan per-eksekusi & di CacheService, notifikasi) dibuang setiap ada penulisan. */
function invalidateDerivedCaches_() {
  MASTER_MEMO_ = null;
  try { CacheService.getScriptCache().removeAll([MASTER_CACHE_KEY_, NOTIF_CACHE_KEY_]); } catch (e) {}
}

/** Hapus banyak baris sekaligus: baris berurutan digabung jadi satu deleteRows (jauh lebih cepat dari deleteRow per baris). */
function deleteRowsBatch_(sheet, rowNumbers) {
  const rows = Array.from(new Set(rowNumbers)).sort((a, b) => b - a);   // dari bawah ke atas
  let i = 0, deleted = 0;
  while (i < rows.length) {
    let j = i;
    while (j + 1 < rows.length && rows[j + 1] === rows[j] - 1) j++;
    const count = j - i + 1;
    sheet.deleteRows(rows[j], count);   // rows[j] = baris paling atas dalam kelompok
    deleted += count;
    i = j + 1;
  }
  return deleted;
}

/** Batalkan semua cache data utama (dipanggil setiap ada penulisan). */
function bumpDataVersion_() {
  try { CacheService.getScriptCache().put(ALLDATA_VER_KEY_, Date.now() + '' + Math.floor(Math.random() * 1000), 21600); } catch (e) {}
  invalidateDerivedCaches_();
}

function allDataKeyBase_(ver, department) {
  return 'adv2_' + ver + '_' + String(department || 'ALL').toLowerCase().replace(/[^a-z0-9]/g, '_');
}

function readAllDataCache_(base) {
  try {
    const cache = CacheService.getScriptCache();
    const n = parseInt(cache.get(base + '_n'), 10);
    if (!n || n > ALLDATA_MAX_CHUNKS_) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(base + '_' + i);
    const got = cache.getAll(keys);
    let json = '';
    for (let i = 0; i < n; i++) {
      const part = got[keys[i]];
      if (part === undefined || part === null) return null;   // sebagian kunci sudah hilang
      json += part;
    }
    return JSON.parse(json);
  } catch (e) { return null; }
}

function writeAllDataCache_(base, obj) {
  try {
    const json = JSON.stringify(obj);
    const n = Math.ceil(json.length / ALLDATA_CHUNK_CHARS_);
    if (n < 1 || n > ALLDATA_MAX_CHUNKS_) return;      // terlalu besar: lewati cache
    const put = {};
    for (let i = 0; i < n; i++) put[base + '_' + i] = json.substr(i * ALLDATA_CHUNK_CHARS_, ALLDATA_CHUNK_CHARS_);
    put[base + '_n'] = String(n);
    CacheService.getScriptCache().putAll(put, CACHE_ALLDATA_SEC);
  } catch (e) { /* tidak fatal */ }
}

function maybeSyncOffFromJadwal_() {
  const cache = CacheService.getScriptCache();
  if (cache.get(OFFSYNC_THROTTLE_KEY_)) return;
  cache.put(OFFSYNC_THROTTLE_KEY_, '1', THROTTLE_SYNC_SEC);
  syncOffFromJadwal_();
}

/* ============================ AGREGASI UTAMA ============================ */

function getAllDataInternal_(skipSync, department) {
  department = effectiveDept_(department);   // akun per-departemen: selalu terbatas ke departemennya
  if (!skipSync) maybeSyncOffFromJadwal_();
  // Versi dibaca SETELAH sinkron (sinkron menulis & menaikkan versi), lalu hasil segar disimpan ke cache.
  const cacheBase = allDataKeyBase_(getDataVersion_(), department);
  const result = computeAllData_(department);
  writeAllDataCache_(cacheBase, result);
  return result;
}

function computeAllData_(department) {
  const ss = getSpreadsheet_();
  const jadwalFull = readGrid_(CONFIG.SHEET_JADWAL);
  const realisasiFull = readGrid_(CONFIG.SHEET_REALISASI);
  const jamKerjaSheet = ss.getSheetByName(CONFIG.SHEET_JAMKERJA);
  const jamScanSheet = ss.getSheetByName(CONFIG.SHEET_JAMSCAN);
  const jamScanFull = jamScanSheet ? readGridFromSheetObj_(jamScanSheet) : { employees: [] };

  const deptFilter = String(department || '').trim();
  const isFiltered = !!deptFilter && deptFilter !== 'ALL';

  let allowedNames = null;
  let jadwal = jadwalFull, realisasi = realisasiFull, jamScan = jamScanFull;

  if (isFiltered) {
    const master = getKaryawanMasterMap_();
    allowedNames = new Set(Object.keys(master).filter(k => master[k].department === deptFilter));
    jadwal = filterGridByNames_(jadwalFull, allowedNames);
    realisasi = filterGridByNames_(realisasiFull, allowedNames);
    jamScan = filterGridByNames_(jamScanFull, allowedNames);
  }

  const rekapAll = attachJamKerjaToRekap_(attachNikToRekap_(getRekap_()), jadwalFull);
  const rekap = allowedNames ? rekapAll.filter(r => allowedNames.has(nameKey_(r.nama))) : rekapAll;

  return {
    period: jadwalFull.period,
    dayNames: jadwalFull.dayNames,
    dayCount: jadwalFull.dayCount,
    jadwal: jadwal.employees,
    realisasi: realisasi.employees,
    dashboard: computeDashboardSummaryFromRekapLengkap_(rekap),
    rekap: rekap,
    trenHarian: computeTrenHarian_(jadwal, realisasi, jamKerjaSheet, allowedNames),
    jamKerjaRingkasan: computeJamKerjaRingkasan_(rekap),
    statusCodes: CONFIG.STATUS_CODES,
    shiftCodes: getShiftCodesDynamic_(),
    alignmentWarnings: checkRowAlignment_(jadwalFull, realisasiFull),
    departmentFilter: isFiltered ? deptFilter : null,
    lastUpdate: new Date().toISOString(),
    jamScan: jamScan.employees
  };
}

/* ============================ TREN HARIAN ============================ */

/** Kode Realisasi -> nama deret tren (selain hadir/lembur yang ditangani khusus). */
const TREN_CODE_TO_SERIES_ = { 'A': 'alfa', 'I': 'izin', 'S': 'sakit', 'C': 'cuti', 'OFF': 'off' };

function computeTrenHarian_(jadwal, realisasi, jamKerjaSheet, allowedNamesSet) {
  const dayCount = realisasi.dayCount;
  const dayNames = realisasi.dayNames;
  const zeros = () => new Array(dayCount).fill(0);

  const s = { hadir: zeros(), lembur: zeros(), alfa: zeros(), izin: zeros(), sakit: zeros(), cuti: zeros(), off: zeros() };
  const planCount = zeros();

  realisasi.employees.forEach(emp => {
    if (!isNameAllowed_(emp.nama, allowedNamesSet)) return;
    emp.days.forEach((val, i) => {
      if (i >= dayCount) return;
      const code = cellCode_(val);
      if (code === '1') {
        s.hadir[i]++;
      } else if (code === '2') {
        s.hadir[i]++;
        s.lembur[i]++;
      } else if (TREN_CODE_TO_SERIES_[code]) {
        s[TREN_CODE_TO_SERIES_[code]][i]++;
      }
    });
  });

  // Target jam kerja per hari (dari kode shift di Jadwal): dipakai kartu dashboard saat filter tanggal.
  const shiftMap = getShiftCodesDynamic_();
  const targetJamPerHari = zeros();

  jadwal.employees.forEach(emp => {
    if (!isNameAllowed_(emp.nama, allowedNamesSet)) return;
    emp.days.forEach((val, i) => {
      if (i >= dayCount) return;
      const code = cellCode_(val);
      if (code !== 'OFF' && code !== '') planCount[i]++;
      if (shiftMap.hasOwnProperty(code)) targetJamPerHari[i] += Number(shiftMap[code].targetJam) || 0;
    });
  });

  const jamDetail = computeJamKerjaPerHariDetail_(dayCount, jamKerjaSheet, allowedNamesSet);

  return {
    dayNames, dayCount,
    hadir: s.hadir, lembur: s.lembur, alfa: s.alfa, izin: s.izin, sakit: s.sakit, cuti: s.cuti, off: s.off,
    planCount,
    actualCount: s.hadir,
    totalJamKerjaPerHari: jamDetail.total,
    jumlahEntriJamPerHari: jamDetail.count,
    targetJamPerHari: targetJamPerHari.map(round2_),
    todayDayIndex: computeTodayDayIndex_(realisasi.period, dayCount)
  };
}

/** Total jam kerja dan jumlah entri (karyawan-hari yang punya jam) per hari. */
function computeJamKerjaPerHariDetail_(dayCount, jamKerjaSheet, allowedNamesSet) {
  const total = new Array(dayCount).fill(0);
  const count = new Array(dayCount).fill(0);
  if (!jamKerjaSheet) return { total: total, count: count };

  readGridFromSheetObj_(jamKerjaSheet).employees.forEach(emp => {
    if (!isNameAllowed_(emp.nama, allowedNamesSet)) return;
    emp.days.forEach((val, i) => {
      if (i >= dayCount) return;
      const num = Number(val);
      if (val !== '' && val !== null && !isNaN(num)) { total[i] += num; count[i]++; }
    });
  });
  return { total: total.map(round2_), count: count };
}

function computeJamKerjaTrend_(dayCount, jamKerjaSheet, allowedNamesSet) {
  return computeJamKerjaPerHariDetail_(dayCount, jamKerjaSheet, allowedNamesSet).total;
}

/* ============================ RINGKASAN DASHBOARD ============================ */

function getDashboardSummary_() {
  try {
    const rekapLengkap = attachJamKerjaToRekap_(getRekap_(), readGrid_(CONFIG.SHEET_JADWAL));
    return computeDashboardSummaryFromRekapLengkap_(rekapLengkap);
  } catch (err) {
    Logger.log('Error pada getDashboardSummary_: ' + err.toString());
    return {};
  }
}

function getDashboardSummaryFromSheet_(rekapArsip) {
  return computeDashboardSummaryFromRekapLengkap_(rekapArsip || []);
}

/**
 * Hitung ringkasan dashboard. Mengembalikan DUA set kunci (camelCase untuk
 * frontend baru, "HURUF BESAR" untuk tampilan/arsip lama) - keduanya masih dipakai.
 */
function computeDashboardSummaryFromRekapLengkap_(rekapLengkap) {
  try {
    const sum = { jadwal: 0, hadir: 0, alfa: 0, izin: 0, sakit: 0, cuti: 0, off: 0, jam: 0, target: 0 };
    rekapLengkap.forEach(r => {
      sum.jadwal += Number(r.jadwal) || 0;
      sum.hadir += Number(r.hadir) || 0;
      sum.alfa += Number(r.alfa) || 0;
      sum.izin += Number(r.izin) || 0;
      sum.sakit += Number(r.sakit) || 0;
      sum.cuti += Number(r.cuti) || 0;
      sum.off += Number(r.off) || 0;
      sum.jam += Number(r.totalJamKerja) || 0;
      sum.target += Number(r.targetJamKerja) || 0;
    });

    const totalKaryawan = rekapLengkap.length;
    const totalTidakHadir = sum.alfa + sum.izin + sum.sakit + sum.cuti;
    const persen = sum.jadwal > 0 ? Math.round((sum.hadir / sum.jadwal) * 100) + '%' : '0%';
    const totalJam = round2_(sum.jam);
    const targetJam = round2_(sum.target);
    const kekuranganJam = round2_(sum.target - sum.jam) + ' jam';

    return {
      totalKaryawan: totalKaryawan,
      totalHariKerjaTerjadwal: sum.jadwal,
      totalHadirAktual: sum.hadir,
      rataRataKehadiran: persen,
      persenKehadiran: persen,
      totalTidakHadir: totalTidakHadir,
      totalOff: sum.off,
      alfa: sum.alfa,
      izin: sum.izin,
      sakit: sum.sakit,
      cuti: sum.cuti,
      totalJamKerja: totalJam,
      targetJamKerja: targetJam,
      kekuranganJam: kekuranganJam,

      'TOTAL KARYAWAN': totalKaryawan,
      'TOTAL HARI KERJA TERJADWAL': sum.jadwal,
      'TOTAL HADIR AKTUAL': sum.hadir,
      'RATA-RATA KEHADIRAN': persen,
      'TOTAL TIDAK HADIR (ALFA/IZIN/SAKIT)': totalTidakHadir,
      'TOTAL OFF (LIBUR)': sum.off,
      'TOTAL JAM KERJA': totalJam,
      'TARGET JAM KERJA': targetJam,
      'KEKURANGAN JAM': kekuranganJam
    };
  } catch (err) {
    Logger.log('Error pada computeDashboardSummaryFromRekapLengkap_: ' + err.toString());
    return {};
  }
}

/* ============================ SINKRON OFF ============================ */

/**
 * Isi otomatis "OFF" di sel Realisasi yang MASIH KOSONG jika di Jadwal
 * baris+hari yang sama = OFF. Sel yang sudah berisi tidak pernah ditimpa.
 */
function syncOffFromJadwal_() {
  const jadwalSheet = getSheet_(CONFIG.SHEET_JADWAL);
  const realisasiSheet = getSheet_(CONFIG.SHEET_REALISASI);

  const numRows = Math.min(getLastEmployeeRow_(jadwalSheet), getLastEmployeeRow_(realisasiSheet)) - CONFIG.DATA_START_ROW + 1;
  if (numRows <= 0) return { updated: 0 };

  const dayCount = Math.min(getDayColCount_(jadwalSheet), getDayColCount_(realisasiSheet));
  if (dayCount <= 0) return { updated: 0 };

  return withScriptLock_(() => {
    const rangeOf = sheet => sheet.getRange(CONFIG.DATA_START_ROW, CONFIG.FIRST_DAY_COL, numRows, dayCount);
    const jadwalGrid = rangeOf(jadwalSheet).getValues();
    const realisasiRange = rangeOf(realisasiSheet);
    const realisasiGrid = realisasiRange.getValues();

    let updated = 0;
    for (let i = 0; i < numRows; i++) {
      for (let j = 0; j < dayCount; j++) {
        const v = realisasiGrid[i][j];
        const kosong = v === '' || v === null || v === undefined;
        if (kosong && cellCode_(jadwalGrid[i][j]) === 'OFF') {
          realisasiGrid[i][j] = 'OFF';
          updated++;
        }
      }
    }

    if (updated > 0) {
      realisasiRange.setValues(realisasiGrid);
      SpreadsheetApp.flush();
      Logger.log('syncOffFromJadwal_: ' + updated + ' sel Realisasi otomatis diisi "OFF" sesuai Jadwal.');
      bumpDataVersion_();   // hanya batalkan cache bila memang ada sel yang berubah
    }
    return { updated: updated };
  }, 10000, true);
}
