/**
 * ============================================================================
 * DASBOARD OUTBOUND TEAM B — UNIFIED GOOGLE APPS SCRIPT BACKEND
 * Menggabungkan:
 *   1. Monitoring Absensi & Break Time (Web App 1)
 *   2. Schedule Outbound Medan DC (Web App 2)
 *   3. Pending Line Haul / Monitoring Outbound (Web App 3)
 * Copyright (c) 2026 Outbound Team B. All rights reserved.
 * ============================================================================
 */

const APP_VERSION = 'v4.3.0 (2026-12-08)';

const DEFAULT_PROPS = {

  APP_NAME: 'Dasboard Outbound Team B',
  APP_SUBTITLE: 'Medan DC • Unified Operations',
  ADMIN_NAME: 'Admin Outbound',
  MAX_BREAK_MINS: '75',
  WARN_BREAK_MINS: '60',
  CRIT_ADO_LIMIT: '6500',
  ETD_WARN_MINS: '30',
  SYNC_INTERVAL_MINS: '5',
  BROADCAST_ACTIVE: 'false',
  BROADCAST_TEXT: '',
  BROADCAST_TARGET: 'all',
  BROADCAST_TYPE: 'warn',
  PERM_OP_GATE: 'false',
  PERM_OP_LEADERBOARD: 'false',
  KIOSK_LOCK_MODE: 'false'
};

// Hash SHA-256 agar PIN & Token asli tidak tertulis terbuka di kode sumber.
// Segera ubah PIN lewat menu Pengaturan Admin setelah deploy pertama.
const DEFAULT_PIN_HASH_ = 'sha256:7f54d228515013a9827fa6cbbc4b62411eab5da3bfd66221b9698a5174667cdd';
const DEFAULT_TOKEN_HASH_ = 'sha256:46dc0b9b963a03d83eb67bd000e928c383006dd916f083dcb4893ed6e5731495';

// Kosongkan agar otomatis menggunakan Spreadsheet baru tempat skrip ini terpasang.
// Isi ID Spreadsheet jika ingin membaca sheet Schedule/Staging dari file terpisah.
const SPREADSHEET_ID = '';

const HOLIDAYS_BE = {
  "2026": {
    "1-1": "Tahun Baru Masehi", "1-16": "Isra Mikraj", "2-17": "Tahun Baru Imlek",
    "3-19": "Hari Suci Nyepi", "3-21": "Idulfitri 1447H", "3-22": "Idulfitri 1447H",
    "4-3": "Wafat Yesus Kristus", "4-5": "Hari Paskah", "5-1": "Hari Buruh",
    "5-14": "Kenaikan Yesus Kristus", "5-27": "Iduladha 1447H", "5-31": "Hari Raya Waisak",
    "6-1": "Lahir Pancasila", "6-16": "Tahun Baru Islam", "8-17": "Proklamasi RI",
    "8-25": "Maulid Nabi", "12-25": "Hari Raya Natal"
  },
  "2027": {
    "1-1": "Tahun Baru Masehi", "1-5": "Isra Mikraj", "2-6": "Tahun Baru Imlek",
    "3-8": "Hari Suci Nyepi", "3-10": "Idulfitri 1448H", "3-11": "Idulfitri 1448H",
    "3-26": "Wafat Yesus Kristus", "3-28": "Hari Paskah", "5-1": "Hari Buruh",
    "5-6": "Kenaikan Yesus Kristus", "5-17": "Iduladha 1448H", "5-20": "Hari Raya Waisak",
    "6-1": "Lahir Pancasila", "6-6": "Tahun Baru Islam", "8-15": "Maulid Nabi",
    "8-17": "Proklamasi RI", "12-25": "Hari Raya Natal"
  }
};

const STATUS_MAP = { hadir: 'Hadir', sakit: 'Sakit', izin: 'Izin', cuti: 'Cuti', off: 'Off', alpa: 'Alpa' };
const ABSEN_HEADERS = ['Timestamp', 'Tanggal', 'Bulan', 'Tahun', 'OPS ID', 'Nama', 'Status', 'Keterangan', 'Evidence'];
const RESERVED_SHEETS = [
  'Data Absensi', 'Data Foto Anggota',
  'outbound', 'Schedule Outbound', 'schedule Outbound',
  'staging outbound', 'staging', 'raw data', 'action_plan_data', 'Audit Log'
];

/* ================= SETUP SPREADSHEET BARU ================= */
function initNewSpreadsheetSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ensure = (name, headers) => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      if (headers && headers.length) {
        sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#E2E4E9');
      }
    }
    return sh;
  };
  ensure('Master Anggota', ['No', 'OPS ID', 'Nama', 'Kategori', 'Jam Keluar', 'Jam Masuk', 'Durasi', 'Join Date']);
  ensure('Data Absensi', ABSEN_HEADERS);
  ensure('Data Foto Anggota', ['OPS ID', 'Foto Base64']);
  ensure('Audit Log', ['Waktu WIB', 'OPS ID Pelaku', 'Nama Pelaku', 'Kategori', 'Detail Aktivitas']);
  ensure('outbound', ['Onsite Reg ID', 'COT', 'Sch Indicator', 'LH Scheme', 'Route', 'Origin']);
  ensure('staging outbound', ['Gate', 'Route', 'PIC']);
  ensure('raw data', ['Subsequent Station Cluster', 'Loading Trips', 'Upcoming Trips', 'SOC Staging Orders', 'SOC Staging TO (TO Pack)', 'SOC Packed Orders', 'SOC Packed TO (TO Pack)', 'In Facility Orders']);
  ensure('action_plan_data', ['Route', 'Action', 'ShiftKey']);
  return { success: true, message: 'Seluruh tab sheet dasar berhasil disiapkan.' };
}

/* ================= ENTRY POINT WEB APP ================= */
function doGet() {
  initSecurityProps_();
  const appName = PropertiesService.getScriptProperties().getProperty('APP_NAME') || DEFAULT_PROPS.APP_NAME;
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(appName)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ============================================================================
 * BAGIAN 1: ABSENSI, BREAK TIME, ANGGOTA, KALENDER & ADMIN (WEB APP 1)
 * ============================================================================ */

function normalizeStatus_(status) {
  const raw = String(status || '').trim();
  if (!raw) return '';
  return STATUS_MAP[raw.toLowerCase()] || formatProperCase_(raw);
}

function getMasterSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const exactMaster = ss.getSheetByName('Master Anggota');
  if (exactMaster) return exactMaster;

  const reservedLower = RESERVED_SHEETS.map(s => s.toLowerCase());
  for (let i = 0; i < sheets.length; i++) {
    if (reservedLower.includes(sheets[i].getName().toLowerCase())) continue;
    const h2 = String(sheets[i].getRange(1, 2).getValue() || '').toUpperCase();
    if (h2.includes('OPS') || h2.includes('ID')) return sheets[i];
  }
  return sheets.find(s => !reservedLower.includes(s.getName().toLowerCase())) || sheets[0];
}

function hashSecret_(val) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    'OTB_SALT_' + String(val || '').trim(),
    Utilities.Charset.UTF_8
  );
  return 'sha256:' + bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function initSecurityProps_() {
  const props = PropertiesService.getScriptProperties();
  Object.keys(DEFAULT_PROPS).forEach(k => {
    if (!props.getProperty(k)) props.setProperty(k, DEFAULT_PROPS[k]);
  });
  // Migrasi otomatis jika masih ada nilai plaintext lama di ScriptProperties
  const legacyPin = props.getProperty('APP_PIN');
  if (legacyPin) {
    props.setProperty('APP_PIN_HASH', hashSecret_(legacyPin));
    props.deleteProperty('APP_PIN');
  } else if (!props.getProperty('APP_PIN_HASH')) {
    props.setProperty('APP_PIN_HASH', DEFAULT_PIN_HASH_);
  }
  const legacyTok = props.getProperty('API_TOKEN');
  if (legacyTok) {
    props.setProperty('API_TOKEN_HASH', hashSecret_(legacyTok));
    props.deleteProperty('API_TOKEN');
  } else if (!props.getProperty('API_TOKEN_HASH')) {
    props.setProperty('API_TOKEN_HASH', DEFAULT_TOKEN_HASH_);
  }
}

function issuePicSessionToken_(opsId) {
  const token = 'pic_sess_' + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put(token, String(opsId || '').trim().toLowerCase(), 1800);
  return token;
}

function verifyPicSessionToken_(token) {
  const clean = String(token || '').trim();
  if (!clean || !clean.startsWith('pic_sess_')) return false;
  const cache = CacheService.getScriptCache();
  const owner = cache.get(clean);
  if (!owner) return false;
  cache.put(clean, owner, 1800);
  return true;
}

function verifyBiometricToken_(opsId, bioToken) {
  const cleanId = String(opsId || '').trim().toLowerCase();
  const cleanTok = String(bioToken || '').trim();
  if (!cleanId || !cleanTok) return false;
  const savedHash = PropertiesService.getScriptProperties().getProperty('BIO_TOK_' + cleanId);
  if (!savedHash) return false;
  return hashSecret_(cleanTok) === savedHash;
}

function registerBiometricToken(opsId, pinOrSessionToken) {
  try {
    const cleanId = String(opsId || '').trim();
    if (!cleanId) return { success: false, message: 'OPS ID tidak valid.' };
    if (isActorPic_(cleanId) && !verifyPin_(pinOrSessionToken)) {
      return { success: false, message: 'Otorisasi PIC diperlukan untuk mendaftarkan biometrik.' };
    }
    const rawToken = 'bio_' + Utilities.getUuid().replace(/-/g, '');
    PropertiesService.getScriptProperties().setProperty('BIO_TOK_' + cleanId.toLowerCase(), hashSecret_(rawToken));
    return { success: true, bioToken: rawToken };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function verifyPin_(pin) {
  initSecurityProps_();
  const clean = String(pin || '').trim();
  if (!clean) return false;
  if (verifyPicSessionToken_(clean)) return true;
  const savedHash = PropertiesService.getScriptProperties().getProperty('APP_PIN_HASH') || DEFAULT_PIN_HASH_;
  return hashSecret_(clean) === savedHash;
}

function verifyApiToken_(token) {
  initSecurityProps_();
  const clean = String(token || '').trim();
  if (!clean) return false;
  const savedHash = PropertiesService.getScriptProperties().getProperty('API_TOKEN_HASH') || DEFAULT_TOKEN_HASH_;
  return hashSecret_(clean) === savedHash;
}

function setupSecuritySecrets(newPin, newApiToken) {
  const props = PropertiesService.getScriptProperties();
  if (newPin && /^\d{4,6}$/.test(String(newPin).trim())) {
    props.setProperty('APP_PIN_HASH', hashSecret_(newPin));
    props.deleteProperty('APP_PIN');
  }
  if (newApiToken && String(newApiToken).trim().length >= 6) {
    props.setProperty('API_TOKEN_HASH', hashSecret_(newApiToken));
    props.deleteProperty('API_TOKEN');
  }
  return { success: true, message: 'Rahasia keamanan diperbarui dalam bentuk hash SHA-256.' };
}

function getAppSettings_() {
  initSecurityProps_();
  const props = PropertiesService.getScriptProperties();
  return {
    appName: props.getProperty('APP_NAME') || DEFAULT_PROPS.APP_NAME,
    appSubtitle: props.getProperty('APP_SUBTITLE') || DEFAULT_PROPS.APP_SUBTITLE,
    adminName: props.getProperty('ADMIN_NAME') || DEFAULT_PROPS.ADMIN_NAME,
    appLogo: props.getProperty('APP_LOGO') || '',
    appVersion: APP_VERSION,
    hasGeminiKey: Boolean((props.getProperty('GEMINI_API_KEY') || '').trim()),
    opsConfig: {
      maxBreakMins: parseInt(props.getProperty('MAX_BREAK_MINS') || DEFAULT_PROPS.MAX_BREAK_MINS, 10) || 75,
      warnBreakMins: parseInt(props.getProperty('WARN_BREAK_MINS') || DEFAULT_PROPS.WARN_BREAK_MINS, 10) || 60,
      critAdoLimit: parseInt(props.getProperty('CRIT_ADO_LIMIT') || DEFAULT_PROPS.CRIT_ADO_LIMIT, 10) || 6500,
      etdWarnMins: parseInt(props.getProperty('ETD_WARN_MINS') || DEFAULT_PROPS.ETD_WARN_MINS, 10) || 30,
      syncIntervalMins: parseInt(props.getProperty('SYNC_INTERVAL_MINS') || DEFAULT_PROPS.SYNC_INTERVAL_MINS, 10) || 5
    },
    broadcast: {
      active: (props.getProperty('BROADCAST_ACTIVE') || 'false') === 'true',
      text: props.getProperty('BROADCAST_TEXT') || '',
      target: props.getProperty('BROADCAST_TARGET') || 'all',
      type: props.getProperty('BROADCAST_TYPE') || 'warn'
    },
    permissions: {
      opGate: (props.getProperty('PERM_OP_GATE') || 'false') === 'true',
      opLeaderboard: (props.getProperty('PERM_OP_LEADERBOARD') || 'false') === 'true',
      kioskLock: (props.getProperty('KIOSK_LOCK_MODE') || 'false') === 'true'
    }
  };
}

function saveAppSettings(payload) {
  try {
    if (!payload || !verifyPin_(payload.pin)) return { success: false, message: 'Otorisasi ditolak: PIN Admin salah!' };
    const props = PropertiesService.getScriptProperties();

    if (payload.logoAction === 'update' && payload.appLogo) {
      const logoStr = String(payload.appLogo);
      if (logoStr.length > 7500) return { success: false, message: 'Ukuran logo melebihi batas penyimpanan (maks. 6 KB).' };
      props.setProperty('APP_LOGO', logoStr);
    } else if (payload.logoAction === 'reset') {
      props.deleteProperty('APP_LOGO');
    }

    props.setProperty('APP_NAME', String(payload.appName || '').trim() || DEFAULT_PROPS.APP_NAME);
    props.setProperty('APP_SUBTITLE', String(payload.appSubtitle || '').trim() || DEFAULT_PROPS.APP_SUBTITLE);
    props.setProperty('ADMIN_NAME', String(payload.adminName || '').trim() || DEFAULT_PROPS.ADMIN_NAME);

    return { success: true, message: 'Pengaturan identitas aplikasi berhasil disimpan.', settings: getAppSettings_() };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan pengaturan: ' + e.message };
  }
}

function changeAdminPin(payload) {
  try {
    if (!payload || !verifyPin_(payload.oldPin)) return { success: false, message: 'PIN saat ini tidak sesuai!' };
    const newPin = String(payload.newPin || '').trim();
    if (!/^\d{4,6}$/.test(newPin)) return { success: false, message: 'PIN baru harus berupa 4 hingga 6 digit angka.' };
    if (newPin !== String(payload.confirmPin || '').trim()) return { success: false, message: 'Konfirmasi PIN baru tidak cocok.' };

    const props = PropertiesService.getScriptProperties();
    props.setProperty('APP_PIN_HASH', hashSecret_(newPin));
    props.deleteProperty('APP_PIN');
    if (typeof appendAuditLog_ === 'function') appendAuditLog_('ADMIN', 'Admin', 'Keamanan', 'PIN Admin diperbarui (SHA-256)');
    return { success: true, message: 'PIN Keamanan Admin berhasil diperbarui.' };
  } catch (e) {
    return { success: false, message: 'Gagal mengubah PIN: ' + e.message };
  }
}

function calculateShiftCycle_(year, month, day) {
  const diffDays = Math.round((Date.UTC(year, month - 1, day) - Date.UTC(2026, 9, 19)) / 86400000);
  const d = ((diffDays % 12) + 12) % 12;

  if (d <= 2) return { code: 'shift-1', name: "Shift 1 (00:01 - 09:00)", startMins: 5, endTimeVal: 540, isOff: false, num: "1" };
  if (d === 3 || d === 7 || d === 11) return { code: 'off', name: "Off Day (Libur)", startMins: 485, endTimeVal: 540, isOff: true, num: "" };
  if (d <= 6) return { code: 'shift-3', name: "Shift 3 (15:00 - 23:59)", startMins: 905, endTimeVal: 1439, isOff: false, num: "3" };
  return { code: 'shift-2', name: "Shift 2 (08:00 - 17:00)", startMins: 485, endTimeVal: 1020, isOff: false, num: "2" };
}

function getJakartaNow_(dateObj) {
  const dt = dateObj || new Date();
  const [y, m, d, hh, mm] = Utilities.formatDate(dt, "Asia/Jakarta", "yyyy-M-d-H-m").split('-').map(Number);
  const tglStr = `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  return { year: y, month: m, day: d, hour: hh, minute: mm, nowMins: hh * 60 + mm, tglStr };
}

function getCurrentShiftInfo() {
  const { year, month, day } = getJakartaNow_();
  const holidayName = HOLIDAYS_BE[year] && HOLIDAYS_BE[year][`${month}-${day}`];
  const cycle = calculateShiftCycle_(year, month, day);
  return {
    name: (holidayName && !cycle.isOff) ? `Overtime (OT Shift ${cycle.num} - ${holidayName})` : cycle.name,
    endTimeVal: cycle.endTimeVal
  };
}

function getMemberPhotoMap_() {
  const sheetFoto = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Data Foto Anggota');
  const map = {};
  if (!sheetFoto || sheetFoto.getLastRow() < 2) return map;
  sheetFoto.getRange(2, 1, sheetFoto.getLastRow() - 1, 2).getValues().forEach(r => {
    const id = String(r[0] || '').trim();
    if (id && r[1]) map[id] = String(r[1]);
  });
  return map;
}

function saveMemberPhoto_(opsId, fotoBase64) {
  const cleanId = String(opsId || '').trim();
  if (!cleanId) return;
  const sheetFoto = getSheetByNameOrCreate_('Data Foto Anggota', ['OPS ID', 'Foto Base64']);
  const lastRow = sheetFoto.getLastRow();
  if (lastRow >= 2) {
    const ids = sheetFoto.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim() === cleanId) {
        if (fotoBase64) sheetFoto.getRange(i + 2, 2).setValue(fotoBase64);
        else sheetFoto.deleteRow(i + 2);
        return;
      }
    }
  }
  if (fotoBase64) sheetFoto.appendRow([cleanId, fotoBase64]);
}

function renumberMasterSheet_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, 1).setValues(Array.from({ length: lastRow - 1 }, (_, i) => [i + 1]));
  }
}

function ensureJoinDateHeader_(sheet) {
  if (!sheet.getRange(1, 8).getValue()) sheet.getRange(1, 8).setValue('Join Date').setFontWeight('bold');
}

/* ================= LOGIN AKSES ANGGOTA (ROLE-BASED) ================= */
function loginTamu() {
  return {
    success: true,
    user: {
      id: 'TAMU',
      nama: 'Tamu',
      role: 'TAMU',
      isPic: false,
      isGuest: true,
      foto: ''
    }
  };
}

function loginAnggota(opsIdInput, pinInput, bioVerified, bioToken) {
  try {
    const cleanInput = String(opsIdInput || '').trim().toLowerCase();
    if (!cleanInput) {
      return { success: false, message: 'Masukkan OPS ID Anda terlebih dahulu.' };
    }

    const sheet = getMasterSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { success: false, message: 'Data Master Anggota masih kosong.' };
    }

    const rows = sheet.getRange(2, 2, lastRow - 1, 3).getValues();
    const photoMap = getMemberPhotoMap_();

    for (let i = 0; i < rows.length; i++) {
      const id = String(rows[i][0] || '').trim();
      if (!id) continue;
      if (id.toLowerCase() === cleanInput) {
        const nama = formatProperCase_(String(rows[i][1] || '').trim());
        const role = String(rows[i][2] || 'OPERATOR').toUpperCase().trim();
        const isPic = role === 'PIC' || role.includes('PIC') || role.includes('LEAD');
        let sessionToken = '';
        if (isPic) {
          const bioValid = (bioVerified === true) && verifyBiometricToken_(id, bioToken);
          if (!bioValid) {
            const cache = CacheService.getScriptCache();
            const failKey = 'pin_fail_' + id.toLowerCase();
            const failCount = parseInt(cache.get(failKey) || '0', 10) || 0;
            if (failCount >= 5) {
              return { success: false, requirePin: true, rateLimited: true, nama: nama, message: 'Terlalu banyak percobaan PIN salah. Tunggu 5 menit sebelum mencoba lagi.' };
            }
            const cleanPin = String(pinInput || '').trim();
            if (!cleanPin) {
              return {
                success: false,
                requirePin: true,
                nama: nama,
                message: bioVerified === true
                  ? 'Verifikasi biometrik belum terdaftar di server. Masukkan PIN Keamanan PIC.'
                  : 'Akun PIC memerlukan PIN Keamanan saat login.'
              };
            }
            if (!verifyPin_(cleanPin)) {
              cache.put(failKey, String(failCount + 1), 300);
              const sisa = Math.max(0, 4 - failCount);
              return { success: false, requirePin: true, nama: nama, message: 'PIN Keamanan PIC tidak sesuai.' + (sisa <= 2 ? ' (Sisa percobaan: ' + sisa + ')' : '') };
            }
            cache.remove(failKey);
          }
          sessionToken = issuePicSessionToken_(id);
        }
        return {
          success: true,
          user: {
            id: id,
            nama: nama,
            role: role,
            isPic: isPic,
            sessionToken: sessionToken,
            foto: photoMap[id] || ''
          }
        };
      }
    }

    return { success: false, message: `OPS ID "${opsIdInput}" tidak terdaftar di Master Anggota.` };
  } catch (e) {
    return { success: false, message: 'Gagal memproses login: ' + e.message };
  }
}

function addAnggota(payload) {
  try {
    if (!payload || !verifyPin_(payload.pin)) return { success: false, message: 'Otorisasi ditolak: PIN Admin salah!' };
    const cleanOpsId = String(payload.opsId || '').trim();
    const cleanNama = formatProperCase_(String(payload.nama || '').trim());
    const cleanKategori = String(payload.kategori || 'OPERATOR').toUpperCase().trim();
    const joinDate = String(payload.joinDate || '').trim();

    if (!cleanOpsId || !cleanNama) return { success: false, message: 'OPS ID dan Nama Lengkap wajib diisi.' };
    const sheet = getMasterSheet_();
    if (findRowByOpsId_(sheet, cleanOpsId) !== -1) return { success: false, message: `OPS ID "${cleanOpsId}" sudah terdaftar pada anggota lain.` };

    ensureJoinDateHeader_(sheet);
    const nextRow = Math.max(2, sheet.getLastRow() + 1);
    sheet.getRange(nextRow, 1, 1, 8).setNumberFormat('@').setValues([[nextRow - 1, cleanOpsId, cleanNama, cleanKategori, '', '', '', joinDate]]);
    renumberMasterSheet_(sheet);
    if (payload.foto) saveMemberPhoto_(cleanOpsId, String(payload.foto));
    return { success: true, message: `Anggota ${cleanNama} (${cleanOpsId}) berhasil ditambahkan.` };
  } catch (e) {
    return { success: false, message: 'Gagal menambah anggota: ' + e.message };
  }
}

function editAnggota(payload) {
  try {
    if (!payload || !verifyPin_(payload.pin)) return { success: false, message: 'Otorisasi ditolak: PIN Admin salah!' };
    const oldOpsId = String(payload.oldOpsId || '').trim();
    const newOpsId = String(payload.opsId || '').trim();
    const cleanNama = formatProperCase_(String(payload.nama || '').trim());
    const cleanKategori = String(payload.kategori || 'OPERATOR').toUpperCase().trim();
    const joinDate = String(payload.joinDate || '').trim();

    if (!oldOpsId || !newOpsId || !cleanNama) return { success: false, message: 'OPS ID dan Nama Lengkap tidak boleh kosong.' };
    const sheet = getMasterSheet_();
    const rowIndex = findRowByOpsId_(sheet, oldOpsId);
    if (rowIndex === -1) return { success: false, message: 'Data anggota tidak ditemukan.' };
    if (newOpsId !== oldOpsId && findRowByOpsId_(sheet, newOpsId) !== -1) {
      return { success: false, message: `OPS ID "${newOpsId}" sudah digunakan anggota lain.` };
    }

    ensureJoinDateHeader_(sheet);
    sheet.getRange(rowIndex, 2, 1, 3).setNumberFormat('@').setValues([[newOpsId, cleanNama, cleanKategori]]);
    sheet.getRange(rowIndex, 8).setNumberFormat('@').setValue(joinDate);

    if (payload.fotoAction === 'update' && payload.foto) {
      if (newOpsId !== oldOpsId) saveMemberPhoto_(oldOpsId, '');
      saveMemberPhoto_(newOpsId, String(payload.foto));
    } else if (payload.fotoAction === 'reset') {
      saveMemberPhoto_(oldOpsId, '');
      if (newOpsId !== oldOpsId) saveMemberPhoto_(newOpsId, '');
    } else if (newOpsId !== oldOpsId) {
      const existingPhoto = getMemberPhotoMap_()[oldOpsId] || '';
      if (existingPhoto) {
        saveMemberPhoto_(oldOpsId, '');
        saveMemberPhoto_(newOpsId, existingPhoto);
      }
    }
    return { success: true, message: `Profil ${cleanNama} (${newOpsId}) berhasil diperbarui.` };
  } catch (e) {
    return { success: false, message: 'Gagal memperbarui anggota: ' + e.message };
  }
}

function deleteAnggota(payload) {
  try {
    if (!payload || !verifyPin_(payload.pin)) return { success: false, message: 'Otorisasi ditolak: PIN Admin salah!' };
    const cleanOpsId = String(payload.opsId || '').trim();
    if (!cleanOpsId) return { success: false, message: 'OPS ID tidak valid.' };

    const sheet = getMasterSheet_();
    const rowIndex = findRowByOpsId_(sheet, cleanOpsId);
    if (rowIndex === -1) return { success: false, message: 'Anggota tidak ditemukan.' };

    const namaAnggota = sheet.getRange(rowIndex, 3).getValue();
    sheet.deleteRow(rowIndex);
    renumberMasterSheet_(sheet);
    saveMemberPhoto_(cleanOpsId, '');
    return { success: true, message: `Anggota ${namaAnggota} (${cleanOpsId}) berhasil dihapus dari daftar aktif.` };
  } catch (e) {
    return { success: false, message: 'Gagal menghapus anggota: ' + e.message };
  }
}

function getTodayStatusMap_(ss) {
  const map = {};
  const sheetAbsen = ss.getSheetByName('Data Absensi');
  if (!sheetAbsen || sheetAbsen.getLastRow() < 2) return map;
  const todayStr = getJakartaNow_().tglStr;
  sheetAbsen.getRange(2, 1, sheetAbsen.getLastRow() - 1, 7).getValues().forEach(r => {
    if (formatSheetDate_(r[1]) === todayStr && r[4]) {
      map[String(r[4]).trim()] = r[6] ? String(r[6]) : 'Hadir';
    }
  });
  return map;
}

function getAbsensiDashboardData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getMasterSheet_();
    const lastRow = sheet.getLastRow();
    const shiftInfoNow = getCurrentShiftInfo();
    const defaultStatus = shiftInfoNow.name.includes("Off") ? "Off" : "Hadir";
    const appSettings = getAppSettings_();

    if (lastRow < 2) return { data: [], shiftInfo: shiftInfoNow, holidays: HOLIDAYS_BE, settings: appSettings };

    const jkt = getJakartaNow_();
    const cycle = calculateShiftCycle_(jkt.year, jkt.month, jkt.day);
    let statusMap = getTodayStatusMap_(ss);

    if (jkt.nowMins >= cycle.startMins && Object.keys(statusMap).length < (lastRow - 1)) {
      autoAbsenHadirHarian();
      statusMap = getTodayStatusMap_(ss);
    }

    const data = sheet.getRange(2, 1, lastRow - 1, Math.min(8, Math.max(7, sheet.getLastColumn()))).getValues();
    const photoMap = getMemberPhotoMap_();

    const formattedData = data.map((row, idx) => {
      if (!row[1] && !row[2]) return null;
      const keluar = row[4] ? formatTime_(row[4]) : '';
      const masuk = row[5] ? formatTime_(row[5]) : '';
      const opsIdStr = String(row[1] || '').trim();
      return {
        no: row[0] || (idx + 1),
        id: opsIdStr,
        nama: formatProperCase_(row[2]),
        kategori: String(row[3] || 'OPERATOR').toUpperCase().trim(),
        jamKeluar: keluar,
        jamMasuk: masuk,
        durasi: (keluar && masuk) ? calculateDurationStr_(keluar, masuk) : '',
        joinDate: (row.length >= 8 && row[7]) ? formatSheetDate_(row[7]) : '',
        foto: photoMap[opsIdStr] || '',
        status: statusMap[opsIdStr] || defaultStatus
      };
    }).filter(Boolean);

    return { data: formattedData, shiftInfo: shiftInfoNow, holidays: HOLIDAYS_BE, settings: appSettings };
  } catch (error) {
    throw new Error("Gagal memproses data spreadsheet: " + error.message);
  }
}

// Alias kompatibilitas API
function getDashboardData() { return getAbsensiDashboardData(); }

function formatSheetDate_(val) {
  if (!val) return "";
  try {
    if (val instanceof Date) return Utilities.formatDate(val, "Asia/Jakarta", "yyyy-MM-dd");
    const s = String(val).trim();
    const isoMatch = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
    if (isoMatch) {
      return `${isoMatch[1]}-${String(Number(isoMatch[2])).padStart(2, '0')}-${String(Number(isoMatch[3])).padStart(2, '0')}`;
    }
    return s.substring(0, 10);
  } catch (e) {
    return "";
  }
}

function formatProperCase_(text) {
  return text ? String(text).toLowerCase().replace(/(?:^|\s)\S/g, a => a.toUpperCase()) : '';
}

function formatTime_(val) {
  if (!val) return '';
  if (val instanceof Date) return Utilities.formatDate(val, "Asia/Jakarta", "HH:mm:ss");
  return normalizeTimeInput_(val) || String(val).trim();
}

function timeToSeconds_(str) {
  const norm = normalizeTimeInput_(str);
  if (!norm) return null;
  const [h, m, s] = norm.split(':').map(Number);
  return h * 3600 + m * 60 + s;
}

function calculateDurationStr_(keluarStr, masukStr) {
  const s1 = timeToSeconds_(keluarStr), s2 = timeToSeconds_(masukStr);
  if (s1 === null || s2 === null) return '';
  let diffSecs = s2 - s1;
  if (diffSecs < 0) diffSecs += 86400;
  const h = Math.floor(diffSecs / 3600), m = Math.floor((diffSecs % 3600) / 60), s = diffSecs % 60;
  return `${h > 0 ? h + 'j ' : ''}${m}m ${s}d`;
}

function resetShiftData_() {
  try {
    const sheet = getMasterSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) sheet.getRange(2, 5, lastRow - 1, 3).clearContent();
    return { success: true, message: 'Data shift berhasil di-reset bersih.' };
  } catch (error) {
    return { success: false, message: 'Gagal mereset: ' + error.message };
  }
}
function resetShiftData() { return resetShiftData_(); }

function checkStatusKehadiran_(opsId) {
  const statusMap = getTodayStatusMap_(SpreadsheetApp.getActiveSpreadsheet());
  const defaultStatus = getCurrentShiftInfo().name.includes("Off") ? "Off" : "Hadir";
  return statusMap[String(opsId).trim()] || defaultStatus;
}

function findRowByOpsId_(sheet, opsId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  const target = String(opsId).trim();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === target) return i + 2;
  }
  return -1;
}

function recordTime_(opsId, type) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(8000)) return { success: false, message: 'Sistem sedang sibuk, coba beberapa saat lagi.' };
  try {
    const cleanType = String(type || '').toLowerCase().trim();
    if (cleanType !== 'keluar' && cleanType !== 'masuk') return { success: false, message: "Jenis waktu harus 'keluar' atau 'masuk'." };

    const status = checkStatusKehadiran_(opsId);
    if (status.toLowerCase() !== 'hadir') {
      return { success: false, message: `Gagal: Anggota berstatus '${status}'. Hanya status 'Hadir' yang bisa mencatat istirahat.` };
    }

    const sheet = getMasterSheet_();
    const rowIndex = findRowByOpsId_(sheet, opsId);
    if (rowIndex === -1) return { success: false, message: 'ID OPS tidak ditemukan.' };

    const timeString = Utilities.formatDate(new Date(), "Asia/Jakarta", "HH:mm:ss");
    if (cleanType === 'keluar') {
      sheet.getRange(rowIndex, 5).setNumberFormat('@').setValue(timeString);
      sheet.getRange(rowIndex, 6, 1, 2).clearContent();
      return { success: true, message: `Jam keluar (${timeString}) berhasil dicatat untuk ${opsId}.` };
    }
    const jamKeluarVal = sheet.getRange(rowIndex, 5).getValue();
    if (!jamKeluarVal) return { success: false, message: 'Gagal: Anggota belum melakukan Jam Keluar!' };
    const jamKeluarStr = formatTime_(jamKeluarVal);
    const durasiStr = calculateDurationStr_(jamKeluarStr, timeString);
    sheet.getRange(rowIndex, 5, 1, 3).setNumberFormat('@').setValues([[jamKeluarStr, timeString, durasiStr]]);
    return { success: true, message: `Jam masuk (${timeString}) & durasi (${durasiStr || '-'}) berhasil dicatat untuk ${opsId}.` };
  } catch (error) {
    return { success: false, message: 'Terjadi kesalahan sistem: ' + error.message };
  } finally {
    lock.releaseLock();
  }
}
function recordTime(opsId, type, pin) {
  return verifyPin_(pin) ? recordTime_(opsId, type) : { success: false, message: 'Otorisasi ditolak: PIN salah!' };
}

function undoTime_(opsId, type) {
  try {
    const cleanType = String(type || '').toLowerCase().trim();
    const sheet = getMasterSheet_();
    const rowIndex = findRowByOpsId_(sheet, opsId);
    if (rowIndex === -1) return { success: false, message: 'ID OPS tidak ditemukan.' };

    if (cleanType === 'keluar') {
      sheet.getRange(rowIndex, 5, 1, 3).clearContent();
      return { success: true, message: 'Berhasil membatalkan (Undo) Jam Keluar.' };
    }
    if (cleanType === 'masuk') {
      sheet.getRange(rowIndex, 6, 1, 2).clearContent();
      return { success: true, message: 'Berhasil membatalkan (Undo) Jam Masuk.' };
    }
    return { success: false, message: 'Jenis aksi tidak valid.' };
  } catch (error) {
    return { success: false, message: 'Terjadi kesalahan sistem: ' + error.message };
  }
}
function undoTime(opsId, type, pin) {
  return verifyPin_(pin) ? undoTime_(opsId, type) : { success: false, message: 'Otorisasi ditolak: PIN salah!' };
}

function editTimeRecord_(opsId, type, timeVal) {
  try {
    const cleanType = String(type || '').toLowerCase().trim();
    if (cleanType !== 'keluar' && cleanType !== 'masuk') return { success: false, message: "Jenis waktu harus 'keluar' atau 'masuk'." };

    const status = checkStatusKehadiran_(opsId);
    if (status.toLowerCase() !== 'hadir') {
      return { success: false, message: `Gagal: Anggota berstatus '${status}'. Tidak dapat mengedit jam istirahat.` };
    }

    const sheet = getMasterSheet_();
    const rowIndex = findRowByOpsId_(sheet, opsId);
    if (rowIndex === -1) return { success: false, message: 'ID OPS tidak ditemukan.' };

    const timeStr = normalizeTimeInput_(timeVal);
    if (!timeStr) return { success: false, message: 'Format jam tidak valid.' };

    const existingKeluar = sheet.getRange(rowIndex, 5).getValue();
    if (cleanType === 'masuk' && !existingKeluar) {
      return { success: false, message: 'Gagal: Isi Jam Keluar terlebih dahulu sebelum mengatur Jam Masuk.' };
    }

    sheet.getRange(rowIndex, cleanType === 'keluar' ? 5 : 6).setNumberFormat('@').setValue(timeStr);

    const [jamKeluarVal, jamMasukVal] = sheet.getRange(rowIndex, 5, 1, 2).getValues()[0];
    if (jamKeluarVal && jamMasukVal) {
      const kStr = formatTime_(jamKeluarVal), mStr = formatTime_(jamMasukVal);
      sheet.getRange(rowIndex, 5, 1, 3).setNumberFormat('@').setValues([[kStr, mStr, calculateDurationStr_(kStr, mStr)]]);
    } else {
      sheet.getRange(rowIndex, 7).clearContent();
    }
    return { success: true, message: `Berhasil mengedit jam ${cleanType} menjadi ${timeStr}.` };
  } catch (error) {
    return { success: false, message: 'Terjadi kesalahan sistem: ' + error.message };
  }
}
function editTimeRecord(opsId, type, timeVal, pin) {
  return verifyPin_(pin) ? editTimeRecord_(opsId, type, timeVal) : { success: false, message: 'Otorisasi ditolak: PIN salah!' };
}

function getSheetByNameOrCreate_(sheetName, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#E2E4E9");
  }
  return sheet;
}

function ensureAbsensiHeaders_(sheet) {
  if (!sheet.getRange(1, 8).getValue()) {
    sheet.getRange(1, 8, 1, 2).setValues([['Keterangan', 'Evidence']]).setFontWeight("bold").setBackground("#E2E4E9");
  }
}

function simpanEvidenceDrive_(evidence, labelRef, tanggalRef) {
  if (!evidence || !evidence.base64) return '';
  try {
    const folderName = 'Evidence_Absensi';
    const folders = DriveApp.getFoldersByName(folderName);
    const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

    const decoded = Utilities.base64Decode(String(evidence.base64));
    const rawName = String(evidence.fileName || 'evidence.jpg');
    const ext = rawName.includes('.') ? rawName.split('.').pop().replace(/[^a-zA-Z0-9]/g, '') : 'jpg';
    const safeLabel = String(labelRef || 'Tim').replace(/[^a-zA-Z0-9_-]/g, '_').slice(0, 40);
    const fileName = `${tanggalRef}_${safeLabel}.${ext || 'jpg'}`;

    const blob = Utilities.newBlob(decoded, evidence.mimeType || 'image/jpeg', fileName);
    const file = folder.createFile(blob);
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (shareErr) {
      console.warn('Izin berbagi publik dibatasi kebijakan domain: ' + shareErr.message);
    }
    return file.getUrl();
  } catch (err) {
    throw new Error('Gagal mengunggah evidence ke Google Drive (pastikan izin Drive sudah disetujui & Web App di-deploy ulang): ' + err.message);
  }
}

function cariNamaAnggotaByOpsId_(opsId) {
  try {
    const sheet = getMasterSheet_();
    const rowIndex = findRowByOpsId_(sheet, opsId);
    if (rowIndex !== -1) return String(sheet.getRange(rowIndex, 3).getValue()).trim();
  } catch (e) {}
  return '';
}

function recordAbsensi_(opsId, nama, status, tanggalInput, keteranganInput, evidenceInput) {
  if (opsId && typeof opsId === 'object') {
    const p = opsId;
    return recordAbsensiBulk_(Object.assign({}, p, {
      opsIds: p.opsIds || (p.opsId ? [p.opsId] : []),
      startDate: p.startDate || p.tanggal || getJakartaNow_().tglStr,
      endDate: p.endDate || p.tanggal || getJakartaNow_().tglStr
    }));
  }
  const tgl = tanggalInput ? String(tanggalInput).trim() : getJakartaNow_().tglStr;
  return recordAbsensiBulk_({
    opsIds: [opsId],
    startDate: tgl,
    endDate: tgl,
    status,
    keterangan: keteranganInput,
    evidence: evidenceInput,
    customNama: nama
  });
}
function recordAbsensi(opsId, nama, status, tanggalInput, pin, keteranganInput, evidenceInput) {
  return verifyPin_(pin)
    ? recordAbsensi_(opsId, nama, status, tanggalInput, keteranganInput, evidenceInput)
    : { success: false, message: 'Otorisasi ditolak: PIN salah!' };
}

function expandDateRange_(startStr, endStr) {
  const p1 = String(startStr || '').trim().split('-').map(Number);
  const p2 = String(endStr || startStr || '').trim().split('-').map(Number);
  if (p1.length !== 3 || p2.length !== 3) return null;

  const startUtc = Date.UTC(p1[0], p1[1] - 1, p1[2]);
  const endUtc = Date.UTC(p2[0], p2[1] - 1, p2[2]);
  if (isNaN(startUtc) || isNaN(endUtc) || endUtc < startUtc) return null;

  const diffDays = Math.round((endUtc - startUtc) / 86400000);
  if (diffDays > 61) return 'MAX_EXCEEDED';

  const dates = [];
  for (let i = 0; i <= diffDays; i++) {
    const d = new Date(startUtc + i * 86400000);
    const y = d.getUTCFullYear();
    const m = String(d.getUTCMonth() + 1).padStart(2, '0');
    const day = String(d.getUTCDate()).padStart(2, '0');
    dates.push({ iso: `${y}-${m}-${day}`, month: d.getUTCMonth() + 1, year: y });
  }
  return dates;
}

function normalizeTimeInput_(val) {
  const raw = String(val || '').trim();
  if (!raw) return '';
  const parts = raw.split(':');
  if (parts.length < 2 || parts.length > 3) return '';
  const h = parseInt(parts[0], 10);
  const m = parseInt(parts[1], 10);
  const s = parts.length === 3 ? parseInt(parts[2], 10) : 0;
  if (isNaN(h) || isNaN(m) || isNaN(s) || h < 0 || h > 23 || m < 0 || m > 59 || s < 0 || s > 59) return '';
  return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
}

function recordAbsensiBulk_(payload) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { success: false, message: 'Sistem sedang sibuk, coba beberapa saat lagi.' };
  try {
    const opsIds = Array.isArray(payload.opsIds)
      ? [...new Set(payload.opsIds.map(id => String(id || '').trim()).filter(Boolean))]
      : [];
    if (!opsIds.length) return { success: false, message: 'Pilih minimal 1 anggota terlebih dahulu.' };

    const dateList = expandDateRange_(payload.startDate, payload.endDate);
    if (dateList === 'MAX_EXCEEDED') return { success: false, message: 'Rentang tanggal maksimal 62 hari dalam sekali input.' };
    if (!dateList || !dateList.length) return { success: false, message: 'Rentang tanggal tidak valid (Tanggal Selesai tidak boleh lebih awal dari Tanggal Mulai).' };

    const statusRapi = normalizeStatus_(payload.status);
    if (!statusRapi) return { success: false, message: 'Keterangan kehadiran wajib dipilih.' };

    const masterSheet = getMasterSheet_();
    const namaMap = {};
    if (masterSheet && masterSheet.getLastRow() >= 2) {
      masterSheet.getRange(2, 2, masterSheet.getLastRow() - 1, 2).getValues().forEach(([idRaw, namaRaw]) => {
        const id = String(idRaw || '').trim();
        if (id) namaMap[id] = formatProperCase_(String(namaRaw || '').trim());
      });
    }

    const cleanKet = String(payload.keterangan || '').trim();
    const labelRef = opsIds.length === 1 ? `${opsIds[0]}_${namaMap[opsIds[0]] || ''}` : `${statusRapi}_${opsIds.length}_Anggota`;
    const evidenceUrl = simpanEvidenceDrive_(payload.evidence, labelRef, dateList[0].iso);

    const sheet = getSheetByNameOrCreate_('Data Absensi', ABSEN_HEADERS);
    ensureAbsensiHeaders_(sheet);

    const timeStr = Utilities.formatDate(new Date(), "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
    const existingData = sheet.getDataRange().getValues();
    const rowIndexMap = {};

    for (let i = 1; i < existingData.length; i++) {
      const rowDate = formatSheetDate_(existingData[i][1]);
      const rowId = String(existingData[i][4] || '').trim();
      if (rowDate && rowId) rowIndexMap[`${rowDate}|${rowId}`] = i;
    }

    const rowsToUpdate = [];
    const rowsToAppend = [];
    const customNama = payload.customNama ? formatProperCase_(String(payload.customNama).trim()) : '';

    opsIds.forEach(opsId => {
      const namaRapi = (opsIds.length === 1 && customNama) ? customNama : (namaMap[opsId] || cariNamaAnggotaByOpsId_(opsId) || opsId);
      dateList.forEach(dt => {
        const key = `${dt.iso}|${opsId}`;
        if (rowIndexMap[key] !== undefined) {
          const idx = rowIndexMap[key];
          rowsToUpdate.push({
            rowNum: idx + 1,
            values: [
              timeStr, dt.iso, dt.month, dt.year, opsId, namaRapi, statusRapi,
              cleanKet || String(existingData[idx][7] || ''),
              evidenceUrl || String(existingData[idx][8] || '')
            ]
          });
        } else {
          rowsToAppend.push([timeStr, dt.iso, dt.month, dt.year, opsId, namaRapi, statusRapi, cleanKet, evidenceUrl]);
        }
      });
    });

    rowsToUpdate.forEach(item => {
      sheet.getRange(item.rowNum, 1, 1, 2).setNumberFormat('@');
      sheet.getRange(item.rowNum, 1, 1, 9).setValues([item.values]);
    });

    if (rowsToAppend.length) {
      const startAppend = sheet.getLastRow() + 1;
      sheet.getRange(startAppend, 1, rowsToAppend.length, 2).setNumberFormat('@');
      sheet.getRange(startAppend, 1, rowsToAppend.length, 9).setValues(rowsToAppend);
    }

    const totalEntries = opsIds.length * dateList.length;
    const rangeInfo = dateList.length > 1
      ? `${dateList[0].iso} s/d ${dateList[dateList.length - 1].iso} (${dateList.length} hari)`
      : dateList[0].iso;

    return {
      success: true,
      message: `Absensi (${statusRapi}) disimpan untuk ${opsIds.length} anggota pada ${rangeInfo} (${totalEntries} catatan).`
    };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan absensi massal: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function recordAbsensiBulk(payload) {
  return (payload && verifyPin_(payload.pin))
    ? recordAbsensiBulk_(payload)
    : { success: false, message: 'Otorisasi ditolak: PIN salah!' };
}

function recordTimeBulk_(payload) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { success: false, message: 'Sistem sedang sibuk, coba beberapa saat lagi.' };
  try {
    const opsIds = Array.isArray(payload.opsIds)
      ? [...new Set(payload.opsIds.map(id => String(id || '').trim()).filter(Boolean))]
      : [];
    if (!opsIds.length) return { success: false, message: 'Pilih minimal 1 anggota terlebih dahulu.' };

    const cleanType = String(payload.type || '').toLowerCase().trim();
    if (cleanType !== 'keluar' && cleanType !== 'masuk') {
      return { success: false, message: "Jenis waktu harus 'keluar' atau 'masuk'." };
    }

    let timeString = Utilities.formatDate(new Date(), "Asia/Jakarta", "HH:mm:ss");
    if (payload.timeMode === 'manual') {
      const normalized = normalizeTimeInput_(payload.customTime);
      if (!normalized) return { success: false, message: 'Format jam manual tidak valid.' };
      timeString = normalized;
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getMasterSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'Data anggota kosong.' };

    const defaultStatus = getCurrentShiftInfo().name.includes("Off") ? "Off" : "Hadir";
    const statusMap = getTodayStatusMap_(ss);

    const rows = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
    const idToIdx = {};
    rows.forEach((r, idx) => {
      const id = String(r[1] || '').trim();
      if (id) idToIdx[id] = idx;
    });

    let successCount = 0, skippedNotHadir = 0, skippedNoKeluar = 0, skippedNotFound = 0;

    opsIds.forEach(opsId => {
      const idx = idToIdx[opsId];
      if (idx === undefined) { skippedNotFound++; return; }

      const status = statusMap[opsId] || defaultStatus;
      if (status.toLowerCase() !== 'hadir') { skippedNotHadir++; return; }

      if (cleanType === 'keluar') {
        rows[idx][4] = timeString;
        rows[idx][5] = '';
        rows[idx][6] = '';
        successCount++;
      } else {
        const jamKeluarVal = rows[idx][4];
        if (!jamKeluarVal) { skippedNoKeluar++; return; }
        const jamKeluarStr = formatTime_(jamKeluarVal);
        rows[idx][4] = jamKeluarStr;
        rows[idx][5] = timeString;
        rows[idx][6] = calculateDurationStr_(jamKeluarStr, timeString);
        successCount++;
      }
    });

    if (successCount > 0) {
      const timeCols = rows.map(r => [
        r[4] ? formatTime_(r[4]) : '',
        r[5] ? formatTime_(r[5]) : '',
        r[6] || ''
      ]);
      sheet.getRange(2, 5, timeCols.length, 3).setNumberFormat('@').setValues(timeCols);
    }

    const notes = [];
    if (skippedNotHadir > 0) notes.push(`${skippedNotHadir} bukan status Hadir`);
    if (skippedNoKeluar > 0) notes.push(`${skippedNoKeluar} belum Jam Keluar`);
    if (skippedNotFound > 0) notes.push(`${skippedNotFound} ID tidak ditemukan`);
    const noteStr = notes.length ? ` (Dilewati: ${notes.join(', ')})` : '';

    if (successCount === 0) {
      return { success: false, message: `Tidak ada data yang diperbarui${noteStr}.` };
    }

    return {
      success: true,
      message: `Jam ${cleanType} (${timeString}) dicatat untuk ${successCount} anggota${noteStr}.`
    };
  } catch (e) {
    return { success: false, message: 'Gagal mencatat waktu massal: ' + e.message };
  } finally {
    lock.releaseLock();
  }
}

function recordTimeBulk(payload) {
  return (payload && verifyPin_(payload.pin))
    ? recordTimeBulk_(payload)
    : { success: false, message: 'Otorisasi ditolak: PIN salah!' };
}

function autoAbsenHadirHarian(targetDateIso) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const sheetAnggota = getMasterSheet_();
    const sheetAbsen = getSheetByNameOrCreate_('Data Absensi', ABSEN_HEADERS);
    ensureAbsensiHeaders_(sheetAbsen);
    if (sheetAnggota.getLastRow() < 2) return;

    const now = new Date();
    let tglStr, year, month, day;
    if (targetDateIso && /^\d{4}-\d{2}-\d{2}$/.test(String(targetDateIso).trim())) {
      tglStr = String(targetDateIso).trim();
      [year, month, day] = tglStr.split('-').map(Number);
    } else {
      ({ year, month, day, tglStr } = getJakartaNow_(now));
    }

    const timeStr = Utilities.formatDate(now, "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
    const statusHariIni = calculateShiftCycle_(year, month, day).isOff ? "Off" : "Hadir";

    const absenHariIni = {};
    if (sheetAbsen.getLastRow() >= 2) {
      sheetAbsen.getRange(2, 2, sheetAbsen.getLastRow() - 1, 4).getValues().forEach(r => {
        if (formatSheetDate_(r[0]) === tglStr && r[3]) absenHariIni[String(r[3]).trim()] = true;
      });
    }

    const dataMasuk = [];
    sheetAnggota.getRange(2, 2, sheetAnggota.getLastRow() - 1, 2).getValues().forEach(([idRaw, namaRaw]) => {
      const opsId = String(idRaw || '').trim();
      const nama = formatProperCase_(namaRaw);
      if (opsId && nama && !absenHariIni[opsId]) {
        dataMasuk.push([timeStr, tglStr, month, year, opsId, nama, statusHariIni, '', '']);
      }
    });

    if (dataMasuk.length) {
      const startRow = sheetAbsen.getLastRow() + 1;
      sheetAbsen.getRange(startRow, 1, dataMasuk.length, 2).setNumberFormat('@');
      sheetAbsen.getRange(startRow, 1, dataMasuk.length, 9).setValues(dataMasuk);
    }
  } catch (error) {
    console.error("Gagal menjalankan Auto Absen: " + error.message);
  } finally {
    lock.releaseLock();
  }
}

function isiAbsensiTerlewat() {
  autoAbsenHadirHarian('2026-11-27');
  autoAbsenHadirHarian('2026-11-28');
}

function cekJadwalOtomatisHarian() {
  const now = new Date();
  const jkt = getJakartaNow_(now);
  const cycle = calculateShiftCycle_(jkt.year, jkt.month, jkt.day);

  if (jkt.nowMins >= cycle.startMins) {
    autoAbsenHadirHarian();
  }

  const yesterday = new Date(now.getTime() - 86400000);
  const jktPrev = getJakartaNow_(yesterday);
  const cyclePrev = calculateShiftCycle_(jktPrev.year, jktPrev.month, jktPrev.day);

  let resetWindow = '';
  if (cycle.num === '1' && jkt.nowMins >= 540 && jkt.nowMins < 600) {
    resetWindow = `${jkt.tglStr}_S1`;
  } else if (cycle.num === '2' && jkt.nowMins >= 1020 && jkt.nowMins < 1080) {
    resetWindow = `${jkt.tglStr}_S2`;
  } else if (cycle.num === '3' && jkt.nowMins >= 1425 && jkt.nowMins <= 1439) {
    resetWindow = `${jkt.tglStr}_S3`;
  } else if (cyclePrev.num === '3' && jkt.nowMins >= 0 && jkt.nowMins < 45) {
    resetWindow = `${jktPrev.tglStr}_S3`;
  }

  if (resetWindow) {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('LAST_SHIFT_RESET_TAG') !== resetWindow) {
      try { autoBackupEndShiftToDrive_(resetWindow); } catch (bErr) {}
      resetShiftData_();
      props.setProperty('LAST_SHIFT_RESET_TAG', resetWindow);
    }
  }
}

function pasangAlarmResetOtomatis() {
  ScriptApp.getProjectTriggers().forEach(t => {
    try { ScriptApp.deleteTrigger(t); } catch (e) {}
  });
  ScriptApp.newTrigger('cekJadwalOtomatisHarian').timeBased().everyMinutes(15).create();
  cekJadwalOtomatisHarian();
}

function setJadwalResetHarian() {
  pasangAlarmResetOtomatis();
}

function getRekapAbsensi(bulan, tahun) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetUtama = getMasterSheet_();
    const sheetAbsen = ss.getSheetByName('Data Absensi');
    const rekap = {};
    const statusKeyMap = {
      Hadir: ['hadir', 'detailHadir'],
      Sakit: ['sakit', 'detailSakit'],
      Izin: ['izin', 'detailIzin'],
      Cuti: ['cuti', 'detailCuti'],
      Off: ['off', 'detailOff'],
      Alpa: ['alpa', 'detailAlpa']
    };

    const newEntry = nama => ({
      nama: formatProperCase_(nama),
      hadir: 0, sakit: 0, izin: 0, cuti: 0, off: 0, alpa: 0,
      detailHadir: [], detailSakit: [], detailIzin: [], detailCuti: [], detailOff: [], detailAlpa: [],
      notes: []
    });

    if (sheetUtama && sheetUtama.getLastRow() >= 2) {
      sheetUtama.getRange(2, 2, sheetUtama.getLastRow() - 1, 2).getValues().forEach(([idRaw, namaRaw]) => {
        const id = String(idRaw || '').trim();
        if (id) rekap[id] = newEntry(namaRaw || '');
      });
    }

    if (sheetAbsen && sheetAbsen.getLastRow() >= 2) {
      const targetBulan = parseInt(bulan, 10), targetTahun = parseInt(tahun, 10);
      const dedupByDateId = {};
      sheetAbsen.getDataRange().getValues().slice(1).forEach((r, rowIdx) => {
        if (parseInt(r[2], 10) !== targetBulan || parseInt(r[3], 10) !== targetTahun) return;
        const opsId = String(r[4] || '').trim();
        if (!opsId) return;

        const isoDate = formatSheetDate_(r[1]);
        const day = isoDate ? parseInt(isoDate.split('-')[2], 10) : 0;
        const dedupKey = `${opsId}|${isoDate || day || rowIdx}`;

        dedupByDateId[dedupKey] = {
          opsId,
          nama: r[5] || '',
          day,
          status: normalizeStatus_(r[6]),
          ket: r.length >= 8 && r[7] ? String(r[7]).trim() : '',
          ev: r.length >= 9 && r[8] ? String(r[8]).trim() : ''
        };
      });

      Object.values(dedupByDateId).forEach(entry => {
        const { opsId, nama, day, status: st, ket, ev } = entry;
        if (!rekap[opsId]) rekap[opsId] = newEntry(nama);
        const pair = statusKeyMap[st];
        if (pair) {
          rekap[opsId][pair[0]]++;
          if (day > 0 && !rekap[opsId][pair[1]].includes(day)) rekap[opsId][pair[1]].push(day);
        }
        if (ket || ev) {
          rekap[opsId].notes.push({ day, status: st, keterangan: ket, evidence: ev });
        }
      });
    }

    const result = Object.keys(rekap).map(id => ({ id, ...rekap[id] })).sort((a, b) => a.nama.localeCompare(b.nama));
    return { success: true, data: result };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/* ============================================================================
 * BAGIAN 2: SCHEDULE OUTBOUND MEDAN DC (WEB APP 2)
 * ============================================================================ */

function getScheduleDashboardData() {
  return {
    outbound: getOutboundData(),
    gates: getGateStagingData()
  };
}

function normalisasiFilterShift(shiftInput) {
  if (!shiftInput) return 'ALL';
  const s = String(shiftInput).toLowerCase().trim();
  if (s === 'all' || s === 'semua' || s === 'semua shift') return 'ALL';
  if (s.includes('1') || s.includes('malam')) return 'Shift 1 (Malam)';
  if (s.includes('2') || s.includes('pagi')) return 'Shift 2 (Pagi)';
  if (s.includes('3') || s.includes('sore')) return 'Shift 3 (Sore)';
  return shiftInput;
}

function getJadwalByShift(shiftFilter, hanyaAktifHariIni) {
  const targetShift = normalisasiFilterShift(shiftFilter);
  const onlyToday = hanyaAktifHariIni === true || String(hanyaAktifHariIni).toLowerCase() === 'true';
  const semuaData = getOutboundData();

  const hasilFilter = semuaData.filter(item => {
    const cocokShift = targetShift === 'ALL' || item.shift === targetShift;
    const cocokHari = !onlyToday || item.isTodayActive === true;
    return cocokShift && cocokHari;
  }).map(item => ({
    etdOrigin: item.etdOrigin,
    arrivalTime: item.arrivalTime,
    route: item.route,
    cot: item.cot || '-',
    hasCot: item.hasCot,
    slot: item.slot || '-',
    lhScheme: item.lhScheme || '-',
    unitType: item.unitType || '-',
    activeDay: item.activeDay || '-',
    statusHariIni: item.isTodayActive ? 'ON' : 'OFF',
    shift: item.shift
  }));

  const ringkasanPerShift = {
    'Shift 1 (Malam)': semuaData.filter(i => i.shift === 'Shift 1 (Malam)' && (!onlyToday || i.isTodayActive)).length,
    'Shift 2 (Pagi)': semuaData.filter(i => i.shift === 'Shift 2 (Pagi)' && (!onlyToday || i.isTodayActive)).length,
    'Shift 3 (Sore)': semuaData.filter(i => i.shift === 'Shift 3 (Sore)' && (!onlyToday || i.isTodayActive)).length
  };

  return {
    filter_shift: targetShift,
    hanya_aktif_hari_ini: onlyToday,
    total_ditemukan: hasilFilter.length,
    ringkasan_jumlah_per_shift: ringkasanPerShift,
    jadwal: hasilFilter
  };
}

function getJadwalHariIni(shiftFilter) {
  return getJadwalByShift(shiftFilter || 'ALL', true);
}

function getOutboundData() {
  const cache = CacheService.getScriptCache();
  const cacheKey = "outbound_data_cache_v5";
  const cachedData = cache.get(cacheKey);
  if (cachedData) {
    try { return JSON.parse(cachedData); } catch (e) {}
  }

  try {
    const sheet = getTargetSheet();
    if (!sheet) return [];

    const lastRow = sheet.getLastRow();
    const lastCol = Math.max(sheet.getLastColumn(), 48);
    if (lastRow <= 1) return [];

    const data = sheet.getRange(1, 1, lastRow, lastCol).getDisplayValues();
    const headers = data[0].map(h => h.toString().trim().toLowerCase());

    const idxCOT = findHeaderIndex(headers, ['cot', 'cot / golden hours', 'golden hours']);
    const idxRoute = findHeaderIndex(headers, ['route', 'rute', 'tujuan', 'destination']);
    const idxSlot = findHeaderIndex(headers, ['slot']);
    const idxETD = findHeaderIndex(headers, ['etd origin', 'etd', 'jam berangkat']);
    const idxActiveDay = findHeaderIndex(headers, ['schedule active day', 'active day', 'hari aktif', 'hari']);
    const idxLHScheme = findHeaderIndex(headers, ['lh scheme', 'scheme', 'skema lh']);

    const hariIniObj = getHariIniInfo();
    const filteredData = [];

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row || row.length === 0 || row.every(cell => !cell.toString().trim())) continue;

      const etdRaw = idxETD !== -1 && row[idxETD] !== undefined ? row[idxETD] : '';
      const etdText = cleanETDFormat(etdRaw);
      const routeVal = idxRoute !== -1 && row[idxRoute] !== undefined ? row[idxRoute].trim() : (row[3] ? row[3].trim() : '');
      const cotVal = idxCOT !== -1 && row[idxCOT] !== undefined ? row[idxCOT].trim() : '';

      const lhSchemeVal = (idxLHScheme !== -1 && row[idxLHScheme] !== undefined && row[idxLHScheme] !== '') ? row[idxLHScheme].toString().trim() : '-';
      const unitTypeVal = (row[23] !== undefined && row[23].toString().trim() !== '') ? row[23].toString().trim() : '-';

      if (!routeVal && !etdText) continue;

      let activeDayVal = idxActiveDay !== -1 && row[idxActiveDay] !== undefined ? row[idxActiveDay].trim() : '';
      if (!activeDayVal && row[2]) activeDayVal = row[2].trim();

      const totalMenit = hitungTotalMenit(etdText);
      const shift = hitungShift(totalMenit);
      const arrivalTime = hitungArrivalTime(etdText);
      const isTodayActive = cekHariAktif(activeDayVal, hariIniObj);

      const etas = [];
      for (let col = 29; col <= 47; col += 2) {
        if (row[col] !== undefined && row[col].toString().trim() !== '') {
          etas.push(cleanETDFormat(row[col]));
        } else {
          etas.push('-');
        }
      }

      filteredData.push({
        cot: cotVal,
        hasCot: cotVal !== '' && cotVal !== '-' && cotVal.toLowerCase() !== 'no data onsite',
        route: routeVal,
        slot: idxSlot !== -1 && row[idxSlot] !== undefined ? row[idxSlot].trim() : '',
        lhScheme: lhSchemeVal,
        unitType: unitTypeVal,
        etdOrigin: etdText || etdRaw.trim(),
        arrivalTime: arrivalTime,
        activeDay: activeDayVal,
        isTodayActive: isTodayActive,
        shift: shift,
        totalMenit: totalMenit,
        etas: etas
      });
    }

    filteredData.sort((a, b) => a.totalMenit - b.totalMenit);

    const jsonString = JSON.stringify(filteredData);
    if (jsonString.length < 90000) {
      cache.put(cacheKey, jsonString, 180);
    }
    return filteredData;
  } catch (error) {
    console.error("Error pada getOutboundData: " + error.message);
    return [];
  }
}

function getGateStagingData() {
  const cache = CacheService.getScriptCache();
  const cacheKey = "gate_staging_cache_v4";
  const cachedData = cache.get(cacheKey);
  if (cachedData) {
    try { return JSON.parse(cachedData); } catch (e) {}
  }

  try {
    const ss = getSpreadsheet();
    if (!ss) return [];

    const sheet = ss.getSheetByName("staging outbound") ||
                  ss.getSheetByName("staging") ||
                  ss.getSheets().find(s => s.getName().toLowerCase().includes("staging"));
    if (!sheet) return [];

    const rangeAll = sheet.getDataRange();
    const data = rangeAll.getDisplayValues();
    if (data.length <= 1) return [];

    // Isi otomatis seluruh sel yang di-merge (baik kolom GATE maupun LOADER/PIC)
    try {
      const merged = rangeAll.getMergedRanges();
      merged.forEach(mr => {
        const r1 = mr.getRow() - 1;
        const r2 = mr.getLastRow() - 1;
        const c1 = mr.getColumn() - 1;
        const c2 = mr.getLastColumn() - 1;
        const topVal = (data[r1] && data[r1][c1] !== undefined) ? data[r1][c1] : '';
        if (topVal !== '') {
          for (let rr = r1; rr <= r2; rr++) {
            for (let cc = c1; cc <= c2; cc++) {
              if (data[rr]) data[rr][cc] = topVal;
            }
          }
        }
      });
    } catch (mergeErr) {}

    let headerRowIdx = 0;
    for (let r = 0; r < Math.min(5, data.length); r++) {
      const rowLower = data[r].map(h => h.toString().trim().toLowerCase());
      const hasGateCol = findHeaderIndex(rowLower, ['gate', 'pintu', 'no gate', 'no. gate', 'gate staging']) !== -1;
      const hasRouteCol = findHeaderIndex(rowLower, ['route', 'rute', 'tujuan', 'destination']) !== -1;
      if (hasGateCol && hasRouteCol) {
        headerRowIdx = r;
        break;
      }
    }

    const headers = data[headerRowIdx].map(h => h.toString().trim().toLowerCase());
    const routeIdx = findHeaderIndex(headers, ['route', 'rute', 'tujuan', 'destination']);
    const gateIdx = findHeaderIndex(headers, ['gate', 'pintu', 'no gate', 'no. gate', 'gate staging']);
    let ownerIdx = findHeaderIndex(headers, [
      'pemilik gate', 'nama pemilik', 'pemilik', 'pic gate', 'pic',
      'penanggung jawab', 'pj', 'koordinator', 'korlap', 'operator',
      'petugas', 'handler', 'loader', 'checker', 'nama', 'name',
      'owner', 'staff', 'anggota', 'personil', 'personel', 'team', 'tim', 'leader', 'mp', 'manpower'
    ]);

    if (ownerIdx === -1) {
      const skipHeaders = ['no', 'no.', 'nomor', 'ket', 'keterangan', 'note', 'notes', 'catatan', 'shift', 'etd', 'slot', 'status'];
      for (let c = 0; c < headers.length; c++) {
        if (c !== gateIdx && c !== routeIdx && headers[c] && !skipHeaders.includes(headers[c])) {
          ownerIdx = c;
          break;
        }
      }
    }

    const gatesMap = {};
    for (let i = 1; i <= 20; i++) {
      gatesMap[i] = { id: i, owners: [], routes: [], routeDetails: [] };
    }

    let currentGateNum = null;
    let currentGateOwnerRaw = '';

    const tambahOwnerUnik = (targetList, namaBaru) => {
      if (!namaBaru || namaBaru === '-') return;
      const exists = targetList.some(existing => existing.toLowerCase() === namaBaru.toLowerCase());
      if (!exists) targetList.push(namaBaru);
    };

    for (let i = headerRowIdx + 1; i < data.length; i++) {
      const row = data[i];
      if (!row || row.length === 0 || row.every(cell => !cell.toString().trim())) continue;

      let currentRoute = '';
      if (routeIdx !== -1 && row[routeIdx] !== undefined) {
        currentRoute = row[routeIdx].toString().trim();
      }

      if (gateIdx !== -1 && row[gateIdx] !== undefined) {
        let gVal = row[gateIdx].toString().trim();
        if (gVal !== '') {
          const matchNum = gVal.match(/\d+/);
          const num = matchNum ? parseInt(matchNum[0], 10) : NaN;
          if (!isNaN(num) && num >= 1 && num <= 100) {
            if (num !== currentGateNum) {
              currentGateNum = num;
              currentGateOwnerRaw = '';
            }
            if (!gatesMap[currentGateNum]) {
              gatesMap[currentGateNum] = { id: currentGateNum, owners: [], routes: [], routeDetails: [] };
            }
          } else {
            currentGateNum = null;
            currentGateOwnerRaw = '';
          }
        }
      }

      if (currentGateNum !== null && gatesMap[currentGateNum]) {
        if (ownerIdx !== -1 && row[ownerIdx] !== undefined) {
          const oVal = row[ownerIdx].toString().trim();
          if (oVal !== '' && oVal !== '-') {
            currentGateOwnerRaw = oVal;
          }
        }

        const rowOwners = [];
        if (currentGateOwnerRaw) {
          currentGateOwnerRaw
            .split(/[\r\n,;&/]+/)
            .map(o => o.trim())
            .filter(o => o && o !== '-')
            .forEach(o => {
              tambahOwnerUnik(gatesMap[currentGateNum].owners, o);
              tambahOwnerUnik(rowOwners, o);
            });
        }

        if (currentRoute !== '' && currentRoute !== '-') {
          let routeArray = currentRoute.split(/[\r\n]+/).map(r => r.trim()).filter(r => r && r !== '-');
          routeArray.forEach(r => {
            if (!gatesMap[currentGateNum].routes.includes(r)) {
              gatesMap[currentGateNum].routes.push(r);
              gatesMap[currentGateNum].routeDetails.push({ route: r, owners: [...rowOwners] });
            } else {
              const existingDetail = gatesMap[currentGateNum].routeDetails.find(d => d.route === r);
              if (existingDetail) {
                rowOwners.forEach(o => tambahOwnerUnik(existingDetail.owners, o));
              }
            }
          });
        }
      }
    }

    const result = Object.values(gatesMap)
      .sort((a, b) => a.id - b.id)
      .map(gate => ({ id: gate.id, owners: gate.owners, routes: gate.routes, routeDetails: gate.routeDetails }));

    const jsonString = JSON.stringify(result);
    if (jsonString.length < 90000) {
      cache.put(cacheKey, jsonString, 180);
    }
    return result;
  } catch (error) {
    console.error("Error getGateStagingData: " + error.message);
    return [];
  }
}

function simpanDataKeSheet(rows, actorRole) {
  if (String(actorRole || '').toUpperCase().trim() === 'TAMU') return { success: false, message: 'Akses ditolak: Mode Tamu bersifat Read-Only.' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { success: false, message: "Sistem sedang sibuk memperbarui data. Silakan coba beberapa saat lagi." };
  }

  try {
    let sheet = getTargetSheet();
    if (!sheet) {
      const ss = getSpreadsheet();
      sheet = ss.insertSheet("outbound");
    }

    sheet.clear();

    if (rows && rows.length > 0) {
      const maxCols = Math.max(...rows.map(r => r.length));
      const uniformRows = rows.map(r => {
        let newRow = [...r];
        while (newRow.length < maxCols) newRow.push("");
        return newRow;
      });
      sheet.getRange(1, 1, uniformRows.length, maxCols).setValues(uniformRows);
    }

    const cache = CacheService.getScriptCache();
    cache.remove("outbound_data_cache_v5");
    cache.remove("gate_staging_cache_v4");

    return { success: true };
  } catch (error) {
    return { success: false, message: error.message };
  } finally {
    lock.releaseLock();
  }
}

function getSpreadsheet() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    try { return SpreadsheetApp.openById(SPREADSHEET_ID); }
    catch (e) { console.error("Gagal membuka via openById: " + e.message); }
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getTargetSheet() {
  const ss = getSpreadsheet();
  if (!ss) return null;
  return ss.getSheetByName("outbound") ||
         ss.getSheetByName("Schedule Outbound") ||
         ss.getSheetByName("schedule Outbound") ||
         ss.getSheets().find(s => s.getName().toLowerCase().includes("outbound")) ||
         null;
}

function cleanETDFormat(rawVal) {
  if (!rawVal) return '';
  let str = rawVal.toString().trim().replace('.', ':');
  const match = str.match(/(\d{1,2}):(\d{1,2})/);
  if (!match) return str;
  const jam = match[1].padStart(2, '0');
  const menit = match[2].padEnd(2, '0').slice(0, 2);
  return `${jam}:${menit}`;
}

function findHeaderIndex(headers, possibleNames) {
  let idx = headers.findIndex(h => possibleNames.includes(h));
  if (idx === -1) {
    idx = headers.findIndex(h => possibleNames.some(p => {
      if (p.length <= 2) {
        const words = h.split(/[^a-z0-9]+/).filter(Boolean);
        return words.includes(p);
      }
      return h.includes(p);
    }));
  }
  return idx;
}

function getHariIniInfo() {
  const now = new Date();
  const dayNum = now.getDay();
  const dayTokens = [
    ['sun', 'sunday', 'minggu', 'min'],
    ['mon', 'monday', 'senin', 'sen'],
    ['tue', 'tues', 'tuesday', 'selasa', 'sel'],
    ['wed', 'wednesday', 'rabu', 'rab'],
    ['thu', 'thur', 'thurs', 'thursday', 'kamis', 'kam'],
    ['fri', 'friday', 'jumat', 'jum'],
    ['sat', 'saturday', 'sabtu', 'sab']
  ];
  return { dayNum: dayNum, activeTokens: dayTokens[dayNum] };
}

function cekHariAktif(activeDayStr, hariIniObj) {
  if (!activeDayStr) return false;
  const str = activeDayStr.toLowerCase().trim();
  if (str.includes('daily') || str.includes('everyday') || str.includes('setiap hari')) return true;
  const rangeMatch = str.match(/([a-z]+)\s*[\-\~to]+\s*([a-z]+)/);
  if (rangeMatch) {
    const startDayNum = getDayNumFromToken(rangeMatch[1]);
    const endDayNum = getDayNumFromToken(rangeMatch[2]);
    if (startDayNum !== -1 && endDayNum !== -1) {
      const currentDayNum = hariIniObj.dayNum;
      if (startDayNum <= endDayNum) {
        if (currentDayNum >= startDayNum && currentDayNum <= endDayNum) return true;
      } else {
        if (currentDayNum >= startDayNum || currentDayNum <= endDayNum) return true;
      }
    }
  }
  const items = str.split(/[,/|\s]+/).map(item => item.trim()).filter(Boolean);
  return items.some(item => hariIniObj.activeTokens.includes(item));
}

function getDayNumFromToken(token) {
  const dayTokens = [
    ['sun', 'sunday', 'minggu', 'min'],
    ['mon', 'monday', 'senin', 'sen'],
    ['tue', 'tues', 'tuesday', 'selasa', 'sel'],
    ['wed', 'wednesday', 'rabu', 'rab'],
    ['thu', 'thur', 'thurs', 'thursday', 'kamis', 'kam'],
    ['fri', 'friday', 'jumat', 'jum'],
    ['sat', 'saturday', 'sabtu', 'sab']
  ];
  return dayTokens.findIndex(tokens => tokens.includes(token));
}

function hitungTotalMenit(etd) {
  if (!etd) return 9999;
  const match = etd.match(/(\d{1,2}):(\d{2})/);
  if (!match) return 9999;
  return parseInt(match[1], 10) * 60 + parseInt(match[2], 10);
}

function hitungArrivalTime(etd) {
  if (!etd) return '-';
  const match = etd.match(/(\d{1,2}):(\d{2})/);
  if (!match) return '-';
  let total = parseInt(match[1], 10) * 60 + parseInt(match[2], 10) - 210;
  if (total < 0) total += 1440;
  const arrJam = Math.floor(total / 60).toString().padStart(2, '0');
  const arrMenit = (total % 60).toString().padStart(2, '0');
  return `${arrJam}:${arrMenit}`;
}

function hitungShift(totalMenit) {
  if (totalMenit === 9999) return 'Shift Tidak Terdefinisi';
  if (totalMenit >= 16 && totalMenit <= 555) return 'Shift 1 (Malam)';
  if (totalMenit > 555 && totalMenit <= 1035) return 'Shift 2 (Pagi)';
  if (totalMenit > 1035 || (totalMenit >= 0 && totalMenit <= 15)) return 'Shift 3 (Sore)';
  return 'Lainnya';
}

/* ============================================================================
 * BAGIAN 3: MONITORING OUTBOUND / PENDING LINE HAUL (WEB APP 3)
 * ============================================================================ */

function extractNumber(val) {
  if (!val) return 0;
  let str = String(val).trim();
  let match = str.match(/^([0-9.,]+)/);
  if (match) {
    let numStr = match[1].replace(/[.,]/g, '');
    return parseInt(numStr, 10) || 0;
  }
  return 0;
}

function getDetailString(val) {
  if (!val || val === "-" || val === "0" || val === "0 (-)") return "";
  let str = String(val).trim();
  let match = str.match(/\(([^)]+)\)/);
  if (match && match[1] && match[1] !== "-") {
    return match[1].trim();
  }
  return "";
}

function parseTypes(rawVal, mapObj) {
  if (rawVal && String(rawVal) !== "-" && String(rawVal) !== "0" && String(rawVal) !== "0 (-)") {
    let str = String(rawVal).trim();
    let matchDetail = str.match(/\(([^)]+)\)/);
    if (matchDetail && matchDetail[1]) {
      let parts = matchDetail[1].split(',');
      parts.forEach(function(part) {
        let subMatch = part.trim().match(/^(\d+)\s+(.+)$/);
        if (subMatch) {
          let qty = parseInt(subMatch[1], 10) || 0;
          let typeName = subMatch[2].trim();
          mapObj[typeName] = (mapObj[typeName] || 0) + qty;
        }
      });
    }
  }
}

function mapToStr(mapObj) {
  let arr = [];
  for (let type in mapObj) {
    arr.push(`${mapObj[type]} ${type}`);
  }
  return arr.length > 0 ? arr.join(', ') : '-';
}

function getShiftKey() {
  const now = new Date();
  const timeZone = "Asia/Jakarta";
  const hours = parseInt(Utilities.formatDate(now, timeZone, "HH"), 10);
  const minutes = parseInt(Utilities.formatDate(now, timeZone, "mm"), 10);
  const totalMins = hours * 60 + minutes;

  let dateObj = new Date(now);
  let shiftNum = 1;

  if (totalMins >= 0 && totalMins <= 15) {
    dateObj.setDate(dateObj.getDate() - 1);
    shiftNum = 3;
  } else if (totalMins >= 16 && totalMins <= 555) {
    shiftNum = 1;
  } else if (totalMins >= 556 && totalMins <= 1035) {
    shiftNum = 2;
  } else {
    shiftNum = 3;
  }

  const dateStr = Utilities.formatDate(dateObj, timeZone, "yyyy-MM-dd");
  return `${dateStr}_Shift${shiftNum}`;
}

function checkAndResetShiftActionPlans(ss) {
  let sheet = ss.getSheetByName("action_plan_data");
  if (!sheet) {
    sheet = ss.insertSheet("action_plan_data");
    sheet.appendRow(["Route", "Action", "ShiftKey"]);
    return {};
  }

  const currentShiftKey = getShiftKey();
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return {};

  const recordedShiftKey = String(data[1][2]).trim();
  if (recordedShiftKey && recordedShiftKey !== currentShiftKey) {
    sheet.clearContents();
    sheet.appendRow(["Route", "Action", "ShiftKey"]);
    return {};
  }

  let map = {};
  for (let i = 1; i < data.length; i++) {
    let r = String(data[i][0]).trim();
    let act = String(data[i][1]).trim();
    if (r) map[r] = act;
  }
  return map;
}

function saveActionPlan(route, action, actorRole) {
  if (String(actorRole || '').toUpperCase().trim() === 'TAMU') return { success: false, message: 'Akses ditolak: Mode Tamu bersifat Read-Only.' };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("action_plan_data");
    if (!sheet) {
      sheet = ss.insertSheet("action_plan_data");
      sheet.appendRow(["Route", "Action", "ShiftKey"]);
    }

    const currentShiftKey = getShiftKey();
    const data = sheet.getDataRange().getValues();

    if (data.length > 1 && String(data[1][2]).trim() !== currentShiftKey) {
      sheet.clearContents();
      sheet.appendRow(["Route", "Action", "ShiftKey"]);
      sheet.appendRow([route, action, currentShiftKey]);
      return { success: true, shiftReset: true };
    }

    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(route).trim()) {
        sheet.getRange(i + 1, 2).setValue(action);
        sheet.getRange(i + 1, 3).setValue(currentShiftKey);
        found = true;
        break;
      }
    }

    if (!found) {
      sheet.appendRow([route, action, currentShiftKey]);
    }
    return { success: true };
  } catch (err) {
    return { error: err.message };
  }
}

function saveRawDataToSheet(parsedArray, actorRole) {
  if (String(actorRole || '').toUpperCase().trim() === 'TAMU') return { success: false, message: 'Akses ditolak: Mode Tamu bersifat Read-Only.' };
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName("raw data");
    if (!sheet) {
      sheet = ss.insertSheet("raw data");
    }
    sheet.clearContents();
    if (parsedArray && parsedArray.length > 0) {
      sheet.getRange(1, 1, parsedArray.length, parsedArray[0].length).setValues(parsedArray);
    }
    return { success: true, message: "Raw data berhasil disinkronkan ke Google Sheets!" };
  } catch (err) {
    return { error: "Gagal menyimpan raw data: " + err.message };
  }
}

function getMonitoringDashboardData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rawDataSheet = ss.getSheetByName("raw data");
    const scheduleSheet = ss.getSheetByName("schedule Outbound") ||
                          ss.getSheetByName("Schedule Outbound") ||
                          ss.getSheetByName("outbound");

    if (!rawDataSheet || !scheduleSheet) {
      return { error: "Sheet 'raw data' atau 'outbound / schedule Outbound' tidak ditemukan." };
    }

    const savedActionMap = checkAndResetShiftActionPlans(ss);
    const rawData = rawDataSheet.getDataRange().getValues();
    const scheduleData = scheduleSheet.getDataRange().getValues();

    let routesMap = {};
    let amplasScheduleSlots = {};

    for (let i = 1; i < scheduleData.length; i++) {
      let route = scheduleData[i][4];
      if (!route || String(route).trim() === "") continue;

      let routeStr = String(route).trim();
      let cleanRoute = routeStr.replace(/\s+/g, ' ');

      let slot = scheduleData[i][20] ? String(scheduleData[i][20]).trim() : "-";
      let slotNum = parseInt(slot, 10);

      let etd = scheduleData[i][28];
      if (etd instanceof Date) {
        etd = Utilities.formatDate(etd, "Asia/Jakarta", "HH:mm");
      } else if (!etd) {
        etd = "-";
      } else {
        etd = String(etd);
      }

      let routeLower = routeStr.toLowerCase();
      if (routeLower.includes("medan amplas dc") || routeLower.includes("medan deli dc")) {
        if (!isNaN(slotNum) && slotNum >= 1 && slotNum <= 12) {
          amplasScheduleSlots[slotNum] = { slot: slotNum, etd: etd, route: routeStr };
        }
      }

      if (cleanRoute === "Medan DC > Medan Amplas DC" || cleanRoute.toLowerCase().includes("medan amplas dc")) continue;

      let slotText = `Slot ${slot} (${etd})`;
      if (!routesMap[routeStr]) {
        let destString = routeStr.includes('>') ? routeStr.split('>')[1] : routeStr;
        let destHubs = destString.split(/[-–]/).map(function(s) {
          return String(s).trim().toLowerCase();
        });

        routesMap[routeStr] = {
          route: routeStr,
          destHubs: destHubs,
          slotsETD: [],
          packed: 0,
          toPackRawList: [],
          inFacility: 0,
          hubsDetail: [],
          autoPreload: false
        };
      }

      if (routesMap[routeStr].slotsETD.indexOf(slotText) === -1) {
        routesMap[routeStr].slotsETD.push(slotText);
      }
    }

    let startIndex = 10;
    for (let i = 0; i < rawData.length; i++) {
      let val = String(rawData[i][0]).trim();
      if (val === "Subsequent Station Cluster") {
        startIndex = i + 1;
        break;
      }
    }

    let grandPacked = 0;
    let grandInFacility = 0;
    let grandToPack = 0;

    let packedTypesMap = {};
    let toPackTypesMap = {};
    let inFacilityTypesMap = {};

    let amplasPacked = 0;
    let amplasInFacility = 0;
    let amplasToPackList = [];
    let amplasHubsDetail = [];
    let hubStatsMap = {};
    let amplasAutoPreload = false;

    for (let i = startIndex; i < rawData.length; i++) {
      let hubDC = String(rawData[i][0]).trim();
      let hubDCLower = hubDC.toLowerCase();

      if (!hubDC || hubDCLower === "select" || hubDCLower === "") continue;

      let rawPacked = rawData[i][5] !== "" && rawData[i][5] !== undefined ? String(rawData[i][5]) : "-";
      let rawToPack = rawData[i][6] !== "" && rawData[i][6] !== undefined ? String(rawData[i][6]) : "-";
      let rawInFacility = rawData[i][7] !== "" && rawData[i][7] !== undefined ? String(rawData[i][7]) : "-";

      let packedNum = extractNumber(rawPacked);
      let inFacilityNum = extractNumber(rawInFacility);
      let toPackNum = extractNumber(rawToPack);
      let loadingTripsNum = extractNumber(rawData[i][1]);

      let packedDet = getDetailString(rawPacked);
      let toPackDet = getDetailString(rawToPack);
      let inFacilityDet = getDetailString(rawInFacility);

      grandPacked += packedNum;
      grandInFacility += inFacilityNum;
      grandToPack += toPackNum;

      parseTypes(rawPacked, packedTypesMap);
      parseTypes(rawToPack, toPackTypesMap);
      parseTypes(rawInFacility, inFacilityTypesMap);

      if (!hubStatsMap[hubDC]) {
        hubStatsMap[hubDC] = {
          hub: hubDC,
          packed: 0, packedDetList: [],
          toPack: 0, toPackDetList: [],
          inFacility: 0, inFacilityDetList: []
        };
      }
      hubStatsMap[hubDC].packed += packedNum;
      if (packedDet) hubStatsMap[hubDC].packedDetList.push(packedDet);

      hubStatsMap[hubDC].toPack += toPackNum;
      if (toPackDet) hubStatsMap[hubDC].toPackDetList.push(toPackDet);

      hubStatsMap[hubDC].inFacility += inFacilityNum;
      if (inFacilityDet) hubStatsMap[hubDC].inFacilityDetList.push(inFacilityDet);

      let hubDetailObj = {
        hub: hubDC,
        packed: packedNum,
        packedDetail: packedDet,
        toPack: toPackNum,
        toPackDetail: toPackDet,
        inFacility: inFacilityNum,
        inFacilityDetail: inFacilityDet
      };

      if (hubDCLower === "medan amplas dc" || hubDCLower === "medan deli dc") {
        amplasPacked += packedNum;
        amplasInFacility += inFacilityNum;

        if (loadingTripsNum >= 1) {
          amplasAutoPreload = true;
        }

        if (rawToPack && rawToPack !== "-" && rawToPack !== "0" && rawToPack !== "0 (-)") {
          amplasToPackList.push(rawToPack);
        }
        amplasHubsDetail.push(hubDetailObj);
        continue;
      }

      for (let key in routesMap) {
        if (routesMap[key].destHubs.indexOf(hubDCLower) !== -1) {
          routesMap[key].packed += packedNum;
          routesMap[key].inFacility += inFacilityNum;

          if (loadingTripsNum >= 1) {
            routesMap[key].autoPreload = true;
          }

          if (rawToPack && rawToPack !== "-" && rawToPack !== "0" && rawToPack !== "0 (-)") {
            routesMap[key].toPackRawList.push(rawToPack);
          }
          routesMap[key].hubsDetail.push(hubDetailObj);
        }
      }
    }

    let hubBreakdown = [];
    for (let key in hubStatsMap) {
      let h = hubStatsMap[key];
      hubBreakdown.push({
        hub: h.hub,
        packed: h.packed,
        packedDetail: h.packedDetList.join(' | '),
        toPack: h.toPack,
        toPackDetail: h.toPackDetList.join(' | '),
        inFacility: h.inFacility,
        inFacilityDetail: h.inFacilityDetList.join(' | ')
      });
    }

    let aggregatedList = [];
    let amplasSlotsArr = [];
    for (let s = 1; s <= 12; s++) {
      let slotInfo = amplasScheduleSlots[s];
      let etd = slotInfo ? slotInfo.etd : "-";
      let routeText = slotInfo ? slotInfo.route : "";
      let hasMedanDeli = routeText.toLowerCase().includes("medan deli dc");

      amplasSlotsArr.push({
        slotNum: s,
        etd: etd,
        isRed: !hasMedanDeli
      });
    }

    aggregatedList.push({
      route: "Medan DC > Medan Amplas DC - Medan Deli DC",
      isAmplasCustom: true,
      amplasSlots: amplasSlotsArr,
      slotsETD: [],
      packed: amplasPacked,
      toPackRawStr: amplasToPackList.length > 0 ? amplasToPackList.join('<br>') : '-',
      inFacility: amplasInFacility,
      hubsDetail: amplasHubsDetail,
      autoPreload: amplasAutoPreload
    });

    for (let key in routesMap) {
      let routeData = routesMap[key];
      routeData.toPackRawStr = routeData.toPackRawList.length > 0 ? routeData.toPackRawList.join('<br>') : '-';
      delete routeData.destHubs;
      delete routeData.toPackRawList;
      aggregatedList.push(routeData);
    }

    return {
      aggregatedData: aggregatedList,
      hubBreakdown: hubBreakdown,
      actionPlans: savedActionMap,
      totals: {
        packed: grandPacked,
        packedBreakdown: mapToStr(packedTypesMap),
        toPack: grandToPack,
        toPackBreakdown: mapToStr(toPackTypesMap),
        inFacility: grandInFacility,
        inFacilityBreakdown: mapToStr(inFacilityTypesMap)
      },
      updateTime: Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss")
    };
  } catch (err) {
    return { error: "Terjadi kesalahan pada sistem Apps Script: " + err.message };
  }
}

/* ============================================================================
 * UNIFIED API ENDPOINT (doPost)
 * ============================================================================ */

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    initSecurityProps_();
    const payload = JSON.parse(e.postData.contents);

    // Jalur RPC khusus frontend GitHub Pages / Median.co (hanya fungsi UI yang aman & terproteksi PIN)
    if (payload.mode === "web_rpc" && payload.fn) {
      const webRpcMap = {
        getAbsensiDashboardData, getScheduleDashboardData, getMonitoringDashboardData,
        getGateStagingData, getRekapAbsensi, loginAnggota, loginTamu, registerBiometricToken,
        addAnggota, editAnggota, deleteAnggota, saveAppSettings, changeAdminPin,
        recordTime, undoTime, editTimeRecord, recordAbsensi, recordAbsensiBulk, recordTimeBulk,
        simpanDataKeSheet, saveActionPlan, saveRawDataToSheet,
        saveAdminOpsConfig, saveAdminBroadcast, saveAdminPermissions,
        verifySpreadsheetStructure, exportAdminBackupJson, importAdminBackupJson, saveGeminiApiKey, askAiOutbound, getAuditLogs, getRTTData, getBujasSpreadsheetData
      };
      const fnTarget = webRpcMap[payload.fn];
      if (typeof fnTarget !== "function") {
        return jsonOut_({ status: "error", message: "Fungsi '" + payload.fn + "' tidak diizinkan." });
      }
      const args = Array.isArray(payload.args) ? payload.args : [];
      const result = fnTarget.apply(null, args);
      return jsonOut_({ status: "success", data: result });
    }

    if (!verifyApiToken_(payload.token)) {
      return jsonOut_({ status: "error", message: "Akses ditolak" });
    }

    const apiFunctionMap = {
      // Web App 1 (Absensi & Break)
      getCurrentShiftInfo, getDashboardData, getAbsensiDashboardData, getRekapAbsensi,
      autoAbsenHadirHarian, isiAbsensiTerlewat,
      recordTime: recordTime_, undoTime: undoTime_, editTimeRecord: editTimeRecord_,
      recordAbsensi: recordAbsensi_, recordAbsensiBulk: recordAbsensiBulk_, recordTimeBulk: recordTimeBulk_,
      loginAnggota, addAnggota, editAnggota, deleteAnggota, saveAppSettings, changeAdminPin, initNewSpreadsheetSheets,
      // Web App 2 (Schedule Outbound)
      getScheduleDashboardData, normalisasiFilterShift, getJadwalByShift, getJadwalHariIni,
      getOutboundData, getGateStagingData, simpanDataKeSheet,
      // Web App 3 (Pending Line Haul)
      getMonitoringDashboardData, saveActionPlan, saveRawDataToSheet
    };

    if (payload.mode === "daftar_fungsi") {
      return jsonOut_({ status: "success", daftar_fungsi: Object.keys(apiFunctionMap) });
    }

    if (payload.mode === "jalankan_fungsi" && payload.nama_fungsi) {
      const targetFn = apiFunctionMap[payload.nama_fungsi];
      if (typeof targetFn !== "function") throw new Error("Fungsi '" + payload.nama_fungsi + "' tidak diizinkan atau tidak ditemukan.");
      const parsed = payload.parameter_json ? JSON.parse(payload.parameter_json) : null;
      const res = parsed !== null ? (Array.isArray(parsed) ? targetFn.apply(null, parsed) : targetFn(parsed)) : targetFn();
      return jsonOut_({ status: "success", fungsi: payload.nama_fungsi, data: res !== undefined ? res : "Fungsi berhasil dijalankan." });
    }

    const hasilData = {};
    SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(sheet => {
      const namaSheet = sheet.getName();
      if (namaSheet === 'Data Foto Anggota') return;
      const data = sheet.getDataRange().getDisplayValues();
      if (data.length > 0) {
        let baris = data.slice(1);
        if (payload.kata_kunci) {
          const kw = payload.kata_kunci.toLowerCase();
          baris = baris.filter(row => row.join(" ").toLowerCase().includes(kw));
        } else {
          baris = baris.slice(-100);
        }
        hasilData[namaSheet] = { kolom: data[0], total_ditemukan: baris.length, data: baris };
      }
    });
    return jsonOut_({ status: "success", data: hasilData });
  } catch (err) {
    return jsonOut_({ status: "error", message: err.toString() });
  }
}

/* ================= PENGATURAN ADMIN LANJUTAN & AUDIT LOG ================= */
function appendAuditLog_(actorOpsId, actorName, category, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sh = ss.getSheetByName('Audit Log');
    if (!sh) {
      sh = ss.insertSheet('Audit Log');
      sh.getRange(1, 1, 1, 5).setValues([['Waktu WIB', 'OPS ID Pelaku', 'Nama Pelaku', 'Kategori', 'Detail Aktivitas']])
        .setFontWeight('bold').setBackground('#E2E4E9');
    }
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss');
    sh.appendRow([nowStr, String(actorOpsId || 'SYSTEM'), String(actorName || '-'), String(category || 'Sistem'), String(detail || '')]);
    if (sh.getLastRow() > 301) {
      sh.deleteRows(2, sh.getLastRow() - 301);
    }
  } catch (e) {}
}

function getAuditLogs(limit) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('Audit Log');
    if (!sh || sh.getLastRow() < 2) return { success: true, logs: [] };
    const maxRows = Math.min(Number(limit) || 80, sh.getLastRow() - 1);
    const startRow = Math.max(2, sh.getLastRow() - maxRows + 1);
    const rows = sh.getRange(startRow, 1, sh.getLastRow() - startRow + 1, 5).getValues();
    const logs = rows.reverse().map(r => ({
      time: String(r[0] || ''),
      opsId: String(r[1] || ''),
      name: String(r[2] || ''),
      category: String(r[3] || ''),
      detail: String(r[4] || '')
    }));
    return { success: true, logs: logs };
  } catch (e) {
    return { success: false, message: e.message, logs: [] };
  }
}

function isActorPic_(opsId) {
  const clean = String(opsId || '').trim().toLowerCase();
  if (!clean) return false;
  const sheet = getMasterSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  const rows = sheet.getRange(2, 2, lastRow - 1, 3).getValues();
  for (let i = 0; i < rows.length; i++) {
    const id = String(rows[i][0] || '').trim().toLowerCase();
    if (id === clean) {
      const role = String(rows[i][2] || '').toUpperCase().trim();
      return role === 'PIC' || role.includes('PIC') || role.includes('LEAD');
    }
  }
  return false;
}

function saveAdminOpsConfig(payload) {
  try {
    if (!payload) return { success: false, message: 'Payload kosong.' };
    if (!isActorPic_(payload.actorOpsId) && !verifyPin_(payload.pin)) {
      return { success: false, message: 'Akses ditolak: Hanya PIC yang berhak mengubah parameter operasional.' };
    }
    const props = PropertiesService.getScriptProperties();
    const maxBreak = Math.max(15, Math.min(180, parseInt(payload.maxBreakMins, 10) || 75));
    const warnBreak = Math.max(10, Math.min(maxBreak, parseInt(payload.warnBreakMins, 10) || 60));
    const critAdo = Math.max(500, parseInt(payload.critAdoLimit, 10) || 6500);
    const etdWarn = Math.max(5, Math.min(120, parseInt(payload.etdWarnMins, 10) || 30));
    const syncMins = Math.max(1, Math.min(60, parseInt(payload.syncIntervalMins, 10) || 5));

    props.setProperty('MAX_BREAK_MINS', String(maxBreak));
    props.setProperty('WARN_BREAK_MINS', String(warnBreak));
    props.setProperty('CRIT_ADO_LIMIT', String(critAdo));
    props.setProperty('ETD_WARN_MINS', String(etdWarn));
    props.setProperty('SYNC_INTERVAL_MINS', String(syncMins));

    appendAuditLog_(
      payload.actorOpsId || 'ADMIN',
      payload.actorName || 'Admin',
      'Admin',
      'Update Parameter: MaxBreak=' + maxBreak + 'm, Warn=' + warnBreak + 'm, ADO>' + critAdo + ', ETD=' + etdWarn + 'm, Sync=' + syncMins + 'm'
    );
    return { success: true, message: 'Parameter operasional berhasil disimpan.', settings: getAppSettings_() };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan parameter: ' + e.message };
  }
}

function saveAdminBroadcast(payload) {
  try {
    if (!payload) return { success: false, message: 'Payload kosong.' };
    const props = PropertiesService.getScriptProperties();
    const active = Boolean(payload.active);
    const text = String(payload.text || '').trim().slice(0, 300);
    const target = ['all', 'operator', 'pic'].includes(payload.target) ? payload.target : 'all';
    const type = ['info', 'warn', 'urgent'].includes(payload.type) ? payload.type : 'warn';

    props.setProperty('BROADCAST_ACTIVE', active ? 'true' : 'false');
    props.setProperty('BROADCAST_TEXT', text);
    props.setProperty('BROADCAST_TARGET', target);
    props.setProperty('BROADCAST_TYPE', type);

    appendAuditLog_(
      payload.actorOpsId || 'ADMIN',
      payload.actorName || 'Admin',
      'Broadcast',
      (active ? 'Aktifkan' : 'Nonaktifkan') + ' pengumuman (' + target + '): ' + (text || '-')
    );
    return { success: true, message: active ? 'Pengumuman shift disiarkan.' : 'Pengumuman shift dinonaktifkan.', settings: getAppSettings_() };
  } catch (e) {
    return { success: false, message: 'Gagal menyimpan pengumuman: ' + e.message };
  }
}

function saveAdminPermissions(payload) {
  try {
    if (!payload) return { success: false, message: 'Payload kosong.' };
    if (!isActorPic_(payload.actorOpsId) && !verifyPin_(payload.pin)) {
      return { success: false, message: 'Akses ditolak: Hanya PIC yang berhak mengubah hak akses.' };
    }
    const props = PropertiesService.getScriptProperties();
    const opGate = Boolean(payload.opGate);
    const opLeaderboard = Boolean(payload.opLeaderboard);
    const kioskLock = Boolean(payload.kioskLock);

    props.setProperty('PERM_OP_GATE', opGate ? 'true' : 'false');
    props.setProperty('PERM_OP_LEADERBOARD', opLeaderboard ? 'true' : 'false');
    props.setProperty('KIOSK_LOCK_MODE', kioskLock ? 'true' : 'false');

    appendAuditLog_(
      payload.actorOpsId || 'ADMIN',
      payload.actorName || 'Admin',
      'Hak Akses',
      'GateOp=' + opGate + ', PeringkatOp=' + opLeaderboard + ', KioskLock=' + kioskLock
    );
    return { success: true, message: 'Pengaturan hak akses & mode kiosk diperbarui.', settings: getAppSettings_() };
  } catch (e) {
    return { success: false, message: 'Gagal memperbarui hak akses: ' + e.message };
  }
}

function verifySpreadsheetStructure() {
  try {
    initNewSpreadsheetSheets();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const names = ss.getSheets().map(s => s.getName());
    appendAuditLog_('ADMIN', 'Admin', 'Sistem', 'Verifikasi struktur sheet (' + names.length + ' sheet aktif)');
    return { success: true, message: 'Struktur Spreadsheet terverifikasi lengkap (' + names.length + ' sheet).', sheets: names };
  } catch (e) {
    return { success: false, message: 'Gagal verifikasi sheet: ' + e.message };
  }
}

function buildFullBackupPayload_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getMasterSheet_();
  const members = sheet && sheet.getLastRow() > 1 ? sheet.getDataRange().getValues() : [];
  const shFoto = ss.getSheetByName('Data Foto Anggota');
  const fotos = shFoto && shFoto.getLastRow() > 1 ? shFoto.getDataRange().getValues() : [];
  const shAbsen = ss.getSheetByName('Data Absensi');
  let absensi = [];
  if (shAbsen && shAbsen.getLastRow() > 1) {
    const startR = Math.max(1, shAbsen.getLastRow() - 600);
    absensi = shAbsen.getRange(startR, 1, shAbsen.getLastRow() - startR + 1, shAbsen.getLastColumn()).getValues();
    if (startR > 1) {
      absensi.unshift(shAbsen.getRange(1, 1, 1, shAbsen.getLastColumn()).getValues()[0]);
    }
  }
  return {
    exportedAt: Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm:ss'),
    appVersion: APP_VERSION,
    settings: getAppSettings_(),
    memberCount: Math.max(0, members.length - 1),
    members: members,
    fotos: fotos,
    absensi: absensi
  };
}

function exportAdminBackupJson() {
  try {
    const backup = buildFullBackupPayload_();
    appendAuditLog_('ADMIN', 'Admin', 'Sistem', 'Export backup JSON (' + backup.memberCount + ' anggota)');
    return { success: true, json: JSON.stringify(backup, null, 2) };
  } catch (e) {
    return { success: false, message: 'Gagal export backup: ' + e.message };
  }
}

function importAdminBackupJson(jsonStr, actorOpsId, actorName) {
  try {
    const parsed = JSON.parse(String(jsonStr || '{}'));
    if (!parsed || !Array.isArray(parsed.members) || parsed.members.length < 2) {
      return { success: false, message: 'Format file backup JSON tidak valid atau data anggota kosong.' };
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getMasterSheet_();
    sheet.clearContents();
    sheet.getRange(1, 1, parsed.members.length, parsed.members[0].length).setValues(parsed.members);

    if (Array.isArray(parsed.fotos) && parsed.fotos.length > 1) {
      const shFoto = getSheetByNameOrCreate_('Data Foto Anggota', ['OPS ID', 'Foto Base64']);
      shFoto.clearContents();
      shFoto.getRange(1, 1, parsed.fotos.length, parsed.fotos[0].length).setValues(parsed.fotos);
    }

    if (parsed.settings && parsed.settings.opsConfig) {
      const oc = parsed.settings.opsConfig;
      const props = PropertiesService.getScriptProperties();
      if (oc.maxBreakMins) props.setProperty('MAX_BREAK_MINS', String(oc.maxBreakMins));
      if (oc.warnBreakMins) props.setProperty('WARN_BREAK_MINS', String(oc.warnBreakMins));
      if (oc.critAdoLimit) props.setProperty('CRIT_ADO_LIMIT', String(oc.critAdoLimit));
      if (oc.etdWarnMins) props.setProperty('ETD_WARN_MINS', String(oc.etdWarnMins));
      if (oc.syncIntervalMins) props.setProperty('SYNC_INTERVAL_MINS', String(oc.syncIntervalMins));
    }

    appendAuditLog_(actorOpsId || 'ADMIN', actorName || 'Admin', 'Sistem', 'Import & pulihkan backup JSON (' + (parsed.members.length - 1) + ' anggota)');
    return { success: true, message: 'Berhasil memulihkan ' + (parsed.members.length - 1) + ' data anggota & konfigurasi.' };
  } catch (e) {
    return { success: false, message: 'Gagal import backup: ' + e.message };
  }
}

function autoBackupEndShiftToDrive_(tag) {
  const folderName = 'Backup_Outbound_Team_B';
  const folders = DriveApp.getFoldersByName(folderName);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);
  const backup = buildFullBackupPayload_();
  const fileName = 'AutoBackup_' + String(tag || Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd_HHmm')) + '.json';
  folder.createFile(fileName, JSON.stringify(backup), MimeType.PLAIN_TEXT);

  // Simpan maksimal 15 file backup terbaru agar Drive tetap rapi
  const files = [];
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    files.push({ file: f, ts: f.getDateCreated().getTime() });
  }
  files.sort((a, b) => b.ts - a.ts);
  files.slice(15).forEach(item => { try { item.file.setTrashed(true); } catch (e) {} });
  appendAuditLog_('SYSTEM', 'Auto-Backup', 'Sistem', 'Cadangan otomatis End Shift: ' + fileName);
}

function saveGeminiApiKey(payload) {
  try {
    const props = PropertiesService.getScriptProperties();
    const key = String((payload && payload.apiKey) || '').trim();
    if (key) props.setProperty('GEMINI_API_KEY', key);
    else props.deleteProperty('GEMINI_API_KEY');
    appendAuditLog_((payload && payload.actorOpsId) || 'ADMIN', (payload && payload.actorName) || 'Admin', 'AI Outbound', key ? 'GEMINI_API_KEY diperbarui' : 'GEMINI_API_KEY dihapus');
    return { success: true, message: key ? 'API Key Gemini tersimpan aman di ScriptProperties.' : 'API Key Gemini dihapus (mode lokal aktif).' };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

const RTT_SPREADSHEET_ID = '1qs65OlR34q3sOiq66iqaL75MQpC7PBp74duYTQmY-Xc';
const BUJAS_SPREADSHEET_ID = '1UzHUcMi5l5wPoO4_RvJFdUVlrS5cU5ffj3D6eNF_iiE';

function getRTTData() {
  try {
    const ss = SpreadsheetApp.openById(RTT_SPREADSHEET_ID);
    const sheets = ss.getSheets();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Jakarta';
    const records = [];
    const loadedSheets = [];

    for (let s = 0; s < sheets.length; s++) {
      const sheet = sheets[s];
      const sheetName = sheet.getName();
      if (/^(v\.5|hub etd)$/i.test(sheetName.trim())) continue;

      const values = sheet.getDataRange().getValues();
      if (values.length <= 1) continue;

      const headers = values[0].map(h => String(h || '').trim());
      const idxDate = headers.findIndex(h => /date|tanggal/i.test(h));
      const idxOrigin = headers.findIndex(h => /origin/i.test(h));
      const idxDest = headers.findIndex(h => /destination|destinasi/i.test(h));
      const idxSlot = headers.findIndex(h => /slot/i.test(h));
      const idxLT = headers.findIndex(h => /lt number/i.test(h));
      const idxTO = headers.findIndex(h => /quantity to|qty to/i.test(h));
      const idxParcels = headers.findIndex(h => /quantity parcels|qty parcels|parcels/i.test(h));
      const idxETD = headers.findIndex(h => /etd/i.test(h));
      const idxGH = headers.findIndex(h => /^gh$/i.test(h) || /gh/i.test(h));
      const idxStatus = headers.findIndex(h => /status/i.test(h));
      const idxIssue = headers.findIndex(h => /issue/i.test(h));
      const idxEvidence = headers.findIndex(h => /evidence/i.test(h));

      if (idxDest === -1 || (idxTO === -1 && idxParcels === -1 && idxSlot === -1)) continue;
      loadedSheets.push(sheetName);

      for (let i = 1; i < values.length; i++) {
        const row = values[i];
        if (!row[idxDest] && (idxDate === -1 || !row[idxDate])) continue;

        let formattedDate = '';
        if (idxDate !== -1 && row[idxDate]) {
          const rawDate = row[idxDate];
          const d = rawDate instanceof Date ? rawDate : new Date(rawDate);
          formattedDate = !isNaN(d.getTime()) ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(rawDate).trim();
        }

        let etdStr = '-';
        if (idxETD !== -1 && row[idxETD]) {
          const rawEtd = row[idxETD];
          etdStr = rawEtd instanceof Date ? Utilities.formatDate(rawEtd, tz, 'HH:mm') : String(rawEtd).trim();
        }

        records.push({
          id: records.length + 1,
          sheetName: sheetName,
          date: formattedDate,
          origin: idxOrigin !== -1 && row[idxOrigin] ? String(row[idxOrigin]).trim() : '-',
          destination: row[idxDest] ? String(row[idxDest]).trim() : '-',
          slot: idxSlot !== -1 && row[idxSlot] ? String(row[idxSlot]).trim().toUpperCase() : '-',
          ltNumber: idxLT !== -1 && row[idxLT] ? String(row[idxLT]).trim() : '-',
          quantityTO: idxTO !== -1 ? (Number(row[idxTO]) || 0) : 0,
          quantityParcels: idxParcels !== -1 ? (Number(row[idxParcels]) || 0) : 0,
          etd: etdStr,
          gh: idxGH !== -1 && row[idxGH] ? String(row[idxGH]).trim() : '-',
          status: idxStatus !== -1 && row[idxStatus] ? String(row[idxStatus]).trim() : '-',
          issue: idxIssue !== -1 && row[idxIssue] ? String(row[idxIssue]).trim() : '',
          evidence: idxEvidence !== -1 && row[idxEvidence] ? String(row[idxEvidence]).trim() : ''
        });
      }
    }

    return { success: true, sheets: loadedSheets, data: records };
  } catch (err) {
    return { success: false, error: err.toString(), sheets: [], data: [] };
  }
}

function getBujasSpreadsheetData(sheetName, actorOpsId) {
  try {
    if (!isActorPic_(actorOpsId)) {
      return { success: false, error: 'Akses ditolak: Spreadsheet Bujas khusus role PIC.', sheets: [], activeSheet: '', headers: [], rows: [] };
    }
    const ss = SpreadsheetApp.openById(BUJAS_SPREADSHEET_ID);
    const allSheets = ss.getSheets().map(s => s.getName());
    if (!allSheets.length) return { success: true, sheets: [], activeSheet: '', headers: [], rows: [] };
    const targetName = (sheetName && allSheets.indexOf(sheetName) !== -1) ? sheetName : allSheets[0];
    const sheet = ss.getSheetByName(targetName);
    const values = sheet.getDataRange().getDisplayValues();
    if (!values.length) return { success: true, sheets: allSheets, activeSheet: targetName, headers: [], rows: [] };
    const headers = values[0].map((h, i) => String(h || ('Kolom ' + (i + 1))).trim());
    const rows = values.slice(1).filter(r => r.some(c => String(c || '').trim() !== ''));
    return { success: true, sheets: allSheets, activeSheet: targetName, headers: headers, rows: rows.slice(0, 500) };
  } catch (err) {
    return { success: false, error: err.toString(), sheets: [], activeSheet: '', headers: [], rows: [] };
  }
}

function askAiOutbound(pesanUser, riwayat, isPic, actorOpsId, actorName) {
  try {
    const props = PropertiesService.getScriptProperties();
    const apiKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
    if (!apiKey) {
      if (String(pesanUser || '').toLowerCase().includes('koneksi')) {
        return { success: false, fallbackLocal: false, apiError: 'GEMINI_API_KEY belum tersimpan di ScriptProperties Apps Script (buka Pengaturan Admin -> Atur API Key AI, lalu Deploy New Version).' };
      }
      return { success: false, fallbackLocal: true };
    }

    const abs = getAbsensiDashboardData();
    const sch = getScheduleDashboardData();
    const mon = getMonitoringDashboardData();
    const gates = getGateStagingData();

    let rekapList = [];
    try {
      const ym = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM');
      const rk = getRekapAbsensi(ym);
      if (rk && Array.isArray(rk.data)) {
        rekapList = rk.data.map(r => ({
          id: r.id, nama: r.nama, role: r.kategori,
          hadir: r.hadir || 0, sakit: r.sakit || 0, izin: r.izin || 0, cuti: r.cuti || 0, off: r.off || 0, alpa: r.alpa || 0
        }));
      }
    } catch (e) {}

    let rttSummary = {};
    try {
      const rtt = getRTTData();
      if (rtt && rtt.success && Array.isArray(rtt.data)) {
        const byHub = {};
        let totP = 0, totTo = 0, totIss = 0;
        rtt.data.forEach(item => {
          totP += item.quantityParcels || 0;
          totTo += item.quantityTO || 0;
          const hasIss = item.issue && item.issue !== '-' && item.issue !== 'undefined';
          if (hasIss) totIss++;
          const d = item.destination || '-';
          if (!byHub[d]) byHub[d] = { trips: 0, parcels: 0, to: 0, issues: 0 };
          byHub[d].trips++;
          byHub[d].parcels += item.quantityParcels || 0;
          byHub[d].to += item.quantityTO || 0;
          if (hasIss) byHub[d].issues++;
        });
        rttSummary = { sheets: rtt.sheets, totalTrips: rtt.data.length, totalParcels: totP, totalTO: totTo, totalIssues: totIss, perHub: byHub };
      }
    } catch (e) {}

    let bujasSummary = null;
    if (isPic) {
      try {
        const bj = getBujasSpreadsheetData('', actorOpsId);
        if (bj && bj.success) {
          bujasSummary = { sheets: bj.sheets, activeSheet: bj.activeSheet, headers: bj.headers, sampleRows: (bj.rows || []).slice(0, 60) };
        }
      } catch (e) {}
    }

    const members = (abs && abs.data) ? abs.data.map(m => ({
      id: m.id, nama: m.nama, role: m.kategori, status: m.status,
      jamKeluar: m.jamKeluar, jamMasuk: m.jamMasuk, durasi: m.durasi
    })) : [];

    const monRoutes = (mon && mon.aggregatedData) ? mon.aggregatedData.map(r => ({
      route: r.route, packed: r.packed, toPack: r.toPack, inFacility: r.inFacility,
      totalAdo: (r.packed || 0) + (r.inFacility || 0), slot: r.slot, etd: r.etdOrigin, actionPlan: r.actionPlan
    })) : [];

    const rawSchArr = (sch && sch.outbound && Array.isArray(sch.outbound.data))
      ? sch.outbound.data
      : (Array.isArray(sch && sch.outbound) ? sch.outbound : []);
    const schList = rawSchArr.map(s => ({
      route: s.route, slot: s.slot, etd: s.etdOrigin, cot: s.cot, status: s.status
    }));

    const gateList = (gates || []).filter(g => (g.routes && g.routes.length) || (g.owners && g.owners.length));
    const waktuWib = Utilities.formatDate(new Date(), 'Asia/Jakarta', "EEEE, dd MMMM yyyy HH:mm 'WIB'");

    const sysText = [
      "Anda adalah AI Outbound cerdas untuk Dasboard Outbound Team B (Medan DC).",
      "Waktu sekarang: " + waktuWib + ". Shift aktif: " + ((abs && abs.shiftInfo && abs.shiftInfo.name) || '-') + ".",
      "Pengguna saat ini: " + (actorName || '-') + " (" + (actorOpsId || '-') + "), Role PIC: " + (isPic ? 'YA' : 'TIDAK') + ".",
      "KEMAMPUAN & ATURAN:",
      "1. Anda mampu menjawab SEMUA jenis pertanyaan: operasional gudang (absensi harian & rekap bulanan, istirahat, jadwal shift/OT/libur, schedule ETD, pending line haul, gate 1-20, rekap outgoing RTT" + (isPic ? ", dan Spreadsheet Bujas" : "") + "), maupun pertanyaan umum, analisis perbandingan, perhitungan, rekomendasi armada/loader, hingga penyusunan ringkasan laporan.",
      "2. Untuk data gudang, gunakan HANYA angka & nama persis dari JSON DATA AKTUAL berikut (jangan mengarang angka/nama).",
      "3. Selalu awali dengan 1-2 kalimat ringkasan yang jelas, lalu sertakan tabel Markdown valid (| Kolom | ... | dengan garis | --- |) setiap kali menyajikan daftar, perbandingan, rekap, atau ringkasan.",
      "DATA AKTUAL:",
      JSON.stringify({
        ringkasanTim: { total: members.length, hadir: members.filter(m => m.status === 'Hadir').length },
        anggotaHariIni: members,
        rekapBulanIni: rekapList,
        overtimeTahunIni: (abs && abs.overtime) ? abs.overtime.slice(0, 60) : [],
        pendingTotals: mon ? mon.totals : {},
        rutePending: monRoutes,
        scheduleOutbound: schList,
        gates: gateList,
        rekapOutgoingMedanDC: rttSummary,
        spreadsheetBujas: bujasSummary
      })
    ].join("\n");

    const contents = [];
    if (Array.isArray(riwayat)) {
      riwayat.slice(-8).forEach(h => {
        if (h && h.teks) contents.push({ role: h.pengirim === 'user' ? 'user' : 'model', parts: [{ text: String(h.teks).slice(0, 1500) }] });
      });
    }
    contents.push({ role: 'user', parts: [{ text: String(pesanUser || '') }] });

    const models = ['gemini-2.5-flash', 'gemini-2.0-flash', 'gemini-flash-lite-latest'];
    const endpoints = [
      { host: 'https://generativelanguage.googleapis.com/v1beta/models/', useHeader: true },
      { host: 'https://aiplatform.googleapis.com/v1/publishers/google/models/', useHeader: false }
    ];
    let lastErr = '';
    for (let i = 0; i < models.length; i++) {
      const url = endpoints[0].host + models[i] + ':generateContent';
      const res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        headers: { 'x-goog-api-key': apiKey },
        muteHttpExceptions: true,
        payload: JSON.stringify({ contents: contents, systemInstruction: { parts: [{ text: sysText }] }, generationConfig: { temperature: 0.1 } })
      });
      let json = JSON.parse(res.getContentText());
      if (json && json.error && apiKey.indexOf('AQ.') === 0 && String(json.error.message || '').indexOf('API key not valid') !== -1) {
        const vUrl = endpoints[1].host + models[i] + ':generateContent?key=' + encodeURIComponent(apiKey);
        const vRes = UrlFetchApp.fetch(vUrl, {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true,
          payload: JSON.stringify({ contents: contents, systemInstruction: { parts: [{ text: sysText }] }, generationConfig: { temperature: 0.1 } })
        });
        json = JSON.parse(vRes.getContentText());
      }
      if (json && json.error) {
        lastErr = json.error.message || ('HTTP ' + res.getResponseCode());
        continue;
      }
      const replyText = json && json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts
        ? json.candidates[0].content.parts.map(p => p.text || '').join('\n').trim() : '';
      if (replyText) return { success: true, reply: replyText, model: models[i] };
    }
    return { success: false, fallbackLocal: false, apiError: lastErr || 'Model Gemini tidak merespons.' };
  } catch (err) {
    const em = String(err && err.message ? err.message : err);
    if (em.indexOf('script.external_request') !== -1 || em.indexOf('UrlFetchApp') !== -1) {
      return { success: false, fallbackLocal: false, apiError: 'Izin internet Apps Script belum diaktifkan. Buka editor Apps Script -> pilih fungsi otorisasiAksesAI -> klik Run -> Izinkan -> lalu Deploy New Version.' };
    }
    return { success: false, fallbackLocal: false, apiError: 'Server AI Error: ' + em };
  }
}

function otorisasiAksesAI() {
  const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/', { muteHttpExceptions: true });
  Logger.log('Otorisasi UrlFetchApp berhasil. HTTP Status: ' + res.getResponseCode());
  return 'Izin UrlFetchApp aktif (HTTP ' + res.getResponseCode() + ')';
}