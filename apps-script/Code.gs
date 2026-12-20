/**
 * Google Apps Script — Outbound Team B (Medan DC) v5.0
 * Opsi 1: Time-Driven Trigger 1 Menit (UrlFetchApp -> GmailApp.createDraft)
 * Jalankan pada akun perusahaan (misal: imam.mustaqim@spxexpress.com)
 * Tidak perlu Deploy Web App — cukup jalankan installOneMinuteTrigger() satu kali.
 */

function getFirebaseBaseUrl_() {
  const props = PropertiesService.getScriptProperties();
  const url = String(props.getProperty('FIREBASE_DB_URL') || '').replace(/\/+$/, '');
  const secret = String(props.getProperty('FIREBASE_DB_SECRET') || '').trim();
  if (!url) throw new Error('Script Property FIREBASE_DB_URL belum diisi.');
  return { url, secret };
}

function buildUrl_(path) {
  const cfg = getFirebaseBaseUrl_();
  const q = cfg.secret ? '?auth=' + encodeURIComponent(cfg.secret) : '';
  return cfg.url + '/' + path + '.json' + q;
}

function processEmailDraftQueue() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) {
    Logger.log('Skip processEmailDraftQueue: proses sebelumnya masih berjalan.');
    return;
  }
  try {
  const res = UrlFetchApp.fetch(buildUrl_('email_queue'), {
    method: 'get',
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    Logger.log('Gagal membaca antrean Firebase: ' + res.getContentText());
    return;
  }

  const raw = JSON.parse(res.getContentText() || '{}');
  if (!raw || typeof raw !== 'object') return;

  Object.keys(raw).forEach(function (key) {
    const job = raw[key];
    if (!job || job.status !== 'pending') return;

    try {
      const opts = {};
      if (job.cc) opts.cc = job.cc;
      if (job.htmlBody) opts.htmlBody = job.htmlBody;

      const draft = GmailApp.createDraft(
        job.to,
        job.subject,
        job.body || 'Lihat versi HTML terlampir.',
        opts
      );

      UrlFetchApp.fetch(buildUrl_('email_queue/' + key), {
        method: 'patch',
        contentType: 'application/json',
        payload: JSON.stringify({
          status: 'drafted',
          draftId: draft.getId(),
          draftedAt: new Date().toISOString()
        }),
        muteHttpExceptions: true
      });
    } catch (err) {
      UrlFetchApp.fetch(buildUrl_('email_queue/' + key), {
        method: 'patch',
        contentType: 'application/json',
        payload: JSON.stringify({
          status: 'error',
          errorMessage: String(err && err.message ? err.message : err)
        }),
        muteHttpExceptions: true
      });
    }
  });
  } finally {
    lock.releaseLock();
  }
}

function installOneMinuteTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'processEmailDraftQueue') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('processEmailDraftQueue')
    .timeBased()
    .everyMinutes(1)
    .create();
  Logger.log('Trigger 1 menit aktif untuk processEmailDraftQueue.');
}

/**
 * =========================================================================
 * AUTO-BACKUP PENUH KE GOOGLE DRIVE (Tiap Akhir Shift: 09:00, 17:00, 23:55 WIB)
 * =========================================================================
 * Cara aktifkan (cukup 1 kali di Apps Script email perusahaan Anda):
 * 1. Pastikan Script Properties `FIREBASE_DB_URL` (dan `FIREBASE_DB_SECRET`
 *    jika DB memakai auth) sudah diisi di Project Settings -> Script Properties.
 * 2. Jalankan fungsi `installEndShiftDriveBackupTriggers()` satu kali dari editor.
 *    (Trigger draft email 1 menit TIDAK akan terganggu/terhapus.)
 *    (Opsional: jalankan `backupFirebaseToGoogleDrive()` manual untuk uji coba.)
 *
 * Isi file backup:
 * - Seluruh data `outbound_team_b_state` (anggota, absensi, rekap, jadwal,
 *   gate, Pending LH, email, log, pengaturan) + seluruh media `outbound_team_b_media`
 *   (foto profil & evidence base64) yang sudah digabung ulang agar bisa langsung
 *   di-restore 1 klik lewat fitur Import Backup JSON di aplikasi.
 *
 * Folder Drive: "Outbound Team B - Auto Backup"
 * Retensi: otomatis menyimpan 90 backup terbaru (~30 hari x 3 shift/hari).
 */
function encodeFbKeyGs_(k) {
  return String(k || '').replace(/%/g, '%25').replace(/\./g, '%2E').replace(/\$/g, '%24').replace(/#/g, '%23').replace(/\[/g, '%5B').replace(/\]/g, '%5D').replace(/\//g, '%2F');
}

function hydrateStateWithMedia_(stateObj, mediaObj) {
  if (!stateObj || typeof stateObj !== 'object') return stateObj;
  const fotos = (mediaObj && mediaObj.fotos && typeof mediaObj.fotos === 'object') ? mediaObj.fotos : {};
  const evidence = (mediaObj && mediaObj.evidence && typeof mediaObj.evidence === 'object') ? mediaObj.evidence : {};
  const todayIso = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd');

  if (Array.isArray(stateObj.members)) {
    stateObj.members.forEach(function (m) {
      if (!m || typeof m !== 'object') return;
      const opsKey = encodeFbKeyGs_(String(m.id || '').toLowerCase());
      if (!opsKey) return;
      if (!m.foto && fotos[opsKey]) {
        m.foto = fotos[opsKey];
      }
      const evKeyToday = encodeFbKeyGs_(opsKey + '_' + todayIso);
      if (!m.evData && evidence[evKeyToday]) {
        m.evData = evidence[evKeyToday];
      }
    });
  }

  if (stateObj.absensiRecords && typeof stateObj.absensiRecords === 'object') {
    Object.keys(stateObj.absensiRecords).forEach(function (rawOps) {
      const recs = stateObj.absensiRecords[rawOps];
      if (!recs || typeof recs !== 'object') return;
      const opsKey = encodeFbKeyGs_(String(rawOps || '').toLowerCase());
      Object.keys(recs).forEach(function (iso) {
        const r = recs[iso];
        if (!r || typeof r !== 'object') return;
        const evKey = encodeFbKeyGs_(opsKey + '_' + iso);
        if (!r.evData && evidence[evKey]) {
          r.evData = evidence[evKey];
        }
      });
    });
  }

  stateObj.mediaBackupIncluded = !!(mediaObj && typeof mediaObj === 'object');
  stateObj.backupSource = 'Google Drive End-Shift Full Backup';
  return stateObj;
}

function getSupabaseBackupConfig_() {
  const props = PropertiesService.getScriptProperties();
  const url = String(props.getProperty('SUPABASE_URL') || 'https://lfyhbedesozmbxdkpwwt.supabase.co')
    .trim()
    .replace(/\/rest\/v1\/?.*$/i, '')
    .replace(/\/+$/, '');
  const key = String(props.getProperty('SUPABASE_PUBLISHABLE_KEY') || 'sb_publishable_65meRyWyeAV4eZU1lMFSFg_rdSSiPx-').trim();
  return { url, key };
}

function fetchSupabaseBackupBundle_() {
  const cfg = getSupabaseBackupConfig_();
  if (!cfg.url || !cfg.key) {
    return { ok: false, error: 'Konfigurasi Supabase kosong.' };
  }
  const headers = { apikey: cfg.key };
  try {
    const sRes = UrlFetchApp.fetch(cfg.url + '/rest/v1/otb_state?id=eq.main&select=data,updated_at&limit=1', {
      method: 'get',
      headers,
      muteHttpExceptions: true
    });
    if (sRes.getResponseCode() !== 200) {
      return { ok: false, error: 'Supabase otb_state HTTP ' + sRes.getResponseCode() };
    }
    const sRows = JSON.parse(sRes.getContentText() || '[]');
    if (!Array.isArray(sRows) || !sRows[0] || !sRows[0].data || typeof sRows[0].data !== 'object') {
      return { ok: false, error: 'Data otb_state di Supabase kosong.' };
    }
    const sbState = sRows[0].data;
    if (!sbState.updatedAt && sRows[0].updated_at) sbState.updatedAt = sRows[0].updated_at;

    let mediaObj = null;
    try {
      const mRes = UrlFetchApp.fetch(cfg.url + '/rest/v1/otb_media?select=key,kind,data', {
        method: 'get',
        headers,
        muteHttpExceptions: true
      });
      if (mRes.getResponseCode() === 200) {
        const mRows = JSON.parse(mRes.getContentText() || '[]');
        if (Array.isArray(mRows) && mRows.length) {
          mediaObj = { fotos: {}, evidence: {} };
          mRows.forEach(function (r) {
            if (!r || !r.key || !r.data) return;
            const k = String(r.key);
            if (r.kind === 'foto' || k.indexOf('foto:') === 0) {
              mediaObj.fotos[k.replace(/^foto:/, '')] = r.data;
            } else if (r.kind === 'evidence' || k.indexOf('ev:') === 0) {
              mediaObj.evidence[k.replace(/^ev:/, '')] = r.data;
            }
          });
        }
      } else {
        Logger.log('Peringatan: gagal mengambil otb_media Supabase (' + mRes.getResponseCode() + ').');
      }
    } catch (mErr) {
      Logger.log('Peringatan: error mengambil otb_media Supabase: ' + mErr);
    }

    return { ok: true, stateObj: sbState, mediaObj: mediaObj };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

function getTodayShiftInfoWib_(nowDate) {
  const tz = 'Asia/Jakarta';
  const d = nowDate || new Date();
  const y = parseInt(Utilities.formatDate(d, tz, 'yyyy'), 10);
  const m = parseInt(Utilities.formatDate(d, tz, 'MM'), 10) - 1;
  const day = parseInt(Utilities.formatDate(d, tz, 'dd'), 10);
  const hour = parseInt(Utilities.formatDate(d, tz, 'H'), 10);
  const diffDays = Math.round((Date.UTC(y, m, day) - Date.UTC(2026, 9, 19)) / 86400000);
  const dayInCycle = ((diffDays % 12) + 12) % 12;
  let shiftCode = 'S1';
  let label = 'Shift 1 (00:01-09:00)';
  if (dayInCycle === 3 || dayInCycle === 7 || dayInCycle === 11) {
    shiftCode = 'OFF';
    label = 'Off Day';
  } else if (dayInCycle >= 4 && dayInCycle <= 6) {
    shiftCode = 'S3';
    label = 'Shift 3 (15:00-23:59)';
  } else if (dayInCycle >= 8 && dayInCycle <= 10) {
    shiftCode = 'S2';
    label = 'Shift 2 (08:00-17:00)';
  }
  const isoDate = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  return { code: shiftCode, label: label, hour: hour, isoDate: isoDate, dayInCycle: dayInCycle };
}

function shouldRunShiftBackup_(info) {
  if (!info || info.code === 'OFF') return false;
  if (info.code === 'S1') return info.hour >= 8 && info.hour <= 10;
  if (info.code === 'S2') return info.hour >= 16 && info.hour <= 18;
  if (info.code === 'S3') return info.hour >= 22 || info.hour === 0;
  return false;
}

function backupFirebaseToGoogleDriveManual() {
  backupFirebaseToGoogleDrive(true);
}

function backupFirebaseToGoogleDrive(forceManual) {
  const isManual = forceManual === true;
  const shiftInfo = getTodayShiftInfoWib_(new Date());
  if (!isManual) {
    if (shiftInfo.code === 'OFF') {
      Logger.log('Skip auto-backup: hari ini Off Day (' + shiftInfo.isoDate + ').');
      return;
    }
    if (!shouldRunShiftBackup_(shiftInfo)) {
      Logger.log('Skip auto-backup: jam ' + shiftInfo.hour + ' WIB bukan akhir ' + shiftInfo.label + '.');
      return;
    }
    const dayKey = shiftInfo.isoDate + '_' + shiftInfo.code;
    const lastKey = PropertiesService.getScriptProperties().getProperty('LAST_SHIFT_BACKUP_KEY');
    if (lastKey === dayKey) {
      Logger.log('Skip auto-backup: backup ' + dayKey + ' sudah tersimpan hari ini.');
      return;
    }
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log('Skip backupFirebaseToGoogleDrive: proses backup sebelumnya masih berjalan.');
    return;
  }
  try {
  const folderName = 'Outbound Team B - Auto Backup';
  const maxFiles = 30; // 1 file/hari sesuai shift aktif (~30 hari)
  const tz = 'Asia/Jakarta';

  let stateObj = null;
  let mediaObj = null;
  let sourceProvider = 'firebase';

  // 1. Jalur utama: Firebase
  try {
    const res = UrlFetchApp.fetch(buildUrl_('outbound_team_b_state'), {
      method: 'get',
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    const rawState = res.getContentText() || '';
    if (code === 200 && rawState && rawState !== 'null') {
      const parsed = JSON.parse(rawState);
      if (parsed && typeof parsed === 'object') {
        stateObj = parsed;
      }
    } else {
      Logger.log('Firebase state gagal/kosong (' + code + '), mencoba fallback Supabase...');
    }
  } catch (fbErr) {
    Logger.log('Firebase state error: ' + fbErr + ', mencoba fallback Supabase...');
  }

  if (stateObj) {
    try {
      const mRes = UrlFetchApp.fetch(buildUrl_('outbound_team_b_media'), {
        method: 'get',
        muteHttpExceptions: true
      });
      if (mRes.getResponseCode() === 200) {
        const mText = mRes.getContentText() || '';
        if (mText && mText !== 'null') {
          mediaObj = JSON.parse(mText);
        }
      } else {
        Logger.log('Peringatan: gagal mengambil outbound_team_b_media (' + mRes.getResponseCode() + '), melanjutkan backup state saja.');
      }
    } catch (mErr) {
      Logger.log('Peringatan: error mengambil media Firebase: ' + mErr);
    }
  } else {
    // 2. Fallback otomatis: Supabase (saat Firebase down / kena limit / error)
    const sb = fetchSupabaseBackupBundle_();
    if (!sb.ok) {
      Logger.log('Backup dibatalkan: Firebase & Supabase gagal (' + sb.error + ').');
      return;
    }
    stateObj = sb.stateObj;
    mediaObj = sb.mediaObj;
    sourceProvider = 'supabase';
  }

  const fullBackup = hydrateStateWithMedia_(stateObj, mediaObj);
  fullBackup.backupSource = sourceProvider === 'supabase'
    ? 'Google Drive End-Shift Full Backup (Supabase Fallback)'
    : 'Google Drive End-Shift Full Backup (Firebase)';
  const finalJson = JSON.stringify(fullBackup);

  const folders = DriveApp.getFoldersByName(folderName);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd_HHmm');
  const fileName = 'Backup_Outbound_Team_B_' + stamp + '.json';
  const blob = Utilities.newBlob(finalJson, 'application/json', fileName);
  folder.createFile(blob);
  if (!isManual) {
    PropertiesService.getScriptProperties().setProperty('LAST_SHIFT_BACKUP_KEY', shiftInfo.isoDate + '_' + shiftInfo.code);
  }
  Logger.log('Auto-backup penuh tersimpan: ' + fileName + ' (' + finalJson.length + ' byte, shift=' + shiftInfo.code + ', provider=' + sourceProvider + ', media=' + fullBackup.mediaBackupIncluded + ')');

  // Rapikan otomatis: simpan hanya 90 file backup terbaru (~30 hari)
  const filesIter = folder.getFiles();
  const files = [];
  while (filesIter.hasNext()) {
    const f = filesIter.next();
    if (f.getName().indexOf('Backup_Outbound_Team_B_') === 0) {
      files.push({ file: f, created: f.getDateCreated().getTime() });
    }
  }
  if (files.length > maxFiles) {
    files.sort(function (a, b) { return b.created - a.created; });
    for (let i = maxFiles; i < files.length; i++) {
      files[i].file.setTrashed(true);
    }
    Logger.log('Auto-prune: memindahkan ' + (files.length - maxFiles) + ' backup lama ke Trash.');
  }
  } finally {
    lock.releaseLock();
  }
}

function installEndShiftDriveBackupTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'backupFirebaseToGoogleDrive') {
      ScriptApp.deleteTrigger(t);
    }
  });
  // 3 titik akhir shift (Shift 1: 09:00, Shift 2: 17:00, Shift 3: 23:55 WIB)
  [
    { hour: 9, minute: 0 },
    { hour: 17, minute: 0 },
    { hour: 23, minute: 55 }
  ].forEach(function (slot) {
    ScriptApp.newTrigger('backupFirebaseToGoogleDrive')
      .timeBased()
      .inTimezone('Asia/Jakarta')
      .everyDays(1)
      .atHour(slot.hour)
      .nearMinute(slot.minute)
      .create();
  });
  Logger.log('Trigger akhir shift aktif (09:00, 17:00, 23:55 WIB) untuk backupFirebaseToGoogleDrive.');
}

// Alias agar tetap kompatibel jika nama fungsi lama dipanggil
function installDailyDriveBackupTrigger() {
  installEndShiftDriveBackupTriggers();
}
