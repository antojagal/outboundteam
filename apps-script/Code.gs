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

function backupFirebaseToGoogleDrive() {
  const folderName = 'Outbound Team B - Auto Backup';
  const maxFiles = 90; // 3 shift/hari x 30 hari
  const tz = 'Asia/Jakarta';

  const res = UrlFetchApp.fetch(buildUrl_('outbound_team_b_state'), {
    method: 'get',
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  if (code !== 200) {
    Logger.log('Gagal mengambil backup state Firebase (' + code + '): ' + String(res.getContentText() || '').slice(0, 200));
    return;
  }

  const rawState = res.getContentText() || '';
  if (!rawState || rawState === 'null') {
    Logger.log('Backup dibatalkan: data outbound_team_b_state kosong.');
    return;
  }

  let stateObj;
  try {
    stateObj = JSON.parse(rawState);
  } catch (err) {
    Logger.log('Backup dibatalkan: JSON state tidak valid: ' + err);
    return;
  }
  if (!stateObj || typeof stateObj !== 'object') {
    Logger.log('Backup dibatalkan: format state bukan objek.');
    return;
  }

  // Ambil seluruh media terpisah (foto profil & evidence absensi)
  let mediaObj = null;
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
    Logger.log('Peringatan: error mengambil media: ' + mErr);
  }

  const fullBackup = hydrateStateWithMedia_(stateObj, mediaObj);
  const finalJson = JSON.stringify(fullBackup);

  const folders = DriveApp.getFoldersByName(folderName);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(folderName);

  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd_HHmm');
  const fileName = 'Backup_Outbound_Team_B_' + stamp + '.json';
  const blob = Utilities.newBlob(finalJson, 'application/json', fileName);
  folder.createFile(blob);
  Logger.log('Auto-backup penuh tersimpan: ' + fileName + ' (' + finalJson.length + ' byte, media=' + fullBackup.mediaBackupIncluded + ')');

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
