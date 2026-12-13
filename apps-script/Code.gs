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
