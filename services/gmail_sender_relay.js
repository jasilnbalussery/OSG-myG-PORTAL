/**
 * ============================================================================
 * STANDALONE GMAIL RELAY v2 (WITH IMAGE ATTACHMENT SUPPORT)
 * ============================================================================
 * Create or update this at https://script.google.com/home
 * (Completely separate from your Google Sheets — 0% impact on any sheet or portal)
 *
 * After pasting this updated code in Apps Script:
 *   Deploy -> Manage deployments -> Edit (pencil icon) -> Version: "New version" -> Deploy
 * ============================================================================
 */

const RELAY_SECRET = 'myg-rejection-mailer-2026';
const RELAY_VERSION = 2;

function authorizeEmailOnce() {
  const quota = MailApp.getRemainingDailyQuota();
  Logger.log('Authorized! Remaining daily email quota: ' + quota);
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents || '{}');
    if (payload.secret !== RELAY_SECRET) {
      return ContentService.createTextOutput(
        JSON.stringify({ ok: false, error: 'Invalid relay secret.' })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    // Lightweight capability probe (sends no email)
    if (payload.action === 'ping') {
      return ContentService.createTextOutput(
        JSON.stringify({ ok: true, supportsAttachments: true, relayVersion: RELAY_VERSION })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    const mailOpts = {
      to: payload.to,
      subject: payload.subject,
      body: payload.plainBody || '',
      htmlBody: payload.htmlBody,
    };
    if (payload.cc) {
      mailOpts.cc = payload.cc;
    }
    if (payload.senderName) {
      mailOpts.name = payload.senderName;
    }

    // Decode optional base64 image / file attachments
    const blobs = [];
    if (Array.isArray(payload.attachments) && payload.attachments.length > 0) {
      for (let i = 0; i < payload.attachments.length; i++) {
        const att = payload.attachments[i];
        if (!att || !att.data) continue;
        const decoded = Utilities.base64Decode(att.data);
        const blob = Utilities.newBlob(
          decoded,
          att.mimeType || 'image/jpeg',
          att.filename || ('damage_photo_' + (i + 1) + '.jpg')
        );
        blobs.push(blob);
      }
      if (blobs.length > 0) {
        mailOpts.attachments = blobs;
      }
    }

    MailApp.sendEmail(mailOpts);

    return ContentService.createTextOutput(
      JSON.stringify({ ok: true, relayVersion: RELAY_VERSION, attachmentsSent: blobs.length })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, error: err.message })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}
