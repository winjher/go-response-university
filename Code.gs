const STATUS_SHEET = 'StatusLogs';
const INCIDENTS_SHEET = 'Incidents';

const ALERT_EMAIL = 'dispatch@yourcampus.edu.ph'; // Update to your command center email
const TELEGRAM_BOT_TOKEN = ''; // Optional Telegram Bot token
const TELEGRAM_CHAT_ID = '';   // Optional Telegram chat/channel ID

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName(STATUS_SHEET);
    const incSheet = ss.getSheetByName(INCIDENTS_SHEET);
    const now = new Date().toISOString();

    if (!logSheet || !incSheet) {
      throw new Error('Missing required tabs: StatusLogs and/or Incidents.');
    }

    let facilityCode = data.facilityCode || '';
    let severity = data.severity || '';

    // 1. Create a new incident row if requested
    if (data.action === 'create_incident') {
      const incidentId = data.incidentId || (
        'INC-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss')
      );
      data.incidentId = incidentId;
      facilityCode = data.facilityCode || 'UNSPECIFIED';
      severity = data.severity || 'Minor';

      incSheet.appendRow([
        incidentId,
        facilityCode,
        severity,
        data.unit || '',
        data.status || 'Reported',
        now
      ]);

      if (String(severity).toLowerCase() === 'critical') {
        sendCriticalAlert(data, facilityCode, severity);
      }
    } else if (data.incidentId) {
      // 2. Update existing incident row status & timestamp
      const rows = incSheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) === String(data.incidentId)) {
          facilityCode = facilityCode || rows[i][1];
          severity = severity || String(rows[i][2] || '');

          if (data.status) {
            incSheet.getRange(i + 1, 5).setValue(data.status); // Column E: Status
          }
          incSheet.getRange(i + 1, 6).setValue(now);           // Column F: Last Updated

          if (String(severity).toLowerCase() === 'critical' && data.status !== 'Cleared') {
            sendCriticalAlert(data, facilityCode, severity);
          }
          break;
        }
      }
    }

    // 3. Append raw audit entry to StatusLogs
    logSheet.appendRow([
      data.timestamp || now,
      data.incidentId || 'UNKNOWN',
      data.status || '',
      data.lat !== undefined && data.lat !== null ? data.lat : '',
      data.lng !== undefined && data.lng !== null ? data.lng : '',
      data.onlineAtSubmit !== undefined ? data.onlineAtSubmit : true,
      now
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, incidentId: data.incidentId || '', receivedAt: now }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const incSheet = ss.getSheetByName(INCIDENTS_SHEET);
    if (!incSheet) {
      throw new Error('Missing Incidents tab.');
    }

    const rows = incSheet.getDataRange().getValues();
    if (rows.length <= 1) {
      return ContentService
        .createTextOutput(JSON.stringify({ ok: true, incidents: [] }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const headers = rows[0];
    const incidents = rows.slice(1)
      .filter(row => String(row[0] || '').trim() !== '')
      .map(row => {
        const obj = {};
        headers.forEach((header, idx) => {
          obj[header] = row[idx];
        });
        return obj;
      });

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, incidents }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function sendCriticalAlert(data, facilityCode, severity) {
  const subject = `[CRITICAL] GO Response - ${data.incidentId} (${facilityCode || 'Campus'})`;
  const hasCoords = data.lat !== undefined && data.lat !== null && data.lat !== '' &&
                    data.lng !== undefined && data.lng !== null && data.lng !== '';
  const mapLink = hasCoords
    ? `https://maps.google.com/?q=${data.lat},${data.lng}`
    : 'No GPS coordinates attached';

  const body =
    `Incident ID: ${data.incidentId}\n` +
    `Severity: ${severity}\n` +
    `Facility: ${facilityCode || 'Unspecified'}\n` +
    `Status: ${data.status || 'Reported'}\n` +
    `Timestamp: ${data.timestamp || new Date().toISOString()}\n` +
    `Location: ${mapLink}\n`;

  if (ALERT_EMAIL) {
    MailApp.sendEmail(ALERT_EMAIL, subject, body);
  }

  if (TELEGRAM_BOT_TOKEN && TELEGRAM_CHAT_ID) {
    const tgUrl = `https://api.telegram.org/bot${TELEGRAM_BOT_TOKEN}/sendMessage`;
    UrlFetchApp.fetch(tgUrl, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        chat_id: TELEGRAM_CHAT_ID,
        text: `🚨 *${subject}*\n${body}`,
        parse_mode: 'Markdown'
      }),
      muteHttpExceptions: true
    });
  }
}
