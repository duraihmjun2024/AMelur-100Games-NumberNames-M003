// ======================================================
// PART-1: Google Apps Script Backend (Code.gs) — 30-Min Continuous Session
// Target Sheet: 1f6qlGbqOWVrcieRk4bhW7FwRR6uHipWjrAaZ_THFfWo
// ======================================================

const SPREADSHEET_ID  = '1f6qlGbqOWVrcieRk4bhW7FwRR6uHipWjrAaZ_THFfWo';
const SHEET_OTP       = 'OTP_Logs';
const SHEET_SCORES    = 'Game_Scores';
const OTP_TTL_MS      = 10 * 60 * 1000; // 10 min to enter OTP (adjust if needed)
const SESSION_TTL_MS  = 30 * 60 * 1000; // 30 min continuous gameplay window
const MAX_PLAY_SEC    = 30 * 60;        // 1800s cap for sanity checks

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = data.action;

    if (action === 'send_otp')       return jsonResponse_(handleSendOtp_(data));
    if (action === 'verify_otp')     return jsonResponse_(handleVerifyOtp_(data));
    if (action === 'check_session')  return jsonResponse_(handleCheckSession_(data));
    if (action === 'save_score')     return jsonResponse_(handleSaveScore_(data));

    return jsonResponse_({ ok: false, message: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, message: 'Server error: ' + err.message });
  }
}

function doGet() {
  return jsonResponse_({ ok: true, message: 'Number Names Game 30-Min Session API is running.' });
}

function getOrCreateSheet_(name, headers) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
  }
  return sheet;
}

function normalizeEmail_(email) {
  return String(email || '').trim().toLowerCase();
}

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

const OTP_HEADERS = [
  'Timestamp', 'Name', 'Email', 'OTP', 'OtpExpiresAt',
  'Status', 'MailStatus', 'SessionToken', 'SessionExpiresAt'
];

function handleSendOtp_(data) {
  const name  = String(data.name || '').trim();
  const email = normalizeEmail_(data.email);

  if (!name || !isValidEmail_(email)) {
    return { ok: false, message: 'Enter a valid Name and Gmail address.' };
  }

  const otp = String(Math.floor(100000 + Math.random() * 900000));
  const now = new Date();
  const otpExpiresAt = new Date(now.getTime() + OTP_TTL_MS);

  const sheet = getOrCreateSheet_(SHEET_OTP, OTP_HEADERS);

  // Expire prior PENDING OTPs for this email so only the newest code is active
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (normalizeEmail_(rows[i][2]) === email && String(rows[i][5]) === 'PENDING') {
      sheet.getRange(i + 1, 6).setValue('SUPERSEDED');
    }
  }

  let mailStatus = 'SENT';
  try {
    MailApp.sendEmail({
      to: email,
      subject: 'Number Names Game — OTP (30-Min Play Session)',
      body: [
        `Hello ${name},`,
        '',
        `Your OTP to start the Number Names Game is: ${otp}`,
        'Once verified, you get a MAXIMUM of 30 minutes of continuous gameplay.',
        '',
        'Panchayat Union Primary School, Anjalam Melur'
      ].join('\n')
    });
  } catch (err) {
    mailStatus = 'FAILED: ' + err.message;
    sheet.appendRow([now, name, email, otp, otpExpiresAt, 'FAILED', mailStatus, '', '']);
    return { ok: false, message: 'Could not send email OTP: ' + err.message };
  }

  sheet.appendRow([now, name, email, otp, otpExpiresAt, 'PENDING', mailStatus, '', '']);
  return { ok: true, message: 'OTP sent to your Gmail inbox.' };
}

function handleVerifyOtp_(data) {
  const email    = normalizeEmail_(data.email);
  const inputOtp = String(data.otp || '').trim();

  if (!isValidEmail_(email) || !inputOtp) {
    return { ok: false, message: 'Email and OTP are required.' };
  }

  const sheet = getOrCreateSheet_(SHEET_OTP, OTP_HEADERS);
  const rows  = sheet.getDataRange().getValues();
  const now   = new Date();

  for (let i = rows.length - 1; i >= 1; i--) {
    const rowEmail = normalizeEmail_(rows[i][2]);
    const rowOtp   = String(rows[i][3]).trim();
    const expTime  = new Date(rows[i][4]);
    const status   = String(rows[i][5]);

    if (rowEmail === email && status === 'PENDING') {
      if (isNaN(expTime.getTime()) || now > expTime) {
        sheet.getRange(i + 1, 6).setValue('EXPIRED');
        return { ok: false, message: 'OTP expired. Please request a new OTP.' };
      }
      if (rowOtp !== inputOtp) {
        return { ok: false, message: 'Incorrect OTP. Please try again.' };
      }

      const sessionToken     = Utilities.getUuid();
      const sessionExpiresAt = new Date(now.getTime() + SESSION_TTL_MS);

      sheet.getRange(i + 1, 6).setValue('ACTIVE');
      sheet.getRange(i + 1, 8).setValue(sessionToken);
      sheet.getRange(i + 1, 9).setValue(sessionExpiresAt);

      return {
        ok: true,
        message: 'OTP verified! 30-minute continuous play session started.',
        name: rows[i][1],
        email: rowEmail,
        sessionToken: sessionToken,
        expiresAt: sessionExpiresAt.getTime(),
        remainingMs: SESSION_TTL_MS
      };
    }
  }

  return { ok: false, message: 'No active OTP found for this email.' };
}

function findSessionRow_(sheet, email, token) {
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (
      normalizeEmail_(rows[i][2]) === email &&
      String(rows[i][7]).trim() === token
    ) {
      return { rowIndex: i + 1, row: rows[i] };
    }
  }
  return null;
}

function handleCheckSession_(data) {
  const email = normalizeEmail_(data.email);
  const token = String(data.sessionToken || '').trim();
  if (!email || !token) return { ok: false, expired: true, message: 'Missing session.' };

  const sheet = getOrCreateSheet_(SHEET_OTP, OTP_HEADERS);
  const found = findSessionRow_(sheet, email, token);
  if (!found) return { ok: false, expired: true, message: 'Session not found.' };

  const expTime = new Date(found.row[8]);
  const now = new Date();
  if (isNaN(expTime.getTime()) || now > expTime) {
    sheet.getRange(found.rowIndex, 6).setValue('SESSION_EXPIRED');
    return { ok: false, expired: true, remainingMs: 0, message: '30-minute play session ended.' };
  }

  return {
    ok: true,
    expired: false,
    expiresAt: expTime.getTime(),
    remainingMs: expTime.getTime() - now.getTime()
  };
}

function handleSaveScore_(data) {
  const email = normalizeEmail_(data.email);
  const token = String(data.sessionToken || '').trim();

  const otpSheet = getOrCreateSheet_(SHEET_OTP, OTP_HEADERS);
  const found    = findSessionRow_(otpSheet, email, token);

  let sessionStatus = 'INVALID_SESSION';
  if (found) {
    const expTime = new Date(found.row[8]);
    sessionStatus = (!isNaN(expTime.getTime()) && new Date() <= expTime) ? 'ACTIVE' : 'EXPIRED';
  }

  if (sessionStatus !== 'ACTIVE') {
    return {
      ok: false,
      expired: true,
      message: 'Session expired (30-min limit). Score not accepted; request a new OTP.'
    };
  }

  const scoreSheet = getOrCreateSheet_(SHEET_SCORES, [
    'Timestamp', 'Name', 'Email', 'Number', 'Correct', 'Total',
    'Percent', 'PlayTime', 'PageTime', 'SessionStatus'
  ]);

  const playSec = parseHmsToSec_(data.playTime);
  const cappedPlayTime = playSec > MAX_PLAY_SEC ? formatSecToHms_(MAX_PLAY_SEC) : (data.playTime || '00h:00m:00s');

  scoreSheet.appendRow([
    new Date(),
    data.name || found.row[1] || '',
    email,
    data.number || '',
    Number(data.correct || 0),
    Number(data.total || 0),
    data.percent || '0.00%',
    cappedPlayTime,
    data.pageTime || '00h:00m:00s',
    sessionStatus
  ]);

  return { ok: true, message: 'Score saved within 30-minute window!' };
}

function parseHmsToSec_(hms) {
  const m = String(hms || '').match(/^(\d+)h:(\d+)m:(\d+)s$/);
  if (!m) return 0;
  return Number(m[1]) * 3600 + Number(m[2]) * 60 + Number(m[3]);
}

function formatSecToHms_(sec) {
  const h = String(Math.floor(sec / 3600)).padStart(2, '0');
  const m = String(Math.floor((sec % 3600) / 60)).padStart(2, '0');
  const s = String(sec % 60).padStart(2, '0');
  return `${h}h:${m}m:${s}s`;
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}




function authorizeMail() {
  MailApp.getRemainingDailyQuota();
}
