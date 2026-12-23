// ======================================================
// PART-1: Google Apps Script Backend (Code.gs) — 30-Min / 15 Perfect Trials
// Version: 2026-12-22 21:18 IST
// Target Sheet: 1f6qlGbqOWVrcieRk4bhW7FwRR6uHipWjrAaZ_THFfWo
// ======================================================

const SPREADSHEET_ID   = '1f6qlGbqOWVrcieRk4bhW7FwRR6uHipWjrAaZ_THFfWo';
const SHEET_OTP        = 'OTP_Logs';
const SHEET_SCORES     = 'Game_Scores';
const OTP_TTL_MS       = 10 * 60 * 1000; // 10 min to enter OTP
const SESSION_TTL_MS   = 30 * 60 * 1000; // 30 min continuous gameplay window
const MAX_TRIALS       = 15;             // Max 15 trials (100% score each) per OTP
const MAX_PLAY_SEC     = 30 * 60;        // 1800s cap

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = data.action;

    if (action === 'send_otp')      return jsonResponse_(handleSendOtp_(data));
    if (action === 'verify_otp')    return jsonResponse_(handleVerifyOtp_(data));
    if (action === 'check_session') return jsonResponse_(handleCheckSession_(data));
    if (action === 'save_trial')    return jsonResponse_(handleSaveTrial_(data));

    return jsonResponse_({ ok: false, message: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse_({ ok: false, message: 'Server error: ' + err.message });
  }
}

function doGet() {
  return jsonResponse_({ ok: true, message: 'Number Names Game 30-Min / 15-Trial API is running.' });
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

function getTrialBounds_(trialNum) {
  if (trialNum <= 3)  return { minVal: 10,       maxVal: 999,        minDigits: 2, maxDigits: 3  };
  if (trialNum <= 6)  return { minVal: 1000,     maxVal: 99999,      minDigits: 4, maxDigits: 5  };
  if (trialNum <= 9)  return { minVal: 100000,   maxVal: 9999999,    minDigits: 6, maxDigits: 7  };
  if (trialNum <= 12) return { minVal: 10000000, maxVal: 9999999999, minDigits: 8, maxDigits: 10 };
  return                     { minVal: 100,      maxVal: 9999999999, minDigits: 3, maxDigits: 10 };
}

const OTP_HEADERS = [
  'Timestamp', 'Name', 'Email', 'OTP', 'OtpExpiresAt',
  'Status', 'MailStatus', 'SessionToken', 'SessionExpiresAt', 'TrialsCompleted'
];

const TRIAL_HEADERS = [
  'Timestamp', 'Name', 'Email', 'Trial', 'Number', 'UsedTime', 'SessionStatus'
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

  // Expire prior PENDING OTPs for this email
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
      subject: 'Number Names Game — OTP (30-Min / 15 Trials)',
      body: [
        `Hello ${name},`,
        '',
        `Your OTP to start the Number Names Game is: ${otp}`,
        'Once verified, you can complete 15 trials (100% score each) within 30 minutes.',
        'Digit Ranges: T1-3 (2-3 digits), T4-6 (4-5 digits), T7-9 (6-7 digits), T10-12 (8-10 digits), T13-15 (3-10 digits).',
        '',
        'Panchayat Union Primary School, Anjalam Melur'
      ].join('\n')
    });
  } catch (err) {
    mailStatus = 'FAILED: ' + err.message;
    sheet.appendRow([now, name, email, otp, otpExpiresAt, 'FAILED', mailStatus, '', '', 0]);
    return { ok: false, message: 'Could not send email OTP: ' + err.message };
  }

  sheet.appendRow([now, name, email, otp, otpExpiresAt, 'PENDING', mailStatus, '', '', 0]);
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
      sheet.getRange(i + 1, 10).setValue(0);

      return {
        ok: true,
        message: 'OTP verified! Complete 15 trials within 30 minutes.',
        name: rows[i][1],
        email: rowEmail,
        sessionToken: sessionToken,
        expiresAt: sessionExpiresAt.getTime(),
        remainingMs: SESSION_TTL_MS,
        trialsCompleted: 0,
        maxTrials: MAX_TRIALS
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
  const completed = Number(found.row[9] || 0);
  const now = new Date();

  if (completed >= MAX_TRIALS) {
    return { ok: false, expired: true, completed: true, trialsCompleted: completed, message: 'All 15 trials completed!' };
  }

  if (isNaN(expTime.getTime()) || now > expTime) {
    sheet.getRange(found.rowIndex, 6).setValue('SESSION_EXPIRED');
    return { ok: false, expired: true, remainingMs: 0, message: '30-minute play session ended.' };
  }

  return {
    ok: true,
    expired: false,
    expiresAt: expTime.getTime(),
    remainingMs: expTime.getTime() - now.getTime(),
    trialsCompleted: completed,
    maxTrials: MAX_TRIALS
  };
}

function handleSaveTrial_(data) {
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
      message: 'Session expired (30-min limit). Trial not accepted; request a new OTP.'
    };
  }

  const completed = Number(found.row[9] || 0);
  if (completed >= MAX_TRIALS) {
    return {
      ok: false,
      expired: true,
      sessionComplete: true,
      trialsCompleted: completed,
      message: 'You have already completed all 15 trials for this OTP.'
    };
  }

  if (!data.isPerfect) {
    return {
      ok: false,
      message: 'Every trial must have a 100% score before saving.'
    };
  }

  const nextTrial = completed + 1;
  const bounds = getTrialBounds_(nextTrial);
  const numStr = String(data.number || '0').replace(/\D/g, '') || '0';
  const numVal = Number(numStr);

  if (isNaN(numVal) || numVal < bounds.minVal || numVal > bounds.maxVal) {
    return {
      ok: false,
      message: `Trial ${nextTrial} requires a ${bounds.minDigits} to ${bounds.maxDigits} digit number (${bounds.minVal} - ${bounds.maxVal}).`
    };
  }

  const usedSec = parseHmsToSec_(data.usedTime);
  const cappedUsedTime = usedSec > MAX_PLAY_SEC ? formatSecToHms_(MAX_PLAY_SEC) : (data.usedTime || '00h:00m:00s');

  const scoreSheet = getOrCreateSheet_(SHEET_SCORES, TRIAL_HEADERS);
  scoreSheet.appendRow([
    new Date(),
    data.name || found.row[1] || '',
    email,
    `Trial ${nextTrial}`,
    numStr,
    cappedUsedTime,
    sessionStatus
  ]);

  otpSheet.getRange(found.rowIndex, 10).setValue(nextTrial);
  if (nextTrial >= MAX_TRIALS) {
    otpSheet.getRange(found.rowIndex, 6).setValue('COMPLETED');
  }

  return {
    ok: true,
    trialsCompleted: nextTrial,
    maxTrials: MAX_TRIALS,
    sessionComplete: nextTrial >= MAX_TRIALS,
    message: nextTrial >= MAX_TRIALS
      ? 'Trial 15 completed with 100%! All 15 trials are done.'
      : `Trial ${nextTrial} saved (${cappedUsedTime})! Proceeding to Trial ${nextTrial + 1}.`
  };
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
