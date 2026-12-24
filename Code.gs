// ======================================================
// PART-1: Google Apps Script Backend (Code.gs) — 30-Min / 15 Trials + Levelwise Logs
// Version: 2026-12-24 08:25 IST
// Target Sheet: 1f6qlGbqOWVrcieRk4bhW7FwRR6uHipWjrAaZ_THFfWo
// ======================================================

const SPREADSHEET_ID   = '1f6qlGbqOWVrcieRk4bhW7FwRR6uHipWjrAaZ_THFfWo';
const SHEET_OTP        = 'OTP_Logs';
const SHEET_SCORES     = 'Game_Scores';
const SHEET_LEVELS     = 'Level_Scores';
const OTP_TTL_MS       = 10 * 60 * 1000; // 10 min to enter OTP
const SESSION_TTL_MS   = 30 * 60 * 1000; // 30 min continuous gameplay window
const MAX_OTP_PER_DAY  = 3;              // Max 3 OTPs per day per email
const MAX_TRIALS       = 15;             // Max 15 trials (100% score each) per OTP
const TRIALS_PER_LEVEL = 3;              // Every 3 trials = 1 level (Levels 1-5)
const MAX_PLAY_SEC     = 30 * 60;        // 1800s cap
const TIMEZONE_IST     = 'Asia/Kolkata';

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = data.action;

    if (action === 'send_otp')           return jsonResponse_(handleSendOtp_(data));
    if (action === 'verify_otp')         return jsonResponse_(handleVerifyOtp_(data));
    if (action === 'check_session')      return jsonResponse_(handleCheckSession_(data));
    if (action === 'save_trial')         return jsonResponse_(handleSaveTrial_(data));
    if (action === 'get_level_averages') return jsonResponse_({ ok: true, levelAverages: computeOverallLevelAverages_() });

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

function formatDayKey_(dateVal) {
  const d = (dateVal instanceof Date) ? dateVal : new Date(dateVal);
  if (isNaN(d.getTime())) return '';
  return Utilities.formatDate(d, TIMEZONE_IST, 'yyyy-MM-dd');
}

function getLevelForTrial_(trialNum) {
  return Math.ceil(trialNum / TRIALS_PER_LEVEL);
}

function getSystemForLevel_(levelNum) {
  return Number(levelNum) === 5 ? 'International' : 'Indian';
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
  'Timestamp', 'Name', 'Email', 'Level', 'Trial', 'Number', 'UsedTime', 'SessionStatus'
];

const LEVEL_HEADERS = [
  'Timestamp', 'Name', 'Email', 'SessionToken', 'Level',
  'TrialsInLevel', 'ScorePct', 'TotalUsedTime', 'Status'
];

function handleSendOtp_(data) {
  const name  = String(data.name || '').trim();
  const email = normalizeEmail_(data.email);

  if (!name || !isValidEmail_(email)) {
    return { ok: false, message: 'Enter a valid Name and Gmail address.' };
  }

  const now = new Date();
  const todayKey = formatDayKey_(now);
  const sheet = getOrCreateSheet_(SHEET_OTP, OTP_HEADERS);
  const rows = sheet.getDataRange().getValues();

  let otpCountToday = 0;
  for (let i = 1; i < rows.length; i++) {
    const rowEmail = normalizeEmail_(rows[i][2]);
    const rowStatus = String(rows[i][5] || '');
    if (rowEmail === email && formatDayKey_(rows[i][0]) === todayKey && rowStatus !== 'FAILED') {
      otpCountToday++;
    }
  }

  if (otpCountToday >= MAX_OTP_PER_DAY) {
    return {
      ok: false,
      message: `Daily OTP limit reached (${MAX_OTP_PER_DAY} OTPs/day for ${email}). Try again tomorrow.`
    };
  }

  const otp = String(Math.floor(100000 + Math.random() * 900000));
  const otpExpiresAt = new Date(now.getTime() + OTP_TTL_MS);

  for (let i = 1; i < rows.length; i++) {
    if (normalizeEmail_(rows[i][2]) === email && String(rows[i][5]) === 'PENDING') {
      sheet.getRange(i + 1, 6).setValue('SUPERSEDED');
    }
  }

  let mailStatus = 'SENT';
  try {
    MailApp.sendEmail({
      to: email,
      subject: 'Number Names Game — OTP (30-Min / 15 Trials / 5 Levels)',
      body: [
        `Hello ${name},`,
        '',
        `Your OTP to start the Number Names Game is: ${otp}`,
        `Daily limit: ${MAX_OTP_PER_DAY} OTPs per day (${otpCountToday + 1}/${MAX_OTP_PER_DAY} used today).`,
        'Once verified, you can complete 15 trials (5 levels x 3 trials, 100% score each) within 30 minutes.',
        'Digit Ranges: L1 T1-3 (2-3), L2 T4-6 (4-5), L3 T7-9 (6-7), L4 T10-12 (8-10), L5 T13-15 (3-10).',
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
  return {
    ok: true,
    message: `OTP sent to your Gmail inbox (${otpCountToday + 1}/${MAX_OTP_PER_DAY} used today).`
  };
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
        message: 'OTP verified! Complete 15 trials (5 levels) within 30 minutes.',
        name: rows[i][1],
        email: rowEmail,
        sessionToken: sessionToken,
        expiresAt: sessionExpiresAt.getTime(),
        remainingMs: SESSION_TTL_MS,
        trialsCompleted: 0,
        maxTrials: MAX_TRIALS,
        trialsPerLevel: TRIALS_PER_LEVEL,
        levelAverages: computeOverallLevelAverages_()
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
    return {
      ok: false, expired: true, completed: true, trialsCompleted: completed,
      message: 'All 15 trials completed!', levelAverages: computeOverallLevelAverages_()
    };
  }

  if (isNaN(expTime.getTime()) || now > expTime) {
    sheet.getRange(found.rowIndex, 6).setValue('SESSION_EXPIRED');
    return {
      ok: false, expired: true, remainingMs: 0,
      message: '30-minute play session ended.', levelAverages: computeOverallLevelAverages_()
    };
  }

  return {
    ok: true,
    expired: false,
    expiresAt: expTime.getTime(),
    remainingMs: expTime.getTime() - now.getTime(),
    trialsCompleted: completed,
    maxTrials: MAX_TRIALS,
    trialsPerLevel: TRIALS_PER_LEVEL,
    levelAverages: computeOverallLevelAverages_()
  };
}

function upsertLevelSummary_(name, email, token, levelNum, trialsInLevel, totalUsedSec, isComplete) {
  const levelSheet = getOrCreateSheet_(SHEET_LEVELS, LEVEL_HEADERS);
  const rows = levelSheet.getDataRange().getValues();
  const now = new Date();
  const status = isComplete ? 'COMPLETED' : 'IN_PROGRESS';
  const totalTimeStr = formatSecToHms_(totalUsedSec);

  for (let i = rows.length - 1; i >= 1; i--) {
    if (
      normalizeEmail_(rows[i][2]) === email &&
      String(rows[i][3]).trim() === token &&
      Number(rows[i][4]) === levelNum
    ) {
      const r = i + 1;
      levelSheet.getRange(r, 1).setValue(now);
      levelSheet.getRange(r, 6).setValue(`${trialsInLevel}/${TRIALS_PER_LEVEL}`);
      levelSheet.getRange(r, 7).setValue(100);
      levelSheet.getRange(r, 8).setValue(totalTimeStr);
      levelSheet.getRange(r, 9).setValue(status);
      return;
    }
  }

  levelSheet.appendRow([
    now, name, email, token, levelNum,
    `${trialsInLevel}/${TRIALS_PER_LEVEL}`, 100, totalTimeStr, status
  ]);
}

function computeOverallLevelAverages_() {
  const scoreSheet = getOrCreateSheet_(SHEET_SCORES, TRIAL_HEADERS);
  const rows = scoreSheet.getDataRange().getValues();
  const totalLevels = MAX_TRIALS / TRIALS_PER_LEVEL;

  const stats = {};
  for (let lvl = 1; lvl <= totalLevels; lvl++) {
    stats[lvl] = {
      level: lvl,
      system: getSystemForLevel_(lvl),
      totalSec: 0,
      trialCount: 0,
      users: new Set()
    };
  }

  for (let i = 1; i < rows.length; i++) {
    const email = normalizeEmail_(rows[i][2]);
    const lvlMatch = String(rows[i][3] || '').match(/(\d+)/);
    const lvl = lvlMatch ? Number(lvlMatch[1]) : 0;
    if (!stats[lvl]) continue;

    const sec = parseHmsToSec_(rows[i][6]);
    stats[lvl].totalSec += sec;
    stats[lvl].trialCount += 1;
    if (email) stats[lvl].users.add(email);
  }

  const result = {};
  for (let lvl = 1; lvl <= totalLevels; lvl++) {
    const s = stats[lvl];
    const avgSec = s.users.size > 0 ? Math.round(s.totalSec / s.users.size) : 0;
    result[lvl] = {
      level: lvl,
      system: s.system,
      usersCount: s.users.size,
      trialCount: s.trialCount,
      avgSec: avgSec,
      avgTime: formatSecToHms_(avgSec)
    };
  }
  return result;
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
      message: 'Session expired (30-min limit). Trial not accepted; request a new OTP.',
      levelAverages: computeOverallLevelAverages_()
    };
  }

  const completed = Number(found.row[9] || 0);
  if (completed >= MAX_TRIALS) {
    return {
      ok: false,
      expired: true,
      sessionComplete: true,
      trialsCompleted: completed,
      message: 'You have already completed all 15 trials for this OTP.',
      levelAverages: computeOverallLevelAverages_()
    };
  }

  if (!data.isPerfect) {
    return {
      ok: false,
      message: 'Every trial must have a 100% score before saving.'
    };
  }

  const nextTrial = completed + 1;
  const levelNum  = getLevelForTrial_(nextTrial);
  const bounds    = getTrialBounds_(nextTrial);
  const numStr    = String(data.number || '0').replace(/\D/g, '') || '0';
  const numVal    = Number(numStr);

  if (isNaN(numVal) || numVal < bounds.minVal || numVal > bounds.maxVal) {
    return {
      ok: false,
      message: `Trial ${nextTrial} requires a ${bounds.minDigits} to ${bounds.maxDigits} digit number (${bounds.minVal} - ${bounds.maxVal}).`
    };
  }

  const usedSec = Math.min(MAX_PLAY_SEC, parseHmsToSec_(data.usedTime));
  const cappedUsedTime = formatSecToHms_(usedSec);
  const playerName = data.name || found.row[1] || '';

  const scoreSheet = getOrCreateSheet_(SHEET_SCORES, TRIAL_HEADERS);
  scoreSheet.appendRow([
    new Date(),
    playerName,
    email,
    `Level ${levelNum}`,
    `Trial ${nextTrial}`,
    numStr,
    cappedUsedTime,
    sessionStatus
  ]);

  const scoreRows = scoreSheet.getDataRange().getValues();
  let trialsInLevel = 0;
  let levelUsedSec = 0;
  const startTrialOfLevel = (levelNum - 1) * TRIALS_PER_LEVEL + 1;
  const endTrialOfLevel   = levelNum * TRIALS_PER_LEVEL;

  for (let i = scoreRows.length - 1; i >= 1; i--) {
    if (normalizeEmail_(scoreRows[i][2]) !== email) continue;
    const tMatch = String(scoreRows[i][4]).match(/(\d+)/);
    const tNum = tMatch ? Number(tMatch[1]) : 0;
    if (tNum >= startTrialOfLevel && tNum <= endTrialOfLevel && tNum <= nextTrial) {
      if (trialsInLevel > 0 && tNum === endTrialOfLevel) break;
      trialsInLevel++;
      levelUsedSec += parseHmsToSec_(scoreRows[i][6]);
      if (tNum === startTrialOfLevel) break;
    }
  }

  const levelComplete = (nextTrial % TRIALS_PER_LEVEL === 0);
  upsertLevelSummary_(playerName, email, token, levelNum, trialsInLevel, levelUsedSec, levelComplete);

  otpSheet.getRange(found.rowIndex, 10).setValue(nextTrial);
  if (nextTrial >= MAX_TRIALS) {
    otpSheet.getRange(found.rowIndex, 6).setValue('COMPLETED');
  }

  return {
    ok: true,
    level: levelNum,
    levelComplete: levelComplete,
    trialsCompleted: nextTrial,
    maxTrials: MAX_TRIALS,
    sessionComplete: nextTrial >= MAX_TRIALS,
    levelAverages: computeOverallLevelAverages_(),
    message: nextTrial >= MAX_TRIALS
      ? 'Level 5 / Trial 15 completed with 100%! All 15 trials are done.'
      : levelComplete
        ? `Level ${levelNum} completed! Moving to Level ${levelNum + 1}, Trial ${nextTrial + 1}.`
        : `Level ${levelNum} — Trial ${nextTrial} saved (${cappedUsedTime}).`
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
