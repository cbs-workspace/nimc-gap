/**
 * Enrolment Officers Pre-Training Survey (NIMC) - Google Apps Script backend
 * Max score = 30 (confidence) + 60 (knowledge) + 10 (comments) = 100
 *
 * This project is bound to the response spreadsheet via Extensions -> Apps Script.
 * It therefore uses the active spreadsheet instead of a hard-coded sheet ID.
 */

const SUBMISSION_PREFIX = 'CNL-NIMC';
const RESPONSE_SHEET_NAME = 'Responses'; // created automatically if no response tab exists yet

/** Returns the spreadsheet this script is attached to. */
function getResponseSpreadsheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('Attach this script to the response Google Sheet (Extensions -> Apps Script).');
  }
  return ss;
}

// Answer key stays on the server only (never sent to the browser)
const ANSWER_KEY = {
  C1: 'C', C2: 'A', C3: 'D', C4: 'B', C5: 'B',
  C6: 'D', C7: 'A', C8: 'C', C9: 'D', C10: 'B',
  C11: 'C', C12: 'A', C13: 'B', C14: 'D', C15: 'A',
  C16: 'C', C17: 'B', C18: 'D', C19: 'C', C20: 'B'
};

const CONFIDENCE_ITEMS = [
  'Enrolling clients using the Windows application',
  'Enrolling clients using the Android (KOICA) application',
  'Registering amputees',
  'Handling special cases (minors, elderly, persons with disabilities, non-citizens)',
  'Capturing good quality biometrics and avoiding rejections',
  'Using NINAUTH to verify identity',
  'Guiding clients on self-service modification',
  'NIN slip and card issuance',
  'Understanding error messages and taking the right action',
  'Transferring a licence from a faulty system and preparing a device for formatting',
  'Generating and reconciling reports',
  'Working with partners and agents',
  'Registration requirements and the role of Identifiers under the NIMC Act, 2026',
  'Offences and penalties for officers and agents under the NIMC Act, 2026',
  "Protecting clients' personal data and handling disclosure requests"
];

const STATES = ['Abia','Adamawa','Akwa Ibom','Anambra','Bauchi','Bayelsa','Benue','Borno','Cross River','Delta','Ebonyi','Edo','Ekiti','Enugu','FCT','Gombe','Imo','Jigawa','Kaduna','Kano','Katsina','Kebbi','Kogi','Kwara','Lagos','Nasarawa','Niger','Ogun','Ondo','Osun','Oyo','Plateau','Rivers','Sokoto','Taraba','Yobe','Zamfara'];
const SEX = ['Male', 'Female', 'Prefer not to say'];
const PLATFORMS = ['Windows application', 'AES on Android device', 'Both'];
const EXPERIENCE = ['Less than 1 year', '1 to 3 years', '4 to 6 years', 'More than 6 years'];
const PRIOR_TRAINING = ['Yes, within the last 12 months', 'Yes, more than 12 months ago', 'No'];

const MAX_CONFIDENCE = 30, MAX_KNOWLEDGE = 60, MAX_COMMENTS = 10;

/**
 * Returns one HTML document from index.html. The file holds the survey page
 * followed by the dashboard page, each starting with <!DOCTYPE html>.
 */
function htmlPart_(name) {
  const raw = HtmlService.createHtmlOutputFromFile('index').getContent();
  const re = /<!DOCTYPE html>/gi;
  const starts = [];
  let m;
  while ((m = re.exec(raw)) !== null) starts.push(m.index);
  if (starts.length < 2) {
    throw new Error('index.html must contain both HTML documents. Replace it with the merged file.');
  }
  const idx = name === 'dashboard' ? 1 : 0;
  const from = starts[idx];
  const to = idx + 1 < starts.length ? starts[idx + 1] : raw.length;
  return raw.slice(from, to).replace(/^\s+|\s+$/g, '');
}

function doGet(e) {
  // Dashboard:  <web-app-url>?page=dashboard   (login required)
  const isDashboard = !!(e && e.parameter && e.parameter.page === 'dashboard');
  const output = HtmlService.createHtmlOutput(htmlPart_(isDashboard ? 'dashboard' : 'survey'));
  if (isDashboard) {
    return output
      .setTitle('Pre-Training Survey Dashboard')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return output
    .setTitle('Enrolment Officers Pre-Training Survey')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------------------- Spreadsheet menu ---------------------------- */

/** Adds a menu to the bound spreadsheet so organisers can reach the web app quickly. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Pre-Training Survey')
    .addItem('Open survey', 'openSurvey_')
    .addItem('Open dashboard', 'openDashboard_')
    .addSeparator()
    .addItem('Set up first administrator', 'setupFirstAdmin')
    .addItem('Run scoring self-test', 'testScoring')
    .addToUi();
}

function openSurvey_() { openWebApp_('', 'Survey'); }

function openDashboard_() { openWebApp_('?page=dashboard', 'Dashboard'); }

function openWebApp_(query, label) {
  const base = ScriptApp.getService().getUrl();
  if (!base) {
    SpreadsheetApp.getUi().alert('Deploy the script as a web app first (Deploy -> New deployment), then reopen the sheet.');
    return;
  }
  const url = base + query;
  const html = HtmlService.createHtmlOutput(
    '<p style="font-family:Segoe UI,sans-serif;font-size:14px;">Open the <a href="' +
    esc_(url) + '" target="_blank">' + esc_(label) + '</a> in a new tab.</p>'
  );
  SpreadsheetApp.getUi().showModalDialog(html, label);
}

/* ---------------------------- Helpers ---------------------------- */

function buildHeaders_() {
  const h = [
    'Timestamp', 'Submission Number', 'Full Name', 'Surname', 'First Name', 'Other Names',
    'Staff/Enrolment Officer ID', 'Phone Number', 'Email Address', 'Sex', 'State of Posting',
    'Main Platform', 'Years of Experience', 'Previous NIMC Training'
  ];
  for (let i = 1; i <= 15; i++) h.push('B' + i);
  for (let i = 1; i <= 20; i++) h.push('C' + i);
  h.push('D1 Comments');
  h.push('Avg Confidence (1-5)', 'Confidence Score (/30)', 'Knowledge Correct (/20)',
         'Knowledge Score (/60)', 'Act Questions Correct C11-C20 (/10)',
         'Comment Word Count', 'Comments Score (/10)', 'TOTAL SCORE (/100)');
  return h;
}

function toTitleCase_(s) {
  return String(s || '').trim().toLowerCase().replace(/(^|[\s\-'])([a-z])/g, function (m, p, c) {
    return p + c.toUpperCase();
  });
}

function esc_(s) {
  return String(s === undefined || s === null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function round1_(n) { return Math.round(n * 10) / 10; }

function countWords_(text) {
  const t = String(text || '').trim();
  return t ? t.split(/\s+/).filter(Boolean).length : 0;
}

/** Validates and normalises incoming data. Returns {errors:[], data:{}} */
function validate_(f) {
  const errors = [];
  f = f || {};
  const d = {};

  d.surname = String(f.surname || '').trim().toUpperCase();
  d.firstName = toTitleCase_(f.firstName);
  d.otherNames = toTitleCase_(f.otherNames);
  d.staffId = String(f.staffId || '').trim();
  d.phone = String(f.phone || '').trim();
  d.email = String(f.email || '').trim().toLowerCase();
  d.sex = String(f.sex || '');
  d.state = String(f.state || '');
  d.platform = String(f.platform || '');
  d.experience = String(f.experience || '');
  d.priorTraining = String(f.priorTraining || '');
  d.comments = String(f.comments || '').trim();

  if (!d.surname) errors.push('Surname is required');
  if (!d.firstName) errors.push('First name is required');
  if (!/^0\d{10}$/.test(d.phone)) errors.push('Phone number must be 11 digits starting with 0');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.email)) errors.push('A valid email address is required');
  if (SEX.indexOf(d.sex) < 0) errors.push('Sex is required');
  if (STATES.indexOf(d.state) < 0) errors.push('State of posting is required');
  if (PLATFORMS.indexOf(d.platform) < 0) errors.push('Main platform is required');
  if (EXPERIENCE.indexOf(d.experience) < 0) errors.push('Years of experience is required');
  if (PRIOR_TRAINING.indexOf(d.priorTraining) < 0) errors.push('Previous training is required');

  d.confidence = [];
  const conf = f.confidence || {};
  for (let i = 1; i <= 15; i++) {
    const v = parseInt(conf['B' + i], 10);
    if (!(v >= 1 && v <= 5)) errors.push('Rating for B' + i + ' is required (1 to 5)');
    d.confidence.push(v);
  }

  d.knowledge = {};
  const kn = f.knowledge || {};
  Object.keys(ANSWER_KEY).forEach(function (k) {
    const a = String(kn[k] || '').toUpperCase();
    if (['A', 'B', 'C', 'D'].indexOf(a) < 0) errors.push('Answer for ' + k + ' is required');
    d.knowledge[k] = a;
  });

  return { errors: errors, data: d };
}

/** Computes scores. Each section is capped so the total can never exceed 100. */
function computeScores_(d) {
  let sumRatings = 0;
  d.confidence.forEach(function (r) { sumRatings += r; });
  const avgConfidence = Math.round(sumRatings / 15 * 100) / 100;
  const confidenceScore = Math.min(MAX_CONFIDENCE, round1_(sumRatings * 0.4));

  let correct = 0, actCorrect = 0;
  Object.keys(ANSWER_KEY).forEach(function (k) {
    if (d.knowledge[k] === ANSWER_KEY[k]) {
      correct++;
      if (parseInt(k.substring(1), 10) >= 11) actCorrect++;
    }
  });
  const knowledgeScore = Math.min(MAX_KNOWLEDGE, correct * 3);

  const words = countWords_(d.comments);
  const commentsScore = Math.min(MAX_COMMENTS, words === 0 ? 0 : (words < 10 ? 5 : 10));

  const total = Math.min(100, round1_(confidenceScore + knowledgeScore + commentsScore));

  return {
    avgConfidence: avgConfidence, confidenceScore: confidenceScore,
    correct: correct, knowledgeScore: knowledgeScore, actCorrect: actCorrect,
    words: words, commentsScore: commentsScore, total: total
  };
}

function hasResponseHeaders_(sheet) {
  if (!sheet || sheet.getLastRow() < 1) return false;
  const h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function (v) { return String(v == null ? '' : v).trim(); });
  return h.indexOf('Submission Number') >= 0 && h.indexOf('Email Address') >= 0;
}

/** Writes missing headers and keeps staff ID / phone number as text. */
function ensureHeaders_(sheet) {
  const headers = buildHeaders_();
  if (hasResponseHeaders_(sheet)) {
    const existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
      .map(function (v) { return String(v == null ? '' : v).trim(); });
    const missing = headers.filter(function (h) { return existing.indexOf(h) < 0; });
    if (missing.length) {
      sheet.getRange(1, existing.length + 1, 1, missing.length).setValues([missing]);
      sheet.getRange(1, 1, 1, existing.length + missing.length)
        .setFontWeight('bold').setBackground('#e3dfaf');
    }
  } else {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e3dfaf');
    sheet.setFrozenRows(1);
  }
  // Columns G and H: staff/enrolment ID and phone number (preserve leading zeros).
  sheet.getRange(2, 7, Math.max(1, sheet.getMaxRows() - 1), 2).setNumberFormat('@');
}

/** Picks the dedicated response tab, an existing response tab, or creates one. */
function getSheet_() {
  const ss = getResponseSpreadsheet_();
  let sheet = ss.getSheetByName(RESPONSE_SHEET_NAME);
  if (!sheet) sheet = ss.getSheets().filter(hasResponseHeaders_)[0] || null;
  if (!sheet) {
    const first = ss.getSheets()[0];
    sheet = (first && first.getLastRow() === 0) ? first : ss.insertSheet(RESPONSE_SHEET_NAME);
  }
  ensureHeaders_(sheet);
  return sheet;
}

function findDuplicate_(sheet, email, phone) {
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const emailCol = headers.indexOf('Email Address') + 1;
  const phoneCol = headers.indexOf('Phone Number') + 1;
  const emails = emailCol > 0 ? sheet.getRange(2, emailCol, last - 1, 1).getValues() : [];
  const phones = phoneCol > 0 ? sheet.getRange(2, phoneCol, last - 1, 1).getValues() : [];
  for (let i = 0; i < emails.length; i++) {
    if (String(emails[i][0]).trim().toLowerCase() === email) return 'email address';
    if (phoneCol > 0) {
      let p = String(phones[i][0]).trim();
      if (p.length === 10 && p.charAt(0) !== '0') p = '0' + p; // phone stored as number earlier
      if (p === phone) return 'phone number';
    }
  }
  return null;
}

/** Sequential number CNL-NIMC-YYYY-000001, resets each year. Call only while holding the lock. */
function nextSubmissionNumber_(sheet) {
  // Use the spreadsheet's time zone so the year matches the saved Timestamp.
  const year = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy');
  // Document properties travel with this bound spreadsheet.
  const props = PropertiesService.getDocumentProperties();
  const key = 'COUNTER_' + year;
  let counter = parseInt(props.getProperty(key), 10);

  if (isNaN(counter)) {
    // First use this year: continue from the highest number already in the sheet
    counter = 0;
    const last = sheet.getLastRow();
    if (last >= 2) {
      const nums = sheet.getRange(2, 2, last - 1, 1).getValues();
      const prefix = SUBMISSION_PREFIX + '-' + year + '-';
      nums.forEach(function (r) {
        const s = String(r[0]);
        if (s.indexOf(prefix) === 0) {
          const n = parseInt(s.substring(prefix.length), 10);
          if (n > counter) counter = n;
        }
      });
    }
  }
  counter++;
  props.setProperty(key, String(counter));
  return SUBMISSION_PREFIX + '-' + year + '-' + ('000000' + counter).slice(-6);
}

/* ---------------------------- Submission ---------------------------- */

function submitForm(formData) {
  try {
    const v = validate_(formData);
    if (v.errors.length) {
      return { success: false, error: v.errors.join('; ') };
    }
    const d = v.data;
    const s = computeScores_(d);

    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    let submissionNumber, timestamp;
    try {
      const sheet = getSheet_();

      const dup = findDuplicate_(sheet, d.email, d.phone);
      if (dup) {
        return {
          success: false,
          error: 'A submission with this ' + dup + ' already exists. Each participant may submit only once.'
        };
      }

      submissionNumber = nextSubmissionNumber_(sheet);
      timestamp = new Date();
      const fullName = (d.surname + ' ' + d.firstName + (d.otherNames ? ' ' + d.otherNames : '')).trim();

      const row = [
        timestamp, submissionNumber, fullName, d.surname, d.firstName, d.otherNames,
        d.staffId, d.phone, d.email, d.sex, d.state, d.platform, d.experience, d.priorTraining
      ];
      d.confidence.forEach(function (r) { row.push(r); });
      for (let i = 1; i <= 20; i++) row.push(d.knowledge['C' + i]);
      row.push(d.comments);
      row.push(s.avgConfidence, s.confidenceScore, s.correct, s.knowledgeScore,
               s.actCorrect, s.words, s.commentsScore, s.total);

      const r = sheet.getLastRow() + 1;
      sheet.getRange(r, 7, 1, 2).setNumberFormat('@'); // staff ID + phone as text
      sheet.getRange(r, 1, 1, row.length).setValues([row]);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }

    let emailSent = false, emailError = null;
    try {
      sendConfirmationEmail_(d, submissionNumber, timestamp);
      emailSent = true;
    } catch (err) {
      emailError = err.toString();
      Logger.log('Email failed: ' + emailError);
    }

    // Scores are intentionally NOT returned to the participant
    return {
      success: true,
      submissionNumber: submissionNumber,
      timestamp: Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm'),
      emailSent: emailSent,
      emailError: emailError
    };
  } catch (error) {
    Logger.log('submitForm error: ' + error.toString());
    return { success: false, error: 'Unexpected error: ' + error.toString() };
  }
}

/* ---------------------------- Email ---------------------------- */

function sendConfirmationEmail_(d, submissionNumber, timestamp) {
  const fullName = (d.surname + ' ' + d.firstName + (d.otherNames ? ' ' + d.otherNames : '')).trim();
  const dateStr = Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'dd MMMM yyyy, HH:mm');
  const subject = 'Pre-Training Survey Confirmation - ' + submissionNumber;

  const row = function (label, value) {
    return '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee;font-weight:600;color:#555;width:42%;">' +
      esc_(label) + '</td><td style="padding:6px 10px;border-bottom:1px solid #eee;">' + esc_(value || '-') + '</td></tr>';
  };

  let confRows = '', plainConf = '';
  CONFIDENCE_ITEMS.forEach(function (item, i) {
    confRows += row('B' + (i + 1) + '. ' + item, d.confidence[i] + ' / 5');
    plainConf += 'B' + (i + 1) + '. ' + item + ': ' + d.confidence[i] + '/5\n';
  });

  let ansCells = '', plainAns = '';
  for (let i = 1; i <= 20; i++) {
    ansCells += '<td style="padding:6px 10px;border:1px solid #eee;text-align:center;">C' + i + ': <b>' + d.knowledge['C' + i] + '</b></td>';
    if (i % 4 === 0 && i < 20) ansCells += '</tr><tr>';
    plainAns += 'C' + i + ': ' + d.knowledge['C' + i] + (i % 5 === 0 ? '\n' : '   ');
  }

  const htmlBody =
    '<div style="font-family:Segoe UI,Tahoma,Arial,sans-serif;max-width:640px;margin:auto;color:#333;line-height:1.5;">' +
    '<div style="background:#e3dfaf;padding:16px;text-align:center;border-radius:10px 10px 0 0;">' +
    '<h2 style="margin:0;color:#094f18;">Enrolment Officers Pre-Training Survey</h2>' +
    '<p style="margin:4px 0 0;color:#0e609e;">Submission Confirmation</p></div>' +
    '<div style="padding:18px;border:1px solid #e3dfaf;border-top:none;">' +
    '<p>Dear <strong>' + esc_(fullName) + '</strong>,</p>' +
    '<p>Thank you for completing the Pre-Training Survey. We have received your submission.</p>' +
    '<div style="background:#1f541c;color:#fff;padding:12px;border-radius:8px;text-align:center;font-size:18px;font-weight:bold;">' +
    'Submission Number: ' + esc_(submissionNumber) + '</div>' +
    '<p style="text-align:center;color:#666;font-size:13px;">Please keep this number for your records.</p>' +
    '<h3 style="color:#094f18;">Participant Information</h3><table style="width:100%;border-collapse:collapse;">' +
    row('Full Name', fullName) + row('Staff/Enrolment Officer ID', d.staffId) + row('Phone Number', d.phone) +
    row('Email', d.email) + row('Sex', d.sex) + row('State of Posting', d.state) +
    row('Main Platform', d.platform) + row('Years of Experience', d.experience) +
    row('Previous NIMC Training', d.priorTraining) + row('Submitted', dateStr) + '</table>' +
    '<h3 style="color:#094f18;">Self-assessed Confidence</h3><table style="width:100%;border-collapse:collapse;">' + confRows + '</table>' +
    '<h3 style="color:#094f18;">Knowledge Check - Your Answers</h3>' +
    '<table style="width:100%;border-collapse:collapse;"><tr>' + ansCells + '</tr></table>' +
    '<h3 style="color:#094f18;">Comments</h3><p style="background:#f9f9f9;padding:10px;border-left:4px solid #31641b;">' +
    esc_(d.comments || '-').replace(/\n/g, '<br>') + '</p>' +
    '<p style="margin-top:24px;">Best regards,<br><strong style="color:#006400;">Capacity Building and Support Team</strong></p></div>' +
    '<div style="background:#1f541c;color:#fff;text-align:center;padding:12px;font-size:12px;border-radius:0 0 10px 10px;">' +
    '&copy; 2026 Capacity Building and Support. All rights reserved.<br>This is an automated message. Please do not reply.</div></div>';

  const plainBody =
    'Enrolment Officers Pre-Training Survey - Submission Confirmation\n\n' +
    'Dear ' + fullName + ',\n\nThank you for completing the Pre-Training Survey.\n\n' +
    'SUBMISSION NUMBER: ' + submissionNumber + '\n(Please keep this number for your records)\n\n' +
    'PARTICIPANT INFORMATION\nFull Name: ' + fullName + '\nStaff ID: ' + (d.staffId || '-') +
    '\nPhone: ' + d.phone + '\nEmail: ' + d.email + '\nSex: ' + d.sex + '\nState of Posting: ' + d.state +
    '\nMain Platform: ' + d.platform + '\nYears of Experience: ' + d.experience +
    '\nPrevious NIMC Training: ' + d.priorTraining + '\nSubmitted: ' + dateStr +
    '\n\nCONFIDENCE RATINGS\n' + plainConf + '\nKNOWLEDGE CHECK ANSWERS\n' + plainAns +
    '\n\nCOMMENTS\n' + (d.comments || '-') +
    '\n\nBest regards,\nCapacity Building and Support Team\n\n' +
    '(c) 2026 Capacity Building and Support. All rights reserved.\nThis is an automated message. Please do not reply.';

  MailApp.sendEmail({
    to: d.email,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    name: 'CNL - Pre-Training Survey'
  });
}

/* ---------------------------- Test helper ---------------------------- */

/** Run once from the editor to authorise Sheets + Mail permissions and check the scoring cap. */
function testScoring() {
  const f = { confidence: {}, knowledge: {}, comments: 'one two three four five six seven eight nine ten' };
  for (let i = 1; i <= 15; i++) f.confidence['B' + i] = 5;
  Object.keys(ANSWER_KEY).forEach(function (k) { f.knowledge[k] = ANSWER_KEY[k]; });
  const d = { confidence: [], knowledge: f.knowledge, comments: f.comments };
  for (let i = 1; i <= 15; i++) d.confidence.push(5);
  Logger.log(JSON.stringify(computeScores_(d))); // expected total = 100
  // Worked example from the guide: 15 correct, ratings sum 48, 12-word comment => 74.2
}


/* ---------------- Dashboard backend (merged from Dashboard.gs) ---------------- */
/**
 * Dashboard backend - access control + role-based statistics for the
 * dashboard section stored in index.html.
 *
 * Roles
 *  - admin           : everything + user management
 *  - organiser       : all statistics, participant-level data, CSV export
 *  - resource_person : anonymous, aggregate, content-focused statistics only
 *                      (no names, contacts, individual scores, or small groups)
 *
 * Every public function re-checks the session and role on the server.
 * Nothing the browser hides is trusted; resource persons never receive personal data.
 */

const USERS_SHEET_NAME = 'Dashboard_Users';
const USER_HEADERS = ['Email', 'Salt', 'Hash', 'Role', 'Active', 'SessionVersion', 'CreatedAt', 'LastLogin', 'Notes'];
const DASH_ROLES = ['admin', 'organiser', 'resource_person'];
const SESSION_TTL_SEC = 6 * 60 * 60;   // 6 hours (CacheService maximum)
const MAX_FAILED_LOGINS = 5;
const LOCKOUT_SEC = 15 * 60;
const HASH_ROUNDS = 1000;
const MIN_GROUP_FOR_RESOURCE = 5;      // resource persons see nothing for groups smaller than this

/* ============================ USER STORE ============================ */

function dashUsersSheet_() {
  const ss = getResponseSpreadsheet_();
  let sh = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(USERS_SHEET_NAME);
    sh.appendRow(USER_HEADERS);
    sh.getRange(1, 1, 1, USER_HEADERS.length).setFontWeight('bold').setBackground('#e3dfaf');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, 3).setNumberFormat('@');
  }
  return sh;
}

function dashNormEmail_(e) { return String(e || '').trim().toLowerCase(); }

function dashReadUsers_() {
  const sh = dashUsersSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, USER_HEADERS.length).getValues();
  return vals.map(function (r, i) {
    return {
      row: i + 2, email: dashNormEmail_(r[0]), salt: String(r[1]), hash: String(r[2]),
      role: String(r[3]).trim().toLowerCase(),
      active: r[4] === true || String(r[4]).trim().toLowerCase() === 'yes',
      ver: parseInt(r[5], 10) || 1, createdAt: r[6], lastLogin: r[7], notes: String(r[8] || '')
    };
  }).filter(function (u) { return u.email; });
}

function dashFindUser_(email) {
  email = dashNormEmail_(email);
  const users = dashReadUsers_();
  for (let i = 0; i < users.length; i++) if (users[i].email === email) return users[i];
  return null;
}

function dashHash_(password, salt) {
  const saltBytes = Utilities.newBlob(String(salt)).getBytes();
  let cur = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.newBlob(String(password) + salt).getBytes());
  for (let i = 0; i < HASH_ROUNDS; i++) {
    cur = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, cur.concat(saltBytes));
  }
  return Utilities.base64Encode(cur);
}

function dashSafeEq_(a, b) {
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function dashNewSalt_() { return Utilities.getUuid().replace(/-/g, ''); }

function dashStamp_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
}

function dashCreateUser_(email, password, role, notes) {
  email = dashNormEmail_(email);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Invalid email address.');
  if (String(password || '').length < 8) throw new Error('Password must be at least 8 characters.');
  if (DASH_ROLES.indexOf(role) < 0) throw new Error('Invalid role.');
  if (dashFindUser_(email)) throw new Error('A user with this email already exists.');
  const salt = dashNewSalt_();
  const sh = dashUsersSheet_();
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, 3).setNumberFormat('@');
  sh.getRange(r, 1, 1, USER_HEADERS.length).setValues([[
    email, salt, dashHash_(password, salt), role, 'yes', 1, dashStamp_(), '', notes || ''
  ]]);
}

/**
 * RUN ONCE from the Apps Script editor to create the first administrator.
 * 1) Edit EMAIL and PASSWORD below.  2) Run setupFirstAdmin.
 * 3) Change the values back to placeholders (the password is never stored in plain text).
 */
function setupFirstAdmin() {
  const EMAIL = 'CHANGE_ME@example.com';
  const PASSWORD = 'CHANGE_ME_STRONG_PASSWORD';
  if (EMAIL.indexOf('CHANGE_ME') === 0 || PASSWORD.indexOf('CHANGE_ME') === 0) {
    throw new Error('Edit EMAIL and PASSWORD in setupFirstAdmin() first.');
  }
  dashCreateUser_(EMAIL, PASSWORD, 'admin', 'First administrator');
  Logger.log('Admin created: ' + EMAIL + '. Now reset the placeholders in the code.');
}

/* ============================ SESSIONS ============================ */

const ERR_SESSION = { success: false, error: 'SESSION_INVALID' };
const ERR_FORBIDDEN = { success: false, error: 'FORBIDDEN', message: 'You do not have access to this resource.' };

function authenticateUser(email, password) {
  try {
    email = dashNormEmail_(email);
    password = String(password || '');
    if (!email || !password) return { success: false, message: 'Email and password are required.' };

    const cache = CacheService.getScriptCache();
    const failKey = 'fail_' + email;
    const fails = parseInt(cache.get(failKey) || '0', 10);
    if (fails >= MAX_FAILED_LOGINS) {
      return { success: false, message: 'Too many failed attempts. Please try again in 15 minutes.' };
    }

    const user = dashFindUser_(email);
    let ok = false;
    if (user) {
      ok = user.active && dashSafeEq_(dashHash_(password, user.salt), user.hash);
    } else {
      dashHash_(password, 'dummy-salt'); // equalise timing so unknown emails aren't revealed
    }
    if (!ok) {
      cache.put(failKey, String(fails + 1), LOCKOUT_SEC);
      return { success: false, message: 'Invalid email or password.' };
    }
    cache.remove(failKey);

    const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    cache.put('sess_' + token, JSON.stringify({ email: user.email, role: user.role, ver: user.ver }), SESSION_TTL_SEC);
    dashUsersSheet_().getRange(user.row, 8).setValue(dashStamp_());
    return { success: true, token: token, email: user.email, role: user.role };
  } catch (err) {
    Logger.log('authenticateUser error: ' + err);
    return { success: false, message: 'Sign-in is temporarily unavailable.' };
  }
}

function dashSession_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('sess_' + token);
  if (!raw) return null;
  let s;
  try { s = JSON.parse(raw); } catch (err) { return null; }
  if (!s || !s.email) return null;
  const u = dashFindUser_(s.email);
  if (!u || !u.active || u.ver !== s.ver || u.role !== s.role) return null;
  return s;
}

/** Returns {session} when allowed, otherwise {error} to be returned to the client. */
function dashAuth_(token, roles) {
  const s = dashSession_(token);
  if (!s) return { error: ERR_SESSION };
  if (roles && roles.indexOf(s.role) < 0) return { error: ERR_FORBIDDEN };
  return { session: s };
}

function validateSession(token) {
  const a = dashAuth_(token);
  if (a.error) return a.error;
  return { success: true, email: a.session.email, role: a.session.role };
}

function logoutSession(token) {
  if (token) CacheService.getScriptCache().remove('sess_' + token);
  return { success: true };
}

function changeOwnPassword(token, currentPw, newPw) {
  const a = dashAuth_(token);
  if (a.error) return a.error;
  const u = dashFindUser_(a.session.email);
  if (!dashSafeEq_(dashHash_(currentPw || '', u.salt), u.hash)) return { success: false, message: 'Current password is incorrect.' };
  if (String(newPw || '').length < 8) return { success: false, message: 'New password must be at least 8 characters.' };
  const salt = dashNewSalt_();
  const sh = dashUsersSheet_();
  sh.getRange(u.row, 2, 1, 2).setNumberFormat('@').setValues([[salt, dashHash_(newPw, salt)]]);
  sh.getRange(u.row, 6).setValue(u.ver + 1); // invalidates every existing session
  CacheService.getScriptCache().remove('fail_' + u.email);
  return { success: true };
}

/* ============================ USER MANAGEMENT (admin) ============================ */

function listUsers(token) {
  const a = dashAuth_(token, ['admin']);
  if (a.error) return a.error;
  return {
    success: true,
    users: dashReadUsers_().map(function (u) {
      return { email: u.email, role: u.role, active: u.active ? 'yes' : 'no', createdAt: String(u.createdAt), lastLogin: String(u.lastLogin), notes: u.notes };
    })
  };
}

function addUser(token, p) {
  const a = dashAuth_(token, ['admin']);
  if (a.error) return a.error;
  try {
    dashCreateUser_(p.email, p.password, String(p.role || '').toLowerCase(), String(p.notes || '').slice(0, 200));
    return { success: true, message: 'User created.' };
  } catch (e) { return { success: false, message: e.message }; }
}

function dashAdminCount_() {
  return dashReadUsers_().filter(function (u) { return u.role === 'admin' && u.active; }).length;
}

function setUserActive(token, email, active) {
  const a = dashAuth_(token, ['admin']);
  if (a.error) return a.error;
  const u = dashFindUser_(email);
  if (!u) return { success: false, message: 'User not found.' };
  if (!active && u.role === 'admin' && dashAdminCount_() <= 1) return { success: false, message: 'You cannot deactivate the last administrator.' };
  const sh = dashUsersSheet_();
  sh.getRange(u.row, 5).setValue(active ? 'yes' : 'no');
  sh.getRange(u.row, 6).setValue(u.ver + 1);
  return { success: true };
}

function resetUserPassword(token, email, newPw) {
  const a = dashAuth_(token, ['admin']);
  if (a.error) return a.error;
  const u = dashFindUser_(email);
  if (!u) return { success: false, message: 'User not found.' };
  if (String(newPw || '').length < 8) return { success: false, message: 'Password must be at least 8 characters.' };
  const salt = dashNewSalt_();
  const sh = dashUsersSheet_();
  sh.getRange(u.row, 2, 1, 2).setNumberFormat('@').setValues([[salt, dashHash_(newPw, salt)]]);
  sh.getRange(u.row, 6).setValue(u.ver + 1);
  CacheService.getScriptCache().remove('fail_' + u.email);
  return { success: true };
}

function revokeUserSessions(token, email) {
  const a = dashAuth_(token, ['admin']);
  if (a.error) return a.error;
  const u = dashFindUser_(email);
  if (!u) return { success: false, message: 'User not found.' };
  dashUsersSheet_().getRange(u.row, 6).setValue(u.ver + 1);
  return { success: true, message: 'All sessions revoked.' };
}

/* ============================ DATA ============================ */

function dashLoadRows_() {
  const sheet = getSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const vals = sheet.getRange(1, 1, last, sheet.getLastColumn()).getValues();
  const idx = {};
  vals[0].forEach(function (h, i) { idx[String(h)] = i; });
  const tz = Session.getScriptTimeZone();
  const num = function (v) { const n = parseFloat(v); return isNaN(n) ? 0 : n; };
  const rows = [];

  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const g = function (name) { const k = idx[name]; return k === undefined ? '' : r[k]; };
    if (!g('Submission Number')) continue;

    const conf = [];
    for (let b = 1; b <= 15; b++) { const v = parseInt(g('B' + b), 10); conf.push(v >= 1 && v <= 5 ? v : 0); }
    const valid = conf.filter(function (x) { return x > 0; });
    const know = {};
    for (let c = 1; c <= 20; c++) know['C' + c] = String(g('C' + c)).trim().toUpperCase();

    const ts = g('Timestamp');
    rows.push({
      id: String(g('Submission Number')),
      name: String(g('Full Name')),
      staffId: String(g('Staff/Enrolment Officer ID')),
      phone: String(g('Phone Number')),
      email: String(g('Email Address')),
      sex: String(g('Sex')), state: String(g('State of Posting')), platform: String(g('Main Platform')),
      experience: String(g('Years of Experience')), prior: String(g('Previous NIMC Training')),
      conf: conf,
      avgConf: valid.length ? valid.reduce(function (s, x) { return s + x; }, 0) / valid.length : 0,
      know: know,
      comments: String(g('D1 Comments')).trim(),
      correct: num(g('Knowledge Correct (/20)')),
      actCorrect: num(g('Act Questions Correct C11-C20 (/10)')),
      confScore: num(g('Confidence Score (/30)')),
      knowScore: num(g('Knowledge Score (/60)')),
      commentScore: num(g('Comments Score (/10)')),
      words: num(g('Comment Word Count')),
      total: num(g('TOTAL SCORE (/100)')),
      date: ts instanceof Date ? Utilities.formatDate(ts, tz, 'yyyy-MM-dd') : String(ts).slice(0, 10)
    });
  }
  return rows;
}

const DASH_STOPWORDS = ('the and for that this with from have has had not are was were will would could should about into onto our your you they them their there then than but all any can may more most some such very also been being its it\'s when what which who whom whose how why where while during after before over under again further once here both each few other own same too just only per via etc get got use used using want wants need needs needed hope gain training trainings train enrolment enrolments enrolling enrol enrollment clients client officers officer nimc please like make made take taking really much many well able within without also because since').split(' ');

function dashCount_(rows, fn) {
  const m = {};
  rows.forEach(function (r) { const k = fn(r) || 'Not stated'; m[k] = (m[k] || 0) + 1; });
  return Object.keys(m).map(function (k) { return { label: k, count: m[k] }; })
    .sort(function (a, b) { return b.count - a.count || a.label.localeCompare(b.label); });
}

function dashGroupStats_(rows, fn, isOrg) {
  const m = {};
  rows.forEach(function (r) {
    const k = fn(r) || 'Not stated';
    if (!m[k]) m[k] = { n: 0, total: 0, correct: 0, conf: 0 };
    m[k].n++; m[k].total += r.total; m[k].correct += r.correct; m[k].conf += r.avgConf;
  });
  const r2 = function (x) { return Math.round(x * 100) / 100; };
  return Object.keys(m).map(function (k) {
    const o = m[k];
    const item = { label: k, n: o.n, avgCorrect: r2(o.correct / o.n), avgConfidence: r2(o.conf / o.n) };
    if (isOrg) item.avgTotal = r2(o.total / o.n);
    return item;
  }).filter(function (item) { return isOrg || item.n >= MIN_GROUP_FOR_RESOURCE; })
    .sort(function (a, b) { return b.n - a.n; });
}

function dashAggregate_(rows, isOrg) {
  const n = rows.length;
  const r1 = function (x) { return Math.round(x * 10) / 10; };
  const r2 = function (x) { return Math.round(x * 100) / 100; };
  const avg = function (arr) { return arr.length ? arr.reduce(function (s, x) { return s + x; }, 0) / arr.length : 0; };

  // ---- Knowledge: per-question analysis ----
  const questions = Object.keys(ANSWER_KEY).map(function (id) {
    const counts = { A: 0, B: 0, C: 0, D: 0 };
    let answered = 0;
    rows.forEach(function (r) { const a = r.know[id]; if (counts[a] !== undefined) { counts[a]++; answered++; } });
    const correct = ANSWER_KEY[id];
    let topWrong = '', wm = 0;
    ['A', 'B', 'C', 'D'].forEach(function (l) { if (l !== correct && counts[l] > wm) { wm = counts[l]; topWrong = l; } });
    return {
      id: id, correct: correct, counts: counts, answered: answered,
      correctPct: answered ? r1(counts[correct] / answered * 100) : 0,
      topWrong: topWrong, topWrongCount: wm,
      group: parseInt(id.substring(1), 10) >= 11 ? 'Act' : 'Operations'
    };
  });
  const opsPct = r1(avg(questions.filter(function (q) { return q.group === 'Operations'; }).map(function (q) { return q.correctPct; })));
  const actPct = r1(avg(questions.filter(function (q) { return q.group === 'Act'; }).map(function (q) { return q.correctPct; })));

  // ---- Confidence per topic ----
  const confidence = [];
  for (let b = 0; b < 15; b++) {
    const dist = [0, 0, 0, 0, 0];
    let sum = 0, cnt = 0;
    rows.forEach(function (r) { const v = r.conf[b]; if (v >= 1) { dist[v - 1]++; sum += v; cnt++; } });
    confidence.push({ id: 'B' + (b + 1), avg: cnt ? r2(sum / cnt) : 0, dist: dist });
  }
  const avgConfidence = r2(avg(rows.map(function (r) { return r.avgConf; })));

  // ---- Comments ----
  const freq = {};
  let blank = 0, wordsSum = 0;
  rows.forEach(function (r) {
    if (!r.comments) { blank++; return; }
    wordsSum += r.words;
    const seen = {};
    r.comments.toLowerCase().replace(/[^a-z\s'-]/g, ' ').split(/\s+/).forEach(function (w) {
      w = w.replace(/^[-']+|[-']+$/g, '');
      if (w.length < 4 || DASH_STOPWORDS.indexOf(w) >= 0 || seen[w]) return;
      seen[w] = true; freq[w] = (freq[w] || 0) + 1; // count each word once per respondent
    });
  });
  const wordFreq = Object.keys(freq).map(function (w) { return { word: w, count: freq[w] }; })
    .sort(function (a, b) { return b.count - a.count || a.word.localeCompare(b.word); }).slice(0, 30);
  const commentList = rows.filter(function (r) { return r.comments; }).slice(-120).reverse().map(function (r) {
    const o = { text: r.comments.slice(0, 1500), date: r.date };
    if (isOrg) { o.name = r.name; o.state = r.state; }
    return o;
  });

  // ---- Common ----
  const out = {
    total: n,
    kpis: {
      avgKnowledgePct: r1(avg(rows.map(function (r) { return r.correct / 20 * 100; }))),
      avgCorrect: r2(avg(rows.map(function (r) { return r.correct; }))),
      opsPct: opsPct, actPct: actPct, avgConfidence: avgConfidence,
      commentParticipationPct: n ? r1((n - blank) / n * 100) : 0,
      avgCommentWords: (n - blank) ? r1(wordsSum / (n - blank)) : 0
    },
    questions: questions,
    confidence: confidence,
    demographics: {
      platform: dashCount_(rows, function (r) { return r.platform; }),
      experience: dashCount_(rows, function (r) { return r.experience; }),
      prior: dashCount_(rows, function (r) { return r.prior; })
    },
    groups: {
      platform: dashGroupStats_(rows, function (r) { return r.platform; }, isOrg),
      experience: dashGroupStats_(rows, function (r) { return r.experience; }, isOrg),
      prior: dashGroupStats_(rows, function (r) { return r.prior; }, isOrg)
    },
    comments: { blank: blank, wordFreq: wordFreq, list: commentList }
  };

  // ---- Organiser / admin only ----
  if (isOrg) {
    const totalBins = [];
    for (let i = 0; i < 10; i++) totalBins.push({ label: (i * 10) + (i === 9 ? '–100' : '–' + (i * 10 + 9)), count: 0 });
    const knowBins = [];
    for (let k = 0; k <= 20; k++) knowBins.push({ label: String(k), count: 0 });
    const confBins = [];
    for (let c = 0; c < 8; c++) confBins.push({ label: (1 + c * 0.5).toFixed(1) + (c === 7 ? '–5.0' : '–' + (1.5 + c * 0.5).toFixed(1)), count: 0 });
    const timeline = {};
    rows.forEach(function (r) {
      totalBins[Math.min(9, Math.floor(r.total / 10))].count++;
      knowBins[Math.max(0, Math.min(20, Math.round(r.correct)))].count++;
      if (r.avgConf >= 1) confBins[Math.min(7, Math.floor((r.avgConf - 1) / 0.5))].count++;
      timeline[r.date] = (timeline[r.date] || 0) + 1;
    });
    out.kpis.avgTotal = r1(avg(rows.map(function (r) { return r.total; })));
    out.kpis.avgKnowledgeScore = r1(avg(rows.map(function (r) { return r.knowScore; })));
    out.kpis.avgConfidenceScore = r1(avg(rows.map(function (r) { return r.confScore; })));
    out.kpis.maxTotal = n ? Math.max.apply(null, rows.map(function (r) { return r.total; })) : 0;
    out.kpis.minTotal = n ? Math.min.apply(null, rows.map(function (r) { return r.total; })) : 0;
    out.kpis.avgCommentScore = r1(avg(rows.map(function (r) { return r.commentScore; })));
    out.demographics.sex = dashCount_(rows, function (r) { return r.sex; });
    out.demographics.state = dashCount_(rows, function (r) { return r.state; });
    out.groups.state = dashGroupStats_(rows, function (r) { return r.state; }, true);
    out.groups.sex = dashGroupStats_(rows, function (r) { return r.sex; }, true);
    out.histograms = { total: totalBins, knowledge: knowBins, confidence: confBins };
    out.timeline = Object.keys(timeline).sort().map(function (d) { return { date: d, count: timeline[d] }; });
    out.scatter = rows.filter(function (r) { return r.avgConf >= 1; }).map(function (r) { return { x: r2(r.avgConf), y: r.correct }; });
  }
  return out;
}

function getDashboardData(token, filters) {
  const a = dashAuth_(token, ['admin', 'organiser', 'resource_person']);
  if (a.error) return a.error;
  try {
    const role = a.session.role;
    const isOrg = role !== 'resource_person';
    const all = dashLoadRows_();
    filters = filters || {};

    const uniq = function (fn) {
      const s = {}; all.forEach(function (r) { const v = fn(r); if (v) s[v] = true; });
      return Object.keys(s).sort();
    };
    const expOrder = ['Less than 1 year', '1 to 3 years', '4 to 6 years', 'More than 6 years'];
    const filterOptions = {
      platform: uniq(function (r) { return r.platform; }),
      experience: expOrder.filter(function (e) { return all.some(function (r) { return r.experience === e; }); }),
      prior: uniq(function (r) { return r.prior; })
    };
    if (isOrg) filterOptions.state = uniq(function (r) { return r.state; });

    const rows = all.filter(function (r) {
      if (filters.platform && r.platform !== filters.platform) return false;
      if (filters.experience && r.experience !== filters.experience) return false;
      if (filters.prior && r.prior !== filters.prior) return false;
      if (isOrg && filters.state && r.state !== filters.state) return false;
      return true;
    });

    const base = {
      success: true, role: role, email: a.session.email,
      generatedAt: dashStamp_(), totalAll: all.length, filteredCount: rows.length, filterOptions: filterOptions
    };

    // Privacy: resource persons need a minimum number of respondents before seeing anything
    if (!isOrg && rows.length < MIN_GROUP_FOR_RESOURCE) {
      base.suppressed = true;
      base.message = 'Statistics appear once at least ' + MIN_GROUP_FOR_RESOURCE + ' participants match (currently ' + rows.length + ').';
      return base;
    }

    base.agg = dashAggregate_(rows, isOrg);
    if (isOrg) {
      base.participants = rows.map(function (r) {
        return {
          id: r.id, name: r.name, state: r.state, platform: r.platform, experience: r.experience, prior: r.prior,
          avgConf: Math.round(r.avgConf * 100) / 100, correct: r.correct, commentScore: r.commentScore,
          total: r.total, date: r.date
        };
      });
    }
    return base;
  } catch (err) {
    Logger.log('getDashboardData error: ' + err);
    return { success: false, message: 'Could not load data: ' + err };
  }
}

function dashCsvCell_(v) {
  let s = String(v === null || v === undefined ? '' : v);
  if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; // neutralise spreadsheet formula injection
  return '"' + s.replace(/"/g, '""') + '"';
}

function exportParticipantsCsv(token) {
  const a = dashAuth_(token, ['admin', 'organiser']);
  if (a.error) return a.error;
  const rows = dashLoadRows_();
  const head = ['Submission Number', 'Full Name', 'Staff ID', 'Phone', 'Email', 'Sex', 'State', 'Platform', 'Experience',
    'Previous Training', 'Avg Confidence (1-5)', 'Confidence Score (/30)', 'Knowledge Correct (/20)', 'Knowledge Score (/60)',
    'Act Correct (/10)', 'Comment Words', 'Comments Score (/10)', 'TOTAL (/100)', 'Date'];
  const lines = [head.map(dashCsvCell_).join(',')];
  rows.forEach(function (r) {
    lines.push([r.id, r.name, r.staffId, r.phone, r.email, r.sex, r.state, r.platform, r.experience, r.prior,
      Math.round(r.avgConf * 100) / 100, r.confScore, r.correct, r.knowScore, r.actCorrect, r.words, r.commentScore,
      r.total, r.date].map(dashCsvCell_).join(','));
  });
  return { success: true, csv: lines.join('\r\n') };
}
