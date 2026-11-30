/**
 * Enrolment Officers Post-Training Survey (NIMC) - Google Apps Script backend
 * Max score = 15 (confidence) + 60 (knowledge) + 5 x 4 (evaluation) + 5 (comments) = 100
 *
 * Bound to the SAME spreadsheet as the pre-training app via Extensions -> Apps Script.
 * Responses are written to a separate tab, Responses_Post; dashboard accounts live in
 * Dashboard_Users_Post. The submission counter uses POST_COUNTER_YYYY so it never
 * collides with the pre-training counter.
 */

const SUBMISSION_PREFIX = 'CNL-NIMC';
const RESPONSE_SHEET_NAME = 'Responses_Post';
const PRE_SHEET_NAME = 'Responses';
const USERS_SHEET_NAME = 'Dashboard_Users_Post';

/* Certificate settings. Text placeholders replaced in the Slide:
   {{FULL_NAME}} = SURNAME First Name Other Names
   {{Location}}  = admin-managed training location (never entered by participants)
   {{CERT_NO}}   = the full submission number, e.g. CNL-NIMC-2026-000001
   Image placeholders {{QR_CODE}} / {{QR}} are replaced with a verification QR. */
const CERT_TEMPLATE_ID = '1bmW_kiGcw5XLnENCfqowU9n6AP76Lvs7HhjIHLYvfC8';
const CERT_PLACEHOLDER_NAME = '{{FULL_NAME}}';
const CERT_PLACEHOLDER_LOCATION = '{{Location}}';
const CERT_PLACEHOLDER_NO = '{{CERT_NO}}';
const CERT_PLACEHOLDER_QR = '{{QR_CODE}}';
const CERT_RECORD_SHEET_NAME = 'Certificates';
const CERT_LOCATION_KEY = 'POST_CERT_LOCATION';
const CERT_VERIFY_BASE_URL = ''; // blank = this web app's /exec URL
const CERT_VERIFY_LOG_SHEET_NAME = 'Certificate_Verification_Log';
const CERT_VERIFY_LOG_HEADERS = ['Checked At', 'Certificate No', 'Result'];
const CERT_RECORD_HEADERS = [
  'Timestamp', 'Submission Number', 'Certificate No', 'Full Name', 'Email Address',
  'Location', 'Template Id', 'PDF File Name', 'Status', 'Email Sent', 'Email Error'
];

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

// Post-training evaluation sections (all 1-5 agree / quality ratings)
const ORG_ITEMS = [
  'I received adequate notice and information about the training.',
  'Registration and check-in on arrival were orderly.',
  'The venue was suitable (space, seating, ventilation, noise).',
  'The sound system, projector and other audio-visual equipment worked well.',
  'Power supply and internet access supported the practical sessions.',
  'Breakfast was of good quality and served at a suitable time.',
  'The programme started and ended at the scheduled times.',
  'The training materials and handouts were adequate.',
  'The organising team was helpful and responsive.'
];
const CONTENT_ITEMS = [
  'The training objectives were clear.',
  'The content was relevant to my daily work.',
  'The topics were pitched at the right level for me.',
  'The sessions followed a logical order.',
  'The updates on enrolment and verification were useful and new to me.',
  'The hands-on sessions gave me enough practice.',
  'The NIMC Act, 2026 session helped me understand my responsibilities.',
  'There was enough time for questions and discussion.'
];
const RP_ITEMS = [
  'The resource person showed strong knowledge of the subject.',
  'The resource person explained topics clearly.',
  'The resource person used practical examples and demonstrations.',
  'The resource person encouraged questions and answered them satisfactorily.',
  'The resource person kept the session engaging.',
  'The resource person managed time well.',
  'The resource person was respectful and approachable.',
  'The resource person managed the large group well.'
];
const SESSION_ITEMS = [
  'Overview of enrolment applications',
  'Windows enrolment updates (including amputee registration)',
  'Android (KOICA) enrolment updates (including amputee registration)',
  'Special cases and data quality',
  'NINAUTH and updates',
  'Self-service modification',
  'NIN slip and card issuance',
  'Error messages, licence transfer and device formatting',
  'Hands-on practice and troubleshooting sessions',
  'Report generation and partner/agent management',
  'NIMC Act, 2026',
  'Data protection, ethics and code of conduct'
];
const SATISFACTION_ITEMS = [
  'The training overall',
  'The organisation of the training',
  "The resource person's delivery",
  'The usefulness of what I learned for my work',
  'The training materials and demonstrations'
];

const STATES = ['Abia','Adamawa','Akwa Ibom','Anambra','Bauchi','Bayelsa','Benue','Borno','Cross River','Delta','Ebonyi','Edo','Ekiti','Enugu','FCT','Gombe','Imo','Jigawa','Kaduna','Kano','Katsina','Kebbi','Kogi','Kwara','Lagos','Nasarawa','Niger','Ogun','Ondo','Osun','Oyo','Plateau','Rivers','Sokoto','Taraba','Yobe','Zamfara'];
const SEX = ['Male', 'Female', 'Prefer not to say'];

const MAX_CONFIDENCE = 15, MAX_KNOWLEDGE = 60, MAX_EVAL = 4, MAX_COMMENTS = 5;
const EXPECT_OPTIONS = ['A', 'B', 'C', 'D', 'E'];
const LENGTH_OPTIONS = ['A', 'B', 'C'];
const APPLY_OPTIONS = ['A', 'B', 'C', 'D', 'E'];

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
  const params = (e && e.parameter) || {};

  // QR scans:  <web-app-url>?verify=<certificate-no>   (public, read-only)
  if (params.verify) return certificateVerificationOutput_(params.verify);

  // Dashboard:  <web-app-url>?page=dashboard   (login required)
  const isDashboard = params.page === 'dashboard';
  const output = HtmlService.createHtmlOutput(htmlPart_(isDashboard ? 'dashboard' : 'survey'));
  if (isDashboard) {
    return output
      .setTitle('Post-Training Survey Dashboard')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return output
    .setTitle('Enrolment Officers Post-Training Survey')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------------------- Spreadsheet menu ---------------------------- */

/** Adds a menu to the bound spreadsheet so organisers can reach the web app quickly. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Post-Training Survey')
    .addItem('Open survey', 'openSurvey_')
    .addSeparator()
    .addItem('Grant QR code permissions', 'grantExternalRequestPermission_')
    .addToUi();
}

/** Grants the script.external_request permission needed for QR code generation. */
function grantExternalRequestPermission_() {
  SpreadsheetApp.getUi().alert(
    'To enable QR code generation, you must grant the script external request permission.\n\n' +
    '1. Click "Continue" below.\n' +
    '2. Select your account if prompted.\n' +
    '3. Click "Allow" to grant access to external URLs (qrserver.com).\n' +
    '4. The permission is now saved for this spreadsheet.\n\n' +
    'Click "OK" to continue, or "Cancel" to skip.',
    SpreadsheetApp.getUi().Button.OK,
    SpreadsheetApp.getUi().Button.Cancel
  );
  // The actual permission grant happens when any UrlFetchApp.fetch() is called.
  // This function just shows the UI; the real permission is triggered on first use.
}

/** Verifies that the script has external request permission; logs a warning if not. */
function checkExternalRequestPermission_() {
  try {
    // A simple fetch attempt will throw if permission is missing
    UrlFetchApp.fetch('https://www.google.com/', { muteHttpExceptions: true });
    return true;
  } catch (e) {
    Logger.log('External request permission missing: ' + e.toString());
    return false;
  }
}

/** Appends a note to the spreadsheet about QR permission status. */
function appendQrPermissionNote_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Responses') || ss.getActiveSheet();
  const notes = sheet.getRange('A1').getValue() || '';
  const note = notes ? notes + '\n' : '';
  sheet.getRange('A1').setValue(note + 'QR external request permission: ' + (checkExternalRequestPermission_() ? 'granted' : 'not granted - run grantExternalRequestPermission_'));
}
    .addItem('Open dashboard', 'openDashboard_')
    .addSeparator()
    .addItem('Set certificate location', 'setCertificateLocationMenu_')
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
    'Staff/Enrolment Officer ID', 'Phone Number', 'Email Address', 'Sex', 'State of Posting'
  ];
  for (let i = 1; i <= 15; i++) h.push('B' + i);
  for (let i = 1; i <= 20; i++) h.push('C' + i);
  for (let i = 1; i <= 9; i++) h.push('O' + i);
  for (let i = 1; i <= 8; i++) h.push('D' + i);
  for (let i = 1; i <= 8; i++) h.push('R' + i);
  for (let i = 1; i <= 12; i++) h.push('S' + i);
  for (let i = 1; i <= 9; i++) h.push('T' + i);
  h.push('Comments');
  h.push('Avg Confidence (1-5)', 'Confidence Score (/15)', 'Knowledge Correct (/20)',
         'Knowledge Score (/60)', 'Act Questions Correct C11-C20 (/10)',
         'Org Avg (1-5)', 'Org Score (/4)',
         'Content Avg (1-5)', 'Content Score (/4)',
         'Resource Person Avg (1-5)', 'Resource Person Score (/4)',
         'Sessions Avg (1-5)', 'Sessions Score (/4)',
         'Satisfaction Avg (1-5)', 'Satisfaction Score (/4)',
         'Recommend (0-10)', 'NPS Category',
         'Comment Word Count', 'Comments Score (/5)', 'TOTAL SCORE (/100)');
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

function round2_(n) { return Math.round(n * 100) / 100; }

function countWords_(text) {
  const t = String(text || '').trim();
  return t ? t.split(/\s+/).filter(Boolean).length : 0;
}

function ratingScore_(values, max) {
  const avg = values.reduce(function (s, x) { return s + x; }, 0) / values.length;
  return { avg: round2_(avg), score: Math.min(max, round2_(avg / 5 * max)) };
}

/** Weights for the nine Section 8 items; 1-5 scale throughout. */
function tWeights_(t) {
  const w = [];
  t.satisfy.forEach(function (v) { w.push(v); });
  w.push(t.expect.charCodeAt(0) - 64);                                  // A-E => 1-5
  w.push(t.length === 'A' ? 3 : (t.length === 'B' ? 5 : 3));            // too short / about right / too long
  w.push(t.recommend / 2);                                              // 0-10 => 0-5
  w.push(t.apply.charCodeAt(0) - 64);                                   // A-E => 1-5
  return w;
}

function npsCategory_(score) {
  if (score >= 9) return 'promoter';
  if (score >= 7) return 'passive';
  return 'detractor';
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
  d.comments = String(f.comments || '').trim();

  if (!d.surname) errors.push('Surname is required');
  if (!d.firstName) errors.push('First name is required');
  if (!/^0\d{10}$/.test(d.phone)) errors.push('Phone number must be 11 digits starting with 0');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(d.email)) errors.push('A valid email address is required');
  if (SEX.indexOf(d.sex) < 0) errors.push('Sex is required');
  if (STATES.indexOf(d.state) < 0) errors.push('State of posting is required');

  const readRatings = function (obj, prefix, count) {
    const out = [];
    for (let i = 1; i <= count; i++) {
      const key = prefix + i;
      const raw = String((obj || {})[key] || '').trim();
      const v = parseInt(raw, 10);
      if (!/^[1-5]$/.test(raw) || !(v >= 1 && v <= 5)) errors.push('Rating for ' + key + ' is required (1 to 5)');
      out.push(v);
    }
    return out;
  };

  d.confidence = readRatings(f.confidence, 'B', 15);
  d.org = readRatings(f.org, 'O', 9);
  d.content = readRatings(f.content, 'D', 8);
  d.rp = readRatings(f.rp, 'R', 8);
  d.sessions = readRatings(f.sessions, 'S', 12);

  const kn = f.knowledge || {};
  d.knowledge = {};
  Object.keys(ANSWER_KEY).forEach(function (k) {
    const a = String(kn[k] || '').trim().toUpperCase();
    if (['A', 'B', 'C', 'D'].indexOf(a) < 0) errors.push('Answer for ' + k + ' is required');
    d.knowledge[k] = a;
  });

  const t = f.t || {};
  d.t = { satisfy: [], expect: '', length: '', recommend: NaN, apply: '' };
  for (let i = 1; i <= 5; i++) {
    const key = 'T' + i;
    const raw = String(t[key] || '').trim();
    const v = parseInt(raw, 10);
    if (!/^[1-5]$/.test(raw) || !(v >= 1 && v <= 5)) errors.push('Rating for ' + key + ' is required (1 to 5)');
    d.t.satisfy.push(v);
  }
  d.t.expect = String(t.T6 || '').trim().toUpperCase();
  if (EXPECT_OPTIONS.indexOf(d.t.expect) < 0) errors.push('Answer for T6 is required');
  d.t.length = String(t.T7 || '').trim().toUpperCase();
  if (LENGTH_OPTIONS.indexOf(d.t.length) < 0) errors.push('Answer for T7 is required');
  const recRaw = String(t.T8 || '').trim();
  d.t.recommend = parseInt(recRaw, 10);
  if (!/^(10|[0-9])$/.test(recRaw) || isNaN(d.t.recommend)) errors.push('Rating for T8 is required (0 to 10)');
  d.t.apply = String(t.T9 || '').trim().toUpperCase();
  if (APPLY_OPTIONS.indexOf(d.t.apply) < 0) errors.push('Answer for T9 is required');

  return { errors: errors, data: d };
}

/** Computes scores. Every section is capped so the total can never exceed 100. */
function computeScores_(d) {
  let sumRatings = 0;
  d.confidence.forEach(function (r) { sumRatings += r; });
  const avgConfidence = round2_(sumRatings / 15);
  const confidenceScore = Math.min(MAX_CONFIDENCE, round2_(sumRatings * 0.2));

  let correct = 0, actCorrect = 0;
  Object.keys(ANSWER_KEY).forEach(function (k) {
    if (d.knowledge[k] === ANSWER_KEY[k]) {
      correct++;
      if (parseInt(k.substring(1), 10) >= 11) actCorrect++;
    }
  });
  const knowledgeScore = Math.min(MAX_KNOWLEDGE, correct * 3);

  const org = ratingScore_(d.org, MAX_EVAL);
  const content = ratingScore_(d.content, MAX_EVAL);
  const rp = ratingScore_(d.rp, MAX_EVAL);
  const sessions = ratingScore_(d.sessions, MAX_EVAL);
  const tWeights = tWeights_(d.t);
  const sat = ratingScore_(tWeights, MAX_EVAL);

  const words = countWords_(d.comments);
  const commentsScore = Math.min(MAX_COMMENTS, words === 0 ? 0 : (words < 10 ? 2 : 5));

  const total = Math.min(100, round2_(
    confidenceScore + knowledgeScore + org.score + content.score + rp.score +
    sessions.score + sat.score + commentsScore
  ));

  return {
    avgConfidence: avgConfidence, confidenceScore: confidenceScore,
    correct: correct, knowledgeScore: knowledgeScore, actCorrect: actCorrect,
    orgAvg: org.avg, orgScore: org.score,
    contentAvg: content.avg, contentScore: content.score,
    rpAvg: rp.avg, rpScore: rp.score,
    sessionsAvg: sessions.avg, sessionsScore: sessions.score,
    satAvg: sat.avg, satScore: sat.score,
    recommend: d.t.recommend, npsCategory: npsCategory_(d.t.recommend),
    words: words, commentsScore: commentsScore, total: total
  };
}

function hasResponseHeaders_(sheet) {
  if (!sheet || sheet.getLastRow() < 1) return false;
  const h = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
    .map(function (v) { return String(v == null ? '' : v).trim(); });
  return h.indexOf('Submission Number') >= 0 && h.indexOf('Email Address') >= 0 &&
         h.indexOf('Confidence Score (/15)') >= 0;
}

/** Writes missing headers and keeps staff ID / phone / submission number as text. */
function ensureHeaders_(sheet) {
  const headers = buildHeaders_();
  if (hasResponseHeaders_(sheet)) {
    const existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0]
      .map(function (v) { return String(v == null ? '' : v).trim(); });
    const missing = headers.filter(function (h) { return existing.indexOf(h) < 0; });
    if (missing.length) {
      sheet.getRange(1, existing.length + 1, 1, missing.length).setValues([missing]);
    }
    sheet.getRange(1, 1, 1, Math.max(existing.length, headers.length))
      .setFontWeight('bold').setBackground('#e3dfaf');
  } else {
    if (sheet.getLastRow() === 0 && sheet.getLastColumn() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else {
      // Tab exists but is unrelated: keep its rows and append the expected headers.
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#e3dfaf');
    sheet.setFrozenRows(1);
  }
  // Columns B, G and H: submission number, staff ID and phone (preserve leading zeros).
  sheet.getRange(2, 2, Math.max(1, sheet.getMaxRows() - 1), 1).setNumberFormat('@');
  sheet.getRange(2, 7, Math.max(1, sheet.getMaxRows() - 1), 2).setNumberFormat('@');
}

/** Post responses always go to their own tab in the same spreadsheet. */
function getSheet_() {
  const ss = getResponseSpreadsheet_();
  let sheet = ss.getSheetByName(RESPONSE_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(RESPONSE_SHEET_NAME);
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
      if (p.length === 10 && p.charAt(0) !== '0') p = '0' + p;
      if (p === phone) return 'phone number';
    }
  }
  return null;
}

/** Sequential number CNL-NIMC-YYYY-000001, resets each year. Call only while holding the lock. */
function nextSubmissionNumber_(sheet) {
  const year = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy');
  const props = PropertiesService.getDocumentProperties();
  const key = 'POST_COUNTER_' + year;
  let counter = parseInt(props.getProperty(key), 10);

  if (isNaN(counter)) {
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

/* ---------------------------- Certificates ---------------------------- */

/** Certificate display name: SURNAME First Name Other Names. */
function certificateFullName_(d) {
  return (String(d.surname || '').trim().toUpperCase() + ' ' +
          String(d.firstName || '').trim() +
          (d.otherNames ? ' ' + String(d.otherNames).trim() : '')).trim();
}

/** Admin-managed location text printed into {{Location}}. */
function getCertificateLocation_() {
  return String(PropertiesService.getDocumentProperties().getProperty(CERT_LOCATION_KEY) || '').trim();
}

function setCertificateLocation_(location) {
  const value = String(location || '').trim();
  if (!value) throw new Error('Certificate location cannot be blank.');
  PropertiesService.getDocumentProperties().setProperty(CERT_LOCATION_KEY, value);
  return value;
}

/** Tab containing one row per successfully generated certificate. */
function certificateRecordSheet_() {
  const ss = getResponseSpreadsheet_();
  let sh = ss.getSheetByName(CERT_RECORD_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(CERT_RECORD_SHEET_NAME);

  const lastCol = sh.getLastColumn();
  const existing = lastCol > 0
    ? sh.getRange(1, 1, 1, lastCol).getValues()[0]
        .map(function (v) { return String(v == null ? '' : v).trim(); })
    : [];
  const missing = CERT_RECORD_HEADERS.filter(function (h) { return existing.indexOf(h) < 0; });
  if (!sh.getLastRow()) {
    sh.getRange(1, 1, 1, CERT_RECORD_HEADERS.length).setValues([CERT_RECORD_HEADERS]);
  } else if (missing.length) {
    sh.getRange(1, existing.length + 1, 1, missing.length).setValues([missing]);
  }
  sh.getRange(1, 1, 1, Math.max(existing.length, CERT_RECORD_HEADERS.length))
    .setFontWeight('bold').setBackground('#e3dfaf');
  sh.setFrozenRows(1);
  sh.getRange(2, 2, Math.max(1, sh.getMaxRows() - 1), 2).setNumberFormat('@'); // submission + cert no
  sh.getRange(2, 7, Math.max(1, sh.getMaxRows() - 1), 2).setNumberFormat('@'); // template + file name
  return sh;
}

function readCertificateRecords_() {
  const sh = certificateRecordSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, CERT_RECORD_HEADERS.length).getValues();
  return rows.map(function (r) {
    const ts = r[0];
    return {
      timestamp: ts instanceof Date
        ? Utilities.formatDate(ts, Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm')
        : String(ts || ''),
      submissionNumber: String(r[1] || ''),
      certNo: String(r[2] || ''),
      fullName: String(r[3] || ''),
      email: String(r[4] || ''),
      location: String(r[5] || ''),
      templateId: String(r[6] || ''),
      fileName: String(r[7] || ''),
      status: String(r[8] || ''),
      emailSent: String(r[9] || '').toLowerCase() === 'yes',
      emailError: String(r[10] || '')
    };
  }).reverse();
}

/** Public, read-only certificate lookup used by the QR code on each PDF. */
function certificateVerificationOutput_(certNo) {
  const number = String(certNo == null ? '' : certNo).trim();
  const record = number ? readCertificateRecords_().filter(function (r) {
    return r.certNo === number && String(r.status || '').toLowerCase() === 'issued';
  })[0] : null;
  const valid = !!record;
  logCertificateVerification_(number, valid ? 'Valid' : 'Not found');

  const details = valid ? `
      <div class="badge ok">
        <svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="M7.5 12.5l3 3 6-6.5"/></svg>
        <span>Valid certificate</span>
      </div>
      <dl>
        <dt>Awarded to</dt><dd>${esc_(record.fullName)}</dd>
        <dt>Certificate No.</dt><dd>${esc_(record.certNo)}</dd>
        <dt>Training location</dt><dd>${esc_(record.location)}</dd>
        <dt>Issued on</dt><dd>${esc_(record.timestamp)}</dd>
      </dl>
      <p class="note">Checked against the official register of certificates issued by the NIMC Enrolment Officers Training Survey. Make sure the name and number above match the certificate you were shown.</p>`
    : `
      <div class="badge bad">
        <svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="10"/><path d="M15 9l-6 6M9 9l6 6"/></svg>
        <span>Certificate not found</span>
      </div>
      <p class="note">No issued certificate with the number <strong>${esc_(number) || '&mdash;'}</strong> exists in our register. The document may be altered. Please contact the organisers if you believe this is a mistake.</p>`;

  const html = `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="robots" content="noindex">
  <title>Certificate verification</title>
  <style>
    :root { --green:#094f18; --red:#b3261e; --ink:#1d2b21; --muted:#5f6d63; --line:#d5e2d4; --panel:#f3f8f0; }
    * { box-sizing: border-box; }
    body { margin: 0; padding: 28px 20px; background: #fff; color: var(--ink); font: 15px/1.55 "Segoe UI", Roboto, Arial, sans-serif; }
    .wrap { max-width: 460px; margin: 0 auto; }
    .bar { height: 5px; border-radius: 3px; background: linear-gradient(90deg, var(--green) 0 70%, var(--red) 70% 100%); margin-bottom: 18px; }
    h1 { margin: 0 0 18px; color: var(--green); font-size: 1.25rem; }
    .badge { display: flex; align-items: center; gap: 12px; padding: 14px 16px; border-radius: 10px; font-weight: 700; }
    .badge svg { flex: none; }
    .ok { background: var(--panel); border: 1px solid var(--line); color: var(--green); }
    .bad { background: #fdecee; border: 1px solid #f3b9be; color: var(--red); }
    dl { margin: 18px 0 0; display: grid; grid-template-columns: auto 1fr; gap: 8px 14px; }
    dt { color: var(--muted); font-size: .9rem; }
    dd { margin: 0; font-weight: 600; word-break: break-word; }
    .note { margin: 22px 0 0; color: var(--muted); font-size: .85rem; }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="bar"></div>
    <h1>NIMC Enrolment Officers Training Survey &middot; Certificate verification</h1>
    ${details}
  </div>
</body>
</html>`;

  return HtmlService.createHtmlOutput(html)
    .setTitle('Certificate verification')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Best-effort audit of public QR lookups; never blocks the result page. */
function certificateVerificationLogSheet_() {
  const ss = getResponseSpreadsheet_();
  let sh = ss.getSheetByName(CERT_VERIFY_LOG_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(CERT_VERIFY_LOG_SHEET_NAME);

  const lastCol = sh.getLastColumn();
  const existing = lastCol > 0
    ? sh.getRange(1, 1, 1, lastCol).getValues()[0]
        .map(function (v) { return String(v == null ? '' : v).trim(); })
    : [];
  const missing = CERT_VERIFY_LOG_HEADERS.filter(function (h) { return existing.indexOf(h) < 0; });
  if (!sh.getLastRow()) {
    sh.getRange(1, 1, 1, CERT_VERIFY_LOG_HEADERS.length).setValues([CERT_VERIFY_LOG_HEADERS]);
  } else if (missing.length) {
    sh.getRange(1, existing.length + 1, 1, missing.length).setValues([missing]);
  }
  sh.getRange(1, 1, 1, Math.max(existing.length, CERT_VERIFY_LOG_HEADERS.length))
    .setFontWeight('bold').setBackground('#e3dfaf');
  sh.setFrozenRows(1);
  sh.getRange(2, 2, Math.max(1, sh.getMaxRows() - 1), 1).setNumberFormat('@');
  return sh;
}

function logCertificateVerification_(certNo, result) {
  try {
    const sh = certificateVerificationLogSheet_();
    const r = sh.getLastRow() + 1;
    sh.getRange(r, 2, 1, 1).setNumberFormat('@');
    sh.getRange(r, 1, 1, CERT_VERIFY_LOG_HEADERS.length)
      .setValues([[new Date(), String(certNo || ''), String(result || '')]]);
  } catch (err) {
    Logger.log('Certificate verification log failed: ' + err.toString());
  }
}

function recordCertificate_(cert, d, timestamp, emailSent, emailError) {
  const sh = certificateRecordSheet_();
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 2, 1, 2).setNumberFormat('@');
  sh.getRange(r, 7, 1, 2).setNumberFormat('@');
  sh.getRange(r, 1, 1, CERT_RECORD_HEADERS.length).setValues([[
    timestamp, cert.certNo, cert.certNo, cert.fullName, d.email, cert.location,
    CERT_TEMPLATE_ID, cert.fileName, 'Issued', emailSent ? 'yes' : 'no', emailError || ''
  ]]);
}

/**
 * Creates a temporary copy of the Slides template, fills the text placeholders,
 * replaces {{QR_CODE}} with a verification QR image, exports it as a PDF, and
 * trashes the temporary Slide. The PDF itself is not saved in Drive; it is only
 * emailed and returned to the browser.
 */
function generateCertificate_(d, submissionNumber) {
  const location = getCertificateLocation_();
  if (!location) {
    throw new Error(
      'Certificate location has not been set. Ask the administrator to set it from ' +
      'the dashboard Certificates page or the spreadsheet menu before participants submit.'
    );
  }
  const certNo = String(submissionNumber);
  const fullName = certificateFullName_(d);
  const safeName = fullName.replace(/[^A-Za-z0-9 ]/g, '').trim().replace(/\s+/g, '_');
  const fileName = certNo + '_' + (safeName || 'Certificate') + '.pdf';
  let tempCopy = null;

  try {
    const template = DriveApp.getFileById(CERT_TEMPLATE_ID);
    tempCopy = template.makeCopy('Certificate temp - ' + certNo + ' - ' + Utilities.getUuid().slice(0, 8));
    const deck = SlidesApp.openById(tempCopy.getId());
    deck.replaceAllText(CERT_PLACEHOLDER_NAME, fullName);
    deck.replaceAllText(CERT_PLACEHOLDER_LOCATION, location);
    deck.replaceAllText(CERT_PLACEHOLDER_NO, certNo);

    const qrBlob = fetchCertificateQr_(certificateVerifyUrl_(certNo));
    const slides = deck.getSlides();
    let placed = 0;
    for (let i = 0; i < slides.length; i++) {
      placed += fillCertificateImagePlaceholders_(
        slides[i], [CERT_PLACEHOLDER_QR, '{{QR}}'], qrBlob
      );
    }
    if (!placed && slides.length) {
      const size = 90; // fallback: bottom-right corner when the template has no QR tag
      slides[0].insertImage(qrBlob, deck.getPageWidth() - size - 24,
        deck.getPageHeight() - size - 24, size, size);
    }
    deck.saveAndClose();

    const pdfBlob = tempCopy.getAs(MimeType.PDF);
    pdfBlob.setName(fileName);
    return {
      certNo: certNo,
      fullName: fullName,
      location: location,
      fileName: fileName,
      pdfBlob: pdfBlob,
      pdfBase64: Utilities.base64Encode(pdfBlob.getBytes())
    };
  } catch (err) {
    throw new Error('Certificate generation failed: ' + (err && err.message ? err.message : String(err)));
  } finally {
    if (tempCopy) {
      try { tempCopy.setTrashed(true); }
      catch (e) { Logger.log('Could not trash temporary certificate slide: ' + e.toString()); }
    }
  }
}

/** Verification URL encoded in the QR code printed on each certificate. */
function certificateVerifyUrl_(certNo) {
  const base = String(CERT_VERIFY_BASE_URL || ScriptApp.getService().getUrl() || '').trim();
  if (!base) throw new Error('Certificate verification URL is not available.');
  return base + (base.indexOf('?') > -1 ? '&' : '?') +
    'verify=' + encodeURIComponent(String(certNo));
}

/** Fetches the QR PNG server-side; failure blocks certificate generation. */
function fetchCertificateQr_(text) {
  const url = 'https://api.qrserver.com/v1/create-qr-code/' +
    '?size=400x400&margin=10&ecc=M&format=png&data=' + encodeURIComponent(String(text));
  let lastErr;
  for (let i = 0; i < 2; i++) {
    try {
      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
      if (res.getResponseCode() === 200) return res.getBlob().setName('qr.png');
      lastErr = 'HTTP ' + res.getResponseCode();
    } catch (err) {
      lastErr = err;
    }
    Utilities.sleep(800);
  }
  throw new Error('QR generation failed: ' + lastErr);
}

/** Replaces a {{QR_CODE}} text box (or tagged image) in place with the QR PNG. */
function fillCertificateImagePlaceholders_(slide, tags, blob) {
  let placed = 0;
  slide.getShapes().forEach(function (shape) {
    let text = '';
    try { text = shape.getText().asString().trim(); } catch (err) { /* not a text shape */ }
    if (tags.indexOf(text) > -1) {
      shape.replaceWithImage(blob);
      placed++;
    }
  });
  slide.getImages().forEach(function (image) {
    const description = String(image.getDescription() || '').trim();
    const title = String(image.getTitle() || '').trim();
    if (tags.indexOf(description) > -1 || tags.indexOf(title) > -1) {
      image.replace(blob);
      placed++;
    }
  });
  return placed;
}

/** Undo the reserved submission number if a submission is blocked by an error. */
function rollbackSubmissionNumber_(submissionNumber) {
  const m = /^CNL-NIMC-(\d{4})-(\d{6})$/.exec(String(submissionNumber || ''));
  if (!m) return;
  const key = 'POST_COUNTER_' + m[1];
  const props = PropertiesService.getDocumentProperties();
  const current = parseInt(props.getProperty(key), 10);
  const used = parseInt(m[2], 10);
  if (!isNaN(current) && current === used) props.setProperty(key, String(Math.max(0, used - 1)));
}

/** Spreadsheet-menu alternative to the dashboard Certificates page. */
function setCertificateLocationMenu_() {
  const ui = SpreadsheetApp.getUi();
  const current = getCertificateLocation_();
  const prompt = ui.prompt(
    'Certificate location',
    'Enter the text to print in {{Location}} on certificates.' +
      (current ? '\n\nCurrent value: ' + current : ''),
    ui.ButtonSet.OK_CANCEL
  );
  if (prompt.getSelectedButton() !== ui.Button.OK) return;
  const value = setCertificateLocation_(prompt.getResponse());
  ui.alert('Certificate location saved: ' + value);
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
    let submissionNumber, timestamp, cert;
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

      // Certificate failure blocks the submission; the reserved number is rolled back.
      try {
        cert = generateCertificate_(d, submissionNumber);
      } catch (err) {
        rollbackSubmissionNumber_(submissionNumber);
        return { success: false, error: err.message || String(err) };
      }

      const fullName = cert.fullName;
      const row = [
        timestamp, submissionNumber, fullName, d.surname, d.firstName, d.otherNames,
        d.staffId, d.phone, d.email, d.sex, d.state
      ];
      d.confidence.forEach(function (x) { row.push(x); });
      for (let i = 1; i <= 20; i++) row.push(d.knowledge['C' + i]);
      for (let i = 1; i <= 9; i++) row.push(d.org[i - 1]);
      for (let i = 1; i <= 8; i++) row.push(d.content[i - 1]);
      for (let i = 1; i <= 8; i++) row.push(d.rp[i - 1]);
      for (let i = 1; i <= 12; i++) row.push(d.sessions[i - 1]);
      for (let i = 1; i <= 5; i++) row.push(d.t.satisfy[i - 1]);
      row.push(d.t.expect, d.t.length, d.t.recommend, d.t.apply);
      row.push(d.comments);
      row.push(s.avgConfidence, s.confidenceScore, s.correct, s.knowledgeScore, s.actCorrect,
               s.orgAvg, s.orgScore, s.contentAvg, s.contentScore, s.rpAvg, s.rpScore,
               s.sessionsAvg, s.sessionsScore, s.satAvg, s.satScore,
               s.recommend, s.npsCategory, s.words, s.commentsScore, s.total);

      try {
        const r = sheet.getLastRow() + 1;
        sheet.getRange(r, 2, 1, 1).setNumberFormat('@');
        sheet.getRange(r, 7, 1, 2).setNumberFormat('@'); // staff ID + phone as text
        sheet.getRange(r, 1, 1, row.length).setValues([row]);
        SpreadsheetApp.flush();
      } catch (err) {
        rollbackSubmissionNumber_(submissionNumber);
        return { success: false, error: 'Could not save your response: ' + (err.message || String(err)) };
      }
    } finally {
      lock.releaseLock();
    }

    let emailSent = false, emailError = null;
    try {
      sendConfirmationEmail_(d, submissionNumber, timestamp, cert);
      emailSent = true;
    } catch (err) {
      emailError = err.toString();
      Logger.log('Email failed: ' + emailError);
    }

    try {
      recordCertificate_(cert, d, timestamp, emailSent, emailError);
    } catch (err) {
      // The response and certificate already succeeded; never fail the participant for the audit row.
      Logger.log('Certificate record failed: ' + err.toString());
    }

    // Scores are intentionally NOT returned to the participant
    return {
      success: true,
      submissionNumber: submissionNumber,
      timestamp: Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm'),
      emailSent: emailSent,
      emailError: emailError,
      certificate: {
        certNo: cert.certNo,
        fullName: cert.fullName,
        location: cert.location,
        fileName: cert.fileName,
        pdfBase64: cert.pdfBase64,
        emailSent: emailSent,
        emailError: emailError
      }
    };
  } catch (error) {
    Logger.log('submitForm error: ' + error.toString());
    return { success: false, error: 'Unexpected error: ' + error.toString() };
  }
}

/* ---------------------------- Email ---------------------------- */

function sendConfirmationEmail_(d, submissionNumber, timestamp, cert) {
  const fullName = cert.fullName;
  const dateStr = Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'dd MMMM yyyy, HH:mm');
  const subject = 'Post-Training Survey Confirmation - ' + submissionNumber;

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

  const s = computeScores_(d); // used only for section AVERAGES, never for points
  const evalLabels = [
    ['Organisation and logistics', s.orgAvg],
    ['Content and structure', s.contentAvg],
    ["Resource person's delivery", s.rpAvg],
    ['Session ratings', s.sessionsAvg],
    ['Satisfaction and outcomes', s.satAvg]
  ];
  let evalRows = '', plainEval = '';
  evalLabels.forEach(function (p) {
    evalRows += row(p[0], p[1].toFixed(2) + ' / 5 average');
    plainEval += p[0] + ': ' + p[1].toFixed(2) + ' / 5 average\n';
  });

  const htmlBody =
    '<div style="font-family:Segoe UI,Tahoma,Arial,sans-serif;max-width:640px;margin:auto;color:#333;line-height:1.5;">' +
    '<div style="background:#e3dfaf;padding:16px;text-align:center;border-radius:10px 10px 0 0;">' +
    '<h2 style="margin:0;color:#094f18;">Enrolment Officers Post-Training Survey</h2>' +
    '<p style="margin:4px 0 0;color:#0e609e;">Submission Confirmation</p></div>' +
    '<div style="padding:18px;border:1px solid #e3dfaf;border-top:none;">' +
    '<p>Dear <strong>' + esc_(fullName) + '</strong>,</p>' +
    '<p>Thank you for completing the Post-Training Survey. We have received your submission.</p>' +
    '<div style="background:#1f541c;color:#fff;padding:12px;border-radius:8px;text-align:center;font-size:18px;font-weight:bold;">' +
    'Submission Number: ' + esc_(submissionNumber) + '</div>' +
    '<p style="text-align:center;color:#666;font-size:13px;">Certificate No: ' + esc_(cert.certNo) +
    '. Your certificate PDF is attached to this email.</p>' +
    '<h3 style="color:#094f18;">Participant Information</h3><table style="width:100%;border-collapse:collapse;">' +
    row('Full Name', fullName) + row('Staff/Enrolment Officer ID', d.staffId) + row('Phone Number', d.phone) +
    row('Email', d.email) + row('Sex', d.sex) + row('State of Posting', d.state) +
    row('Submitted', dateStr) + '</table>' +
    '<h3 style="color:#094f18;">Self-assessed Confidence After Training</h3><table style="width:100%;border-collapse:collapse;">' + confRows + '</table>' +
    '<h3 style="color:#094f18;">Knowledge Check - Your Answers</h3>' +
    '<table style="width:100%;border-collapse:collapse;"><tr>' + ansCells + '</tr></table>' +
    '<h3 style="color:#094f18;">Evaluation Section Averages</h3><table style="width:100%;border-collapse:collapse;">' + evalRows + '</table>' +
    '<h3 style="color:#094f18;">Comments</h3><p style="background:#f9f9f9;padding:10px;border-left:4px solid #31641b;">' +
    esc_(d.comments || '-').replace(/\n/g, '<br>') + '</p>' +
    '<p style="margin-top:24px;">Best regards,<br><strong style="color:#006400;">Capacity Building and Support Team</strong></p></div>' +
    '<div style="background:#1f541c;color:#fff;text-align:center;padding:12px;font-size:12px;border-radius:0 0 10px 10px;">' +
    '&copy; 2026 Capacity Building and Support. All rights reserved.<br>This is an automated message. Please do not reply.</div></div>';

  const plainBody =
    'Enrolment Officers Post-Training Survey - Submission Confirmation\n\n' +
    'Dear ' + fullName + ',\n\nThank you for completing the Post-Training Survey.\n\n' +
    'SUBMISSION NUMBER: ' + submissionNumber + '\n(Please keep this number for your records)\n' +
    'CERTIFICATE NO: ' + cert.certNo + '\n(Your certificate PDF is attached to this email.)\n\n' +
    'PARTICIPANT INFORMATION\nFull Name: ' + fullName + '\nStaff ID: ' + (d.staffId || '-') +
    '\nPhone: ' + d.phone + '\nEmail: ' + d.email + '\nSex: ' + d.sex + '\nState of Posting: ' + d.state +
    '\nSubmitted: ' + dateStr +
    '\n\nCONFIDENCE RATINGS\n' + plainConf + '\nKNOWLEDGE CHECK ANSWERS\n' + plainAns +
    '\n\nEVALUATION SECTION AVERAGES\n' + plainEval +
    '\n\nCOMMENTS\n' + (d.comments || '-') +
    '\n\nBest regards,\nCapacity Building and Support Team\n\n' +
    '(c) 2026 Capacity Building and Support. All rights reserved.\nThis is an automated message. Please do not reply.';

  MailApp.sendEmail({
    to: d.email,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody,
    name: 'CNL - Post-Training Survey',
    attachments: [cert.pdfBlob]
  });
}

/* ---------------------------- Test helper ---------------------------- */

/** Run once from the editor to authorise Sheets + Mail permissions and check the scoring cap. */
function testScoring() {
  const f = {
    surname: 'TEST', firstName: 'Perfect', otherNames: '', staffId: '',
    phone: '08000000000', email: 'perfect.self-test@example.com',
    sex: 'Female', state: 'Lagos',
    confidence: {}, knowledge: {}, org: {}, content: {}, rp: {}, sessions: {},
    t: { T6: 'E', T7: 'B', T8: 10, T9: 'E' },
    comments: 'The training was excellent and I learned a great deal about enrolment and data protection.'
  };
  for (let i = 1; i <= 15; i++) f.confidence['B' + i] = 5;
  Object.keys(ANSWER_KEY).forEach(function (k) { f.knowledge[k] = ANSWER_KEY[k]; });
  for (let i = 1; i <= 9; i++) f.org['O' + i] = 5;
  for (let i = 1; i <= 8; i++) { f.content['D' + i] = 5; f.rp['R' + i] = 5; }
  for (let i = 1; i <= 12; i++) f.sessions['S' + i] = 5;
  for (let i = 1; i <= 5; i++) f.t['T' + i] = 5;

  const v = validate_(f);
  if (v.errors.length) throw new Error('Self-test validation failed: ' + v.errors.join('; '));
  const s = computeScores_(v.data);
  Logger.log(JSON.stringify(s));
  Logger.log('Post-training self-test total = ' + s.total + ' (expected 100).');
  if (s.total !== 100) throw new Error('Self-test failed: expected 100, got ' + s.total);
}

/* ---------------- Dashboard backend (merged) ---------------- */
/**
 * Dashboard backend - access control + role-based statistics for the
 * dashboard section stored in index.html.
 *
 * Roles
 *  - admin           : everything + user management
 *  - organiser       : all statistics, participant-level data, CSV export
 *  - resource_person : anonymous, aggregate, content-focused statistics only
 *                      (no names, contacts, individual scores, state/sex breakdowns,
 *                       or groups smaller than five)
 */

const DASH_ROLES = ['admin', 'organiser', 'resource_person'];
const USER_HEADERS = ['Email', 'Salt', 'Hash', 'Role', 'Active', 'SessionVersion', 'CreatedAt', 'LastLogin', 'Notes'];
const SESSION_TTL_SEC = 6 * 60 * 60;
const MAX_FAILED_LOGINS = 5;
const LOCKOUT_SEC = 15 * 60;
const HASH_ROUNDS = 1000;
const MIN_GROUP_FOR_RESOURCE = 5;
const SESS_PREFIX = 'post_sess_';
const FAIL_PREFIX = 'post_fail_';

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
  dashCreateUser_(EMAIL, PASSWORD, 'admin', 'Post-training dashboard administrator');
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
    const failKey = FAIL_PREFIX + email;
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
    cache.put(SESS_PREFIX + token, JSON.stringify({ email: user.email, role: user.role, ver: user.ver }), SESSION_TTL_SEC);
    dashUsersSheet_().getRange(user.row, 8).setValue(dashStamp_());
    return { success: true, token: token, email: user.email, role: user.role };
  } catch (err) {
    Logger.log('authenticateUser error: ' + err);
    return { success: false, message: 'Sign-in is temporarily unavailable.' };
  }
}

function dashSession_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get(SESS_PREFIX + token);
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
  if (token) CacheService.getScriptCache().remove(SESS_PREFIX + token);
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
  CacheService.getScriptCache().remove(FAIL_PREFIX + u.email);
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

/* ======================== CERTIFICATE ADMIN ======================== */

/** Admin-only: current certificate location, template id and issuance records. */
function getCertificateAdminData(token) {
  const a = dashAuth_(token, ['admin']);
  if (a.error) return a.error;
  return {
    success: true,
    location: getCertificateLocation_(),
    templateId: CERT_TEMPLATE_ID,
    records: readCertificateRecords_()
  };
}

/** Admin-only: sets the {{Location}} text without editing the Google Slide. */
function setCertificateLocation(token, location) {
  const a = dashAuth_(token, ['admin']);
  if (a.error) return a.error;
  try {
    const value = setCertificateLocation_(location);
    return { success: true, message: 'Certificate location saved.', location: value };
  } catch (err) {
    return { success: false, message: err.message || String(err) };
  }
}

function addUser(token, p) {
  const a = dashAuth_(token, ['admin']);
  if (a.error) return a.error;
  try {
    p = p || {};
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
  CacheService.getScriptCache().remove(FAIL_PREFIX + u.email);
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

function dashNum_(v) { const n = parseFloat(v); return isNaN(n) ? 0 : n; }

function dashRatings_(get, prefix, count) {
  const out = [];
  for (let i = 1; i <= count; i++) {
    const v = parseInt(get(prefix + i), 10);
    out.push(v >= 1 && v <= 5 ? v : 0);
  }
  return out;
}

function dashLoadRows_() {
  const sheet = getSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const vals = sheet.getRange(1, 1, last, sheet.getLastColumn()).getValues();
  const idx = {};
  vals[0].forEach(function (h, i) { idx[String(h).trim()] = i; });
  const tz = Session.getScriptTimeZone();
  const rows = [];

  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const g = function (name) { const k = idx[name]; return k === undefined ? '' : r[k]; };
    if (!g('Submission Number')) continue;

    const conf = dashRatings_(g, 'B', 15);
    const validConf = conf.filter(function (x) { return x > 0; });
    const know = {};
    for (let c = 1; c <= 20; c++) know['C' + c] = String(g('C' + c)).trim().toUpperCase();

    const t = {
      satisfy: dashRatings_(g, 'T', 5),
      expect: String(g('T6') || '').trim().toUpperCase(),
      length: String(g('T7') || '').trim().toUpperCase(),
      recommend: parseInt(g('T8'), 10) || 0,
      apply: String(g('T9') || '').trim().toUpperCase()
    };
    if (t.expect.length !== 1) t.expect = 'C';
    if (LENGTH_OPTIONS.indexOf(t.length) < 0) t.length = 'B';
    if (APPLY_OPTIONS.indexOf(t.apply) < 0) t.apply = 'C';

    const ts = g('Timestamp');
    rows.push({
      id: String(g('Submission Number')),
      name: String(g('Full Name')),
      staffId: String(g('Staff/Enrolment Officer ID')),
      phone: String(g('Phone Number')),
      email: String(g('Email Address')).trim().toLowerCase(),
      sex: String(g('Sex')), state: String(g('State of Posting')),
      conf: conf,
      avgConf: validConf.length ? validConf.reduce(function (s, x) { return s + x; }, 0) / validConf.length : 0,
      know: know,
      comments: String(g('Comments')).trim(),
      org: dashRatings_(g, 'O', 9),
      content: dashRatings_(g, 'D', 8),
      rp: dashRatings_(g, 'R', 8),
      sessions: dashRatings_(g, 'S', 12),
      tWeights: tWeights_(t),
      correct: dashNum_(g('Knowledge Correct (/20)')),
      actCorrect: dashNum_(g('Act Questions Correct C11-C20 (/10)')),
      confScore: dashNum_(g('Confidence Score (/15)')),
      knowScore: dashNum_(g('Knowledge Score (/60)')),
      orgScore: dashNum_(g('Org Score (/4)')),
      contentScore: dashNum_(g('Content Score (/4)')),
      rpScore: dashNum_(g('Resource Person Score (/4)')),
      sessionsScore: dashNum_(g('Sessions Score (/4)')),
      satScore: dashNum_(g('Satisfaction Score (/4)')),
      recommend: parseInt(g('Recommend (0-10)'), 10) || 0,
      npsCategory: String(g('NPS Category') || npsCategory_(parseInt(g('Recommend (0-10)'), 10) || 0)).toLowerCase(),
      words: dashNum_(g('Comment Word Count')),
      commentScore: dashNum_(g('Comments Score (/5)')),
      total: dashNum_(g('TOTAL SCORE (/100)')),
      date: ts instanceof Date ? Utilities.formatDate(ts, tz, 'yyyy-MM-dd') : String(ts).slice(0, 10)
    });
  }
  return rows;
}

/** Locates the pre-training response tab in the same spreadsheet (never Responses_Post). */
function getPreSheet_() {
  const ss = getResponseSpreadsheet_();
  const named = ss.getSheetByName(PRE_SHEET_NAME);
  const hasPreHeaders = function (sh) {
    if (!sh || sh.getLastRow() < 1) return false;
    const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
      .map(function (v) { return String(v == null ? '' : v).trim(); });
    return h.indexOf('Email Address') >= 0 && h.indexOf('Knowledge Score (/60)') >= 0 &&
           h.indexOf('Submission Number') >= 0;
  };
  if (named && hasPreHeaders(named)) return named;
  const others = ss.getSheets().filter(function (sh) {
    return sh.getName() !== RESPONSE_SHEET_NAME && sh.getName() !== USERS_SHEET_NAME && hasPreHeaders(sh);
  });
  return others[0] || null;
}

/** Email -> pre-training {knowledge, confidence, act} snapshots for learning gain. */
function dashPreSnapshots_() {
  const sh = getPreSheet_();
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const idx = {};
  vals[0].forEach(function (h, i) { idx[String(h).trim()] = i; });
  const g = function (r, name) { const k = idx[name]; return k === undefined ? '' : r[k]; };
  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    const email = String(g(r, 'Email Address')).trim().toLowerCase();
    if (!email) continue;
    let conf = dashNum_(g(r, 'Avg Confidence (1-5)'));
    if (!conf) {
      const cv = [];
      for (let b = 1; b <= 15; b++) {
        const v = parseInt(g(r, 'B' + b), 10);
        if (v >= 1 && v <= 5) cv.push(v);
      }
      if (cv.length) conf = cv.reduce(function (s, x) { return s + x; }, 0) / cv.length;
    }
    out[email] = {
      knowledge: dashNum_(g(r, 'Knowledge Score (/60)')),
      confidence: conf,
      act: dashNum_(g(r, 'Act Questions Correct C11-C20 (/10)'))
    };
  }
  return out;
}

const DASH_STOPWORDS = ('the and for that this with from have has had not are was were will would could should about into onto our your you they them their there then than but all any can may more most some such very also been being its it\'s when what which who whom whose how why where while during after before over under again further once here both each few other own same too just only per via etc get got use used using want wants need needs needed hope gain learning learnt training trainings train enrolment enrolments enrolling enrol enrollment clients client officers officer nimc please like make made take taking really much many well able within without also because since session sessions resource person people good very thank thanks').split(' ');

function dashCount_(rows, fn) {
  const m = {};
  rows.forEach(function (r) { const k = fn(r) || 'Not stated'; m[k] = (m[k] || 0) + 1; });
  return Object.keys(m).map(function (k) { return { label: k, count: m[k] }; })
    .sort(function (a, b) { return b.count - a.count || a.label.localeCompare(b.label); });
}

function dashWithGain_(rows, preMap) {
  const r2 = function (x) { return Math.round(x * 100) / 100; };
  return rows.map(function (r) {
    const o = {};
    Object.keys(r).forEach(function (k) { o[k] = r[k]; });
    const pre = preMap[r.email];
    o.hasPre = !!pre;
    o.preKnowledge = pre ? pre.knowledge : null;
    o.preConfidence = pre ? r2(pre.confidence) : null;
    o.preAct = pre ? pre.act : null;
    o.gain = pre ? r2(r.knowScore - pre.knowledge) : null;
    o.confGain = pre ? r2(r.avgConf - pre.confidence) : null;
    o.actGain = pre ? r2(r.actCorrect - pre.act) : null;
    return o;
  });
}

function dashGroupStats_(rows, fn) {
  const m = {};
  rows.forEach(function (r) {
    const k = fn(r) || 'Not stated';
    if (!m[k]) m[k] = { n: 0, total: 0, correct: 0, conf: 0, gain: 0, matched: 0 };
    m[k].n++; m[k].total += r.total; m[k].correct += r.correct; m[k].conf += r.avgConf;
    if (r.hasPre) { m[k].gain += r.gain; m[k].matched++; }
  });
  const r2 = function (x) { return Math.round(x * 100) / 100; };
  return Object.keys(m).map(function (k) {
    const o = m[k];
    return {
      label: k, n: o.n, avgCorrect: r2(o.correct / o.n), avgConfidence: r2(o.conf / o.n),
      avgTotal: r2(o.total / o.n), avgGain: o.matched ? r2(o.gain / o.matched) : 0, matched: o.matched
    };
  }).sort(function (a, b) { return b.n - a.n; });
}

function dashAggregate_(rows, isOrg) {
  const n = rows.length;
  const r1 = function (x) { return Math.round(x * 10) / 10; };
  const r2 = function (x) { return Math.round(x * 100) / 100; };
  const avg = function (arr) { return arr.length ? arr.reduce(function (s, x) { return s + x; }, 0) / arr.length : 0; };

  // ---- Knowledge: per-question analysis (answer key is never sent to the browser) ----
  const questions = Object.keys(ANSWER_KEY).map(function (id) {
    const counts = { A: 0, B: 0, C: 0, D: 0 };
    let answered = 0, correctCount = 0;
    rows.forEach(function (r) {
      const a = r.know[id];
      if (counts[a] !== undefined) { counts[a]++; answered++; }
      if (a === ANSWER_KEY[id]) correctCount++;
    });
    const key = ANSWER_KEY[id];
    let topOption = '', topWrong = '', wm = 0, om = -1;
    ['A', 'B', 'C', 'D'].forEach(function (l) {
      if (counts[l] > om) { om = counts[l]; topOption = l; }
      if (l !== key && counts[l] > wm) { wm = counts[l]; topWrong = l; }
    });
    return {
      id: id, counts: counts, answered: answered,
      correctPct: answered ? r1(correctCount / answered * 100) : 0,
      topOption: topOption, topOptionCount: om,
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

  // ---- Evaluation section averages / scores ----
  const evalDefs = [
    ['org', 'Organisation and logistics', 9],
    ['content', 'Content and structure', 8],
    ['rp', "Resource person's delivery", 8],
    ['sessions', 'Session ratings', 12],
    ['satisfaction', 'Satisfaction and outcomes', 9]
  ];
  const evalSectionArrays = {
    org: ORG_ITEMS, content: CONTENT_ITEMS, rp: RP_ITEMS, sessions: SESSION_ITEMS,
    satisfaction: SATISFACTION_ITEMS
  };
  const evalSections = evalDefs.map(function (p) {
    const scoreKey = p[0] === 'satisfaction' ? 'satScore' : p[0] + 'Score';
    const values = p[0] === 'satisfaction'
      ? rows.map(function (r) { return avg(r.tWeights); })
      : rows.map(function (r) { const list = r[p[0]]; return avg(list.filter(function (x) { return x > 0; })); });
    const itemLabels = evalSectionArrays[p[0]];
    const itemAvgs = itemLabels.map(function (label, j) {
      const vals = p[0] === 'satisfaction'
        ? rows.map(function (r) { return r.tWeights[j]; })
        : rows.map(function (r) { const v = r[p[0]][j]; return v > 0 ? v : 0; }).filter(function (v) { return v > 0; });
      return { id: (p[0] === 'org' ? 'O' : p[0] === 'content' ? 'D' : p[0] === 'rp' ? 'R' : p[0] === 'sessions' ? 'S' : 'T') + (j + 1), label: label, avg: r2(avg(vals)) };
    });
    return {
      id: p[0], label: p[1], items: p[2], max: MAX_EVAL,
      avgRating: r2(avg(values)), avgScore: r2(avg(rows.map(function (r) { return r[scoreKey]; }))),
      itemAvgs: itemAvgs
    };
  });

  // ---- NPS ----
  const nps = {
    promoter: rows.filter(function (r) { return r.npsCategory === 'promoter'; }).length,
    passive: rows.filter(function (r) { return r.npsCategory === 'passive'; }).length,
    detractor: rows.filter(function (r) { return r.npsCategory === 'detractor'; }).length
  };
  nps.score = r1((n.promoter - n.detractor) / Math.max(1, n) * 100);
  const recommendBins = [];
  for (let k = 0; k <= 10; k++) {
    recommendBins.push({ label: String(k), count: rows.filter(function (r) { return r.recommend === k; }).length });
  }

  // ---- Learning gain (email matched to the pre-training tab) ----
  const matched = rows.filter(function (r) { return r.hasPre; });
  const learning = {
    matched: matched.length,
    matchPct: r1(matched.length / Math.max(1, n) * 100),
    avgPreKnowledge: r2(avg(matched.map(function (r) { return r.preKnowledge; }))),
    avgPostKnowledge: r2(avg(matched.map(function (r) { return r.knowScore; }))),
    avgKnowledgeGain: r2(avg(matched.map(function (r) { return r.gain; }))),
    avgPreAct: r2(avg(matched.map(function (r) { return r.preAct; }))),
    avgPostAct: r2(avg(matched.map(function (r) { return r.actCorrect; }))),
    avgPreConfidence: r2(avg(matched.map(function (r) { return r.preConfidence; }))),
    avgPostConfidence: r2(avg(matched.map(function (r) { return r.avgConf; }))),
    avgActGain: r2(avg(matched.map(function (r) { return r.actGain; }))),
    avgConfidenceGain: r2(avg(matched.map(function (r) { return r.confGain; }))),
    improved: matched.filter(function (r) { return r.gain > 0; }).length,
    unchanged: matched.filter(function (r) { return r.gain === 0; }).length,
    declined: matched.filter(function (r) { return r.gain < 0; }).length
  };
  const gainBins = [];
  [-20, -15, -10, -5, 0, 5, 10, 15, 20].forEach(function (lo, i, arr) {
    const hi = i + 1 < arr.length ? arr[i + 1] : 61;
    gainBins.push({
      label: lo + (i + 1 < arr.length ? ' to ' + (hi - 1) : '+'),
      count: matched.filter(function (r) { return r.gain >= lo && (i + 1 === arr.length || r.gain < hi); }).length
    });
  });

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
      avgKnowledgeGain: learning.avgKnowledgeGain,
      learningGainMatchPct: learning.matchPct,
      nps: nps.score,
      commentParticipationPct: n ? r1((n - blank) / n * 100) : 0,
      avgCommentWords: (n - blank) ? r1(wordsSum / (n - blank)) : 0
    },
    questions: questions,
    confidence: confidence,
    evalSections: evalSections,
    nps: nps,
    recommendBins: recommendBins,
    learning: learning,
    gainBins: gainBins,
    comments: { blank: blank, wordFreq: wordFreq, list: commentList }
  };

  // ---- Organiser / admin only (no state or sex breakdowns for resource persons) ----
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
    out.kpis.avgEvalScore = r1(avg(rows.map(function (r) { return r.orgScore + r.contentScore + r.rpScore + r.sessionsScore + r.satScore; })));
    out.kpis.maxTotal = n ? Math.max.apply(null, rows.map(function (r) { return r.total; })) : 0;
    out.kpis.minTotal = n ? Math.min.apply(null, rows.map(function (r) { return r.total; })) : 0;
    out.kpis.avgCommentScore = r1(avg(rows.map(function (r) { return r.commentScore; })));
    out.demographics = {
      sex: dashCount_(rows, function (r) { return r.sex; }),
      state: dashCount_(rows, function (r) { return r.state; })
    };
    out.groups = {
      state: dashGroupStats_(rows, function (r) { return r.state; }),
      sex: dashGroupStats_(rows, function (r) { return r.sex; })
    };
    out.histograms = { total: totalBins, knowledge: knowBins, confidence: confBins };
    out.timeline = Object.keys(timeline).sort().map(function (d) { return { date: d, count: timeline[d] }; });
    out.scatter = rows.filter(function (r) { return r.avgConf >= 1; }).map(function (r) {
      return { x: r2(r.avgConf), y: r.correct };
    });
  }
  return out;
}

function getDashboardData(token, filters) {
  const a = dashAuth_(token, ['admin', 'organiser', 'resource_person']);
  if (a.error) return a.error;
  try {
    const role = a.session.role;
    const isOrg = role !== 'resource_person';
    const all = dashWithGain_(dashLoadRows_(), dashPreSnapshots_());
    filters = filters || {};

    const uniq = function (fn) {
      const s = {}; all.forEach(function (r) { const v = fn(r); if (v) s[v] = true; });
      return Object.keys(s).sort();
    };
    const filterOptions = isOrg ? { state: uniq(function (r) { return r.state; }) } : {};

    const rows = all.filter(function (r) {
      // Resource persons cannot filter by state (no state breakdowns for them).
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
          id: r.id, name: r.name, state: r.state, sex: r.sex,
          avgConf: Math.round(r.avgConf * 100) / 100, correct: r.correct,
          knowScore: r.knowScore, confScore: r.confScore,
          preKnowledge: r.preKnowledge, gain: r.gain, confGain: r.confGain,
          orgScore: r.orgScore, contentScore: r.contentScore, rpScore: r.rpScore,
          sessionsScore: r.sessionsScore, satScore: r.satScore,
          recommend: r.recommend, npsCategory: r.npsCategory,
          commentScore: r.commentScore, total: r.total, date: r.date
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
  const rows = dashWithGain_(dashLoadRows_(), dashPreSnapshots_());
  const head = ['Submission Number', 'Full Name', 'Staff ID', 'Phone', 'Email', 'Sex', 'State',
    'Avg Confidence (1-5)', 'Confidence Score (/15)', 'Knowledge Correct (/20)', 'Knowledge Score (/60)',
    'Act Correct (/10)', 'Org Score (/4)', 'Content Score (/4)', 'Resource Person Score (/4)',
    'Sessions Score (/4)', 'Satisfaction Score (/4)', 'Recommend (0-10)', 'NPS Category',
    'Comment Words', 'Comments Score (/5)', 'TOTAL (/100)',
    'Pre Knowledge (/60)', 'Learning Gain (/60)', 'Pre Confidence (1-5)', 'Confidence Gain (1-5)', 'Date'];
  const lines = [head.map(dashCsvCell_).join(',')];
  rows.forEach(function (r) {
    lines.push([r.id, r.name, r.staffId, r.phone, r.email, r.sex, r.state,
      Math.round(r.avgConf * 100) / 100, r.confScore, r.correct, r.knowScore, r.actCorrect,
      r.orgScore, r.contentScore, r.rpScore, r.sessionsScore, r.satScore,
      r.recommend, r.npsCategory, r.words, r.commentScore, r.total,
      r.preKnowledge === null ? '' : r.preKnowledge, r.gain === null ? '' : r.gain,
      r.preConfidence === null ? '' : r.preConfidence, r.confGain === null ? '' : r.confGain,
      r.date].map(dashCsvCell_).join(','));
  });
  return { success: true, csv: lines.join('\r\n') };
}
