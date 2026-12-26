// Quiz sets are discovered automatically from the spreadsheet's tabs — add a
// new tab and it appears in the app with no code changes required. Everything
// except these reserved sheets is treated as a quiz set.
const RESERVED_SHEETS = ['Members', 'Quiz Results', 'Contact Us', 'Email', 'Mistake Reports', 'Topic Suggestions'];

// Non-quiz utility/admin tabs that have accumulated in the spreadsheet (a
// pivot table, a roster, duplicated backup copies, etc.) — excluded by name
// so they're never scanned at all, not even the cheap header check.
const IGNORED_SHEETS = [
  'MCN 2 - P1', 'Register', 'Pivot Table 1', 'Results', 'Radi', 'Copy of Radi', 'Copy of Med Surg - '
];

// Where registration/Contact Us notifications are sent — read from column A
// of the "Email" sheet (one address per row; a header row like "Email" is
// automatically skipped since it doesn't contain an "@"). Falls back to a
// hardcoded address if that sheet is missing or empty, so notifications
// don't silently stop if the sheet gets renamed or cleared by mistake.
function getNotifyEmails_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Email');
  if (sheet) {
    const values = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), 1).getValues();
    const emails = values
      .map(function (row) { return String(row[0] || '').trim(); })
      .filter(function (v) { return v.indexOf('@') !== -1; });
    if (emails.length > 0) return emails.join(',');
  }
  return 'raymerkado@gmail.com';
}

// A tab named "Prefix - Topic" (e.g. "MCN - Sensory") is auto-split into a
// category ("Prefix") and a short label ("Topic"). Only these categories
// are ever shown — a sheet whose prefix isn't recognized here doesn't appear
// on the dashboard at all (see resolveCategory_), rather than spawning its
// own new category tile.
const CATEGORY_PREFIX_MAP = {
  'MCN': 'MCN - Maternal & Child',
  'Basic': 'Medical Surgical Nursing',
  'Med Surg': 'Medical Surgical Nursing',
  'Pediatric': 'Pediatric',
  'Psychiatric': 'Psychiatric Nursing',
  'PDA': 'Prioritization, Delegation and Assignment',
  'Comprehensive': 'Comprehensive',
  'Fundamentals': 'Fundamentals in Nursing',
  'Pharmacology': 'Pharmacologic Nursing'
};
// Display order for the allowed categories.
const CATEGORY_ORDER = ['MCN - Maternal & Child', 'Medical Surgical Nursing', 'Pediatric', 'Psychiatric Nursing', 'Prioritization, Delegation and Assignment', 'Comprehensive', 'Fundamentals in Nursing', 'Pharmacologic Nursing'];

function splitSheetName_(name) {
  const idx = name.indexOf(' - ');
  if (idx === -1) return { prefix: name.trim(), topic: name.trim() };
  return { prefix: name.slice(0, idx).trim(), topic: name.slice(idx + 3).trim() };
}

// Returns the display category for a sheet-name prefix, or null if it isn't
// one of the recognized categories — callers should exclude that sheet
// entirely rather than showing it under a stray/unexpected category.
function resolveCategory_(prefix) {
  return CATEGORY_PREFIX_MAP[prefix] || null;
}

// Every spreadsheet tab except the reserved ones is a candidate quiz set.
// Tabs that don't actually contain gradable questions (wrong column layout,
// empty, a scratch/notes tab, etc.) are filtered out later by getTestList()
// once their question count comes back as zero.
function getQuestionSheetNames_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()
    .map(function (s) { return s.getName(); })
    .filter(function (name) {
      return RESERVED_SHEETS.indexOf(name) === -1 && IGNORED_SHEETS.indexOf(name) === -1;
    });
}

// Student IDs allowed to view the class results summary.
const ADMIN_IDS = ['906223'];

function isAdminId_(id) {
  return ADMIN_IDS.indexOf(String(id || '').trim()) !== -1;
}

// ---------- Admin session ----------
// Admin actions must prove who's asking. Knowing an admin's ID is not
// enough (IDs aren't secret), so authenticate() hands a logged-in admin a
// random session token and every admin function requires it. Tokens live
// in CacheService, refresh on use, and expire after 6 hours of inactivity.
const ADMIN_TOKEN_TTL_SECONDS = 21600;

function adminTokenKey_(token) {
  return 'admintoken_' + token;
}

function issueAdminToken_(adminId) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put(adminTokenKey_(token), String(adminId), ADMIN_TOKEN_TTL_SECONDS);
  return token;
}

function requireAdmin_(token) {
  const t = String(token || '').trim();
  if (!t) throw new Error('Not authorized');
  const cache = CacheService.getScriptCache();
  const id = cache.get(adminTokenKey_(t));
  if (!id || !isAdminId_(id)) {
    throw new Error('Your admin session has expired. Please log out and log in again.');
  }
  cache.put(adminTokenKey_(t), id, ADMIN_TOKEN_TTL_SECONDS);
  return id;
}

function adminLogout(token) {
  const t = String(token || '').trim();
  if (t) CacheService.getScriptCache().remove(adminTokenKey_(t));
  return { ok: true };
}

// Serializes sheet writes so two admin actions (or an admin action and a
// new registration) can't interleave and clobber each other's rows.
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// Quiz lists are cached for a few minutes; call after any change to a quiz
// tab so students see edits right away instead of after the cache expires.
function invalidateQuizCaches_() {
  const keys = ['testList', 'categorySummary'];
  Object.keys(CATEGORY_PREFIX_MAP).forEach(function (prefix) {
    keys.push('categoryTests_' + CATEGORY_PREFIX_MAP[prefix]);
  });
  CacheService.getScriptCache().removeAll(keys);
}

// ---------- Password storage ----------
// The Members sheet holds a scrambled form of each password, never the
// password itself: "h1$<salt>$<hash>". The hash is keyed with a secret kept
// in Script Properties, so the sheet on its own can't be used to work the
// passwords out. If that secret is ever lost (for example the script is
// copied to a new project), members set new passwords with "Forgot
// password?". A plain password typed into the sheet by hand still works and
// is scrambled the next time that member logs in.
const HASH_FORMAT_ = /^h1\$[0-9a-f]{32}\$[A-Za-z0-9+\/]{43}=$/;
const HASH_ROUNDS_ = 50;

function secret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('AUTH_SECRET');
  if (secret) return secret;
  return withLock_(function () {
    let s = props.getProperty('AUTH_SECRET');
    if (!s) {
      s = Utilities.getUuid() + Utilities.getUuid();
      props.setProperty('AUTH_SECRET', s);
    }
    return s;
  });
}

function sign_(text, secret) {
  return Utilities.base64Encode(Utilities.computeHmacSha256Signature(text, secret));
}

function hashPassword_(password, salt) {
  const secret = secret_();
  const useSalt = salt || Utilities.getUuid().replace(/-/g, '');
  let h = sign_(useSalt + '\n' + password, secret);
  for (let i = 1; i < HASH_ROUNDS_; i++) h = sign_(useSalt + '\n' + h, secret);
  return 'h1$' + useSalt + '$' + h;
}

function passwordMatches_(stored, typed) {
  if (!typed) return false;
  if (HASH_FORMAT_.test(stored)) return hashPassword_(typed, stored.split('$')[1]) === stored;
  return stored === typed;
}

// One-time scramble of the passwords already in the sheet. Runs from the
// first logins after this was added, stops itself after 20 seconds so no
// login hangs, and carries on at the next one until every row is done.
function scrambleStoredPasswords_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('PASSWORDS_SCRAMBLED') === 'yes') return;
  secret_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return; // someone else is doing it
  try {
    const sheet = getSheet_('Members');
    const count = sheet.getLastRow() - 1;
    if (count < 1) return;
    const range = sheet.getRange(2, 3, count, 1);
    const values = range.getValues();
    const started = Date.now();
    let finished = true;
    for (let i = 0; i < values.length; i++) {
      const pw = String(values[i][0] || '').trim();
      if (!pw || HASH_FORMAT_.test(pw)) continue;
      if (Date.now() - started > 20000) { finished = false; break; }
      const hashed = hashPassword_(pw);
      if (!passwordMatches_(hashed, pw)) throw new Error('Password scrambling check failed.');
      values[i][0] = hashed;
    }
    range.setNumberFormat('@');
    range.setValues(values);
    if (finished) props.setProperty('PASSWORDS_SCRAMBLED', 'yes');
  } finally {
    lock.releaseLock();
  }
}

// ---------- Member session ----------
// An email address isn't proof of who someone is, so authenticate() hands
// back a signed pass and the functions that serve questions or record scores
// require it. It carries the email and an expiry time and can't be altered
// without the secret. Nothing is stored, so it can't be evicted early.
const SESSION_HOURS_ = 12;
const SESSION_EXPIRED_ = 'Your session has ended. Please log in again.';

function issueSession_(email) {
  const body = Utilities.base64EncodeWebSafe(
    JSON.stringify({ e: String(email).trim().toLowerCase(), x: Date.now() + SESSION_HOURS_ * 3600000 }),
    Utilities.Charset.UTF_8);
  return body + '.' + sign_('session\n' + body, secret_());
}

// Signature and expiry only (no sheet read): returns the lower-case email.
function sessionEmail_(token) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2 || sign_('session\n' + parts[0], secret_()) !== parts[1]) throw new Error(SESSION_EXPIRED_);
  const data = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
  if (!(data.x > Date.now())) throw new Error(SESSION_EXPIRED_);
  return data.e;
}

// Also checks the account still exists and hasn't been suspended.
function requireMember_(token) {
  const email = sessionEmail_(token);
  const data = getSheet_('Members').getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][0] || '').trim();
    if (id.toLowerCase() !== email) continue;
    const status = String(data[i][5] || '').trim().toLowerCase();
    if (status && status !== 'approved') break;
    return { id: id, name: String(data[i][1] || '').trim() };
  }
  throw new Error(SESSION_EXPIRED_);
}

// ---------- Online presence ----------
// Simple polling-based "who's online" count: the frontend calls heartbeat()
// every ~25s while logged in, and each call both refreshes the caller's own
// presence and returns the current count. Everyone's last-seen timestamps
// live in one CacheService entry (there's no way to enumerate cache keys
// otherwise), pruning anyone not heard from in a while on every write.
const PRESENCE_CACHE_KEY = 'onlinePresence';
const PRESENCE_STALE_MS = 60000; // no heartbeat in this long = considered offline
const PRESENCE_CACHE_TTL_SECONDS = 120;

function heartbeat(token) {
  const studentId = sessionEmail_(token);
  const cache = CacheService.getScriptCache();
  const raw = cache.get(PRESENCE_CACHE_KEY);
  const presence = raw ? JSON.parse(raw) : {};
  const now = Date.now();

  if (studentId) {
    presence[String(studentId).trim().toLowerCase()] = now;
  }
  Object.keys(presence).forEach(function (id) {
    if (now - presence[id] > PRESENCE_STALE_MS) delete presence[id];
  });

  cache.put(PRESENCE_CACHE_KEY, JSON.stringify(presence), PRESENCE_CACHE_TTL_SECONDS);
  return { ok: true, onlineCount: Object.keys(presence).length };
}

function doGet(e) {
  // ?action=<fnName>&args=<JSON array> switches this into a plain JSON API,
  // used by the standalone frontend hosted on GitHub Pages (which can't use
  // google.script.run since it's not served by HtmlService). No action param
  // means a normal visit, so the built-in HTML app still works as before.
  if (e && e.parameter && e.parameter.action) {
    return handleApiRequest_(e.parameter.action, e.parameter.args);
  }
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
        .setTitle('Passyoulike')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Same API for requests too big for a web address (photo uploads): the body is
// JSON text, { action, args }.
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents) || {}; } catch (err) { /* falls through to "Unknown action" */ }
  return handleApiRequest_(body.action, JSON.stringify(body.args || []));
}

// Functions callable through the ?action= JSON API. Deliberately a fixed
// allowlist rather than global-function lookup, so no other server function
// becomes reachable just by naming it in a URL.
// ---------- Admin: email updates ----------
// One message to many members, each sent separately so nobody sees anyone
// else's address. Google caps how many emails an account may send per day, so
// every send is noted in the "Email Log" tab: pressing send again with the
// same subject and message only reaches people who haven't had it yet.
const EMAIL_LOG_SHEET_ = 'Email Log';
const EMAIL_LOG_HEADERS_ = ['Sent', 'Campaign', 'Subject', 'Email'];
const BLAST_AUDIENCES_ = ['all', 'active', 'expired'];
const BLAST_TIME_LIMIT_MS_ = 270000; // Apps Script stops a run at 6 minutes

// Approved members with a real email address. A "no" in column I of the
// Members sheet leaves that person out of updates.
function blastRecipients_(audience) {
  const data = getSheet_('Members').getDataRange().getValues();
  const seen = {};
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const email = String(row[0] || '').trim();
    const key = email.toLowerCase();
    if (!/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email) || /@example\.com$/.test(key) || seen[key]) continue;
    const status = String(row[5] || '').trim().toLowerCase();
    if (status && status !== 'approved') continue;
    if (String(row[8] || '').trim().toLowerCase() === 'no') continue;
    const expired = trialInfoFromRow_(row).trialExpired;
    if (audience === 'active' && expired) continue;
    if (audience === 'expired' && !expired) continue;
    seen[key] = true;
    out.push({ email: email, name: String(row[1] || '').trim() });
  }
  return out;
}

function adminEmailInfo(adminToken) {
  requireAdmin_(adminToken);
  const counts = {};
  BLAST_AUDIENCES_.forEach(function (a) { counts[a] = blastRecipients_(a).length; });
  return { counts: counts, remainingToday: MailApp.getRemainingDailyQuota() };
}

// fields: subject, message, audience, test (true = only to the admin's own address).
function adminSendEmailBlast(adminToken, fields) {
  requireAdmin_(adminToken);
  const f = fields || {};
  const subject = String(f.subject || '').replace(/[\r\n]+/g, ' ').trim();
  const message = String(f.message || '').trim();
  const audience = String(f.audience || 'all');
  if (!subject) throw new Error('Please enter a subject.');
  if (!message) throw new Error('Please write a message.');
  if (subject.length > 150) throw new Error('The subject is too long (150 characters at most).');
  if (message.length > 5000) throw new Error('The message is too long (5,000 characters at most).');
  if (BLAST_AUDIENCES_.indexOf(audience) === -1) throw new Error('Choose who to send to.');

  const replyTo = getNotifyEmails_();
  const mailTo = function (to, name) {
    MailApp.sendEmail({
      to: to,
      replyTo: replyTo,
      name: 'Passyoulike',
      subject: subject,
      body: 'Hi ' + (name || 'there') + ',\n\n' + message +
        '\n\n--\nYou are receiving this because you have a Passyoulike account. ' +
        'To stop these updates, reply with the word STOP.'
    });
  };

  if (f.test) {
    mailTo(replyTo, 'there');
    return { test: true, to: replyTo };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw new Error('An email is already being sent. Please wait for it to finish.');
  try {
    const campaign = Utilities.base64Encode(Utilities.computeHmacSha256Signature(subject + '\n' + message, 'blast'));
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let log = ss.getSheetByName(EMAIL_LOG_SHEET_);
    if (!log) {
      log = ss.insertSheet(EMAIL_LOG_SHEET_, ss.getSheets().length);
      log.appendRow(EMAIL_LOG_HEADERS_);
    }
    const sentBefore = {};
    log.getDataRange().getValues().forEach(function (row) {
      if (row[1] === campaign) sentBefore[String(row[3]).toLowerCase()] = true;
    });

    const all = blastRecipients_(audience);
    const todo = all.filter(function (p) { return !sentBefore[p.email.toLowerCase()]; });
    let quota = MailApp.getRemainingDailyQuota();
    const started = Date.now();
    let sent = 0;
    let failed = 0;
    let waiting = 0;
    todo.forEach(function (p) {
      if (quota < 1 || Date.now() - started > BLAST_TIME_LIMIT_MS_) { waiting++; return; }
      try {
        mailTo(p.email, p.name);
      } catch (err) {
        console.error('Update email failed: ' + err);
        failed++;
        return;
      }
      // Noted straight away, so an interrupted run never emails anyone twice.
      log.appendRow([new Date(), campaign, plainText_(subject), p.email]);
      quota--;
      sent++;
    });
    return { sent: sent, failed: failed, waiting: waiting, alreadySent: all.length - todo.length };
  } finally {
    lock.releaseLock();
  }
}

const API_FUNCTIONS_ = {
  authenticate: authenticate,
  registerMember: registerMember,
  getTestListForStudent: getTestListForStudent,
  getCategorySummary: getCategorySummary,
  getTestsForCategory: getTestsForCategory,
  getQuestionSet: getQuestionSet,
  getTestThumbs: getTestThumbs,
  getTestPhotos: getTestPhotos,
  getTestPhoto: getTestPhoto,
  getRationaleFile: getRationaleFile,
  submitMistakeReport: submitMistakeReport,
  submitTopicSuggestion: submitTopicSuggestion,
  saveResult: saveResult,
  getResultsSummary: getResultsSummary,
  getMaintenanceStatus: getMaintenanceStatus,
  setMaintenanceMode: setMaintenanceMode,
  requestPasswordReset: requestPasswordReset,
  resetPasswordWithCode: resetPasswordWithCode,
  submitContactRequest: submitContactRequest,
  heartbeat: heartbeat,
  // Admin panel (every one of these requires a valid admin session token)
  adminLogout: adminLogout,
  adminListMembers: adminListMembers,
  adminSaveMember: adminSaveMember,
  adminDeleteMember: adminDeleteMember,
  adminAddMember: adminAddMember,
  adminListTopics: adminListTopics,
  adminGetQuestions: adminGetQuestions,
  adminSaveQuestion: adminSaveQuestion,
  adminDeleteQuestion: adminDeleteQuestion,
  adminCreateTopic: adminCreateTopic,
  adminAddPhoto: adminAddPhoto,
  adminDeletePhoto: adminDeletePhoto,
  adminSetCoverPhoto: adminSetCoverPhoto,
  adminAddRationaleFile: adminAddRationaleFile,
  adminDeleteRationaleFile: adminDeleteRationaleFile,
  adminListReports: adminListReports,
  adminSetReportFixed: adminSetReportFixed,
  adminListSuggestions: adminListSuggestions,
  adminSetSuggestionStatus: adminSetSuggestionStatus,
  adminGetMainGroups: adminGetMainGroups,
  adminSaveMainGroups: adminSaveMainGroups,
  adminEmailInfo: adminEmailInfo,
  adminSendEmailBlast: adminSendEmailBlast,
  getMixedSet: getMixedSet
};

function handleApiRequest_(action, argsJson) {
  let payload;
  try {
    const fn = API_FUNCTIONS_[action];
    if (!fn) throw new Error('Unknown action: ' + action);
    const args = argsJson ? JSON.parse(argsJson) : [];
    payload = { ok: true, result: fn.apply(null, args) };
  } catch (err) {
    payload = { ok: false, error: (err && err.message) ? err.message : String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Sheet not found: ' + name);
  return sheet;
}

// Members columns: A Email, B Name, C Password, D Referral Code, E Gcash
// confirmation, F Status, G Trial Ends, H Trial Countdown (formula, admin-
// facing only). Existing rows predate the Status column, so a blank status
// is treated as approved — only self-registered rows (via registerMember)
// start out 'Pending' and need an admin to flip them. Existing rows also
// predate the trial columns, so a blank G just means no trial to show.
function trialInfoFromRow_(row) {
  const raw = row[6];
  if (!raw) return { trialDaysLeft: null, trialExpired: false };
  const trialEnd = new Date(raw);
  if (isNaN(trialEnd.getTime())) return { trialDaysLeft: null, trialExpired: false };
  const msPerDay = 24 * 60 * 60 * 1000;
  const daysLeft = Math.ceil((trialEnd.getTime() - Date.now()) / msPerDay);
  return { trialDaysLeft: daysLeft, trialExpired: daysLeft <= 0 };
}

function authenticate(studentId, password) {
  try {
    scrambleStoredPasswords_();
  } catch (err) {
    console.error('Password scrambling failed: ' + err); // never block a login
  }
  const data = getSheet_('Members').getDataRange().getValues();
  const idIn = String(studentId || '').trim().toLowerCase();
  const pwIn = String(password || '').trim();

  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][0] || '').trim();
    const name = String(data[i][1] || '').trim();
    const pw = String(data[i][2] || '').trim();
    if (!id) continue;
    if (id.toLowerCase() === idIn && passwordMatches_(pw, pwIn)) {
      if (!HASH_FORMAT_.test(pw)) setText_(getSheet_('Members').getRange(i + 1, 3), hashPassword_(pwIn));
      const status = String(data[i][5] || '').trim().toLowerCase();
      if (status === 'suspended') {
        return { ok: false, suspended: true };
      }
      if (status && status !== 'approved') {
        return { ok: false, pending: true };
      }
      const isAdmin = isAdminId_(id);
      if (isMaintenanceMode_() && !isAdmin) {
        return { ok: false, maintenance: true };
      }
      const trial = trialInfoFromRow_(data[i]);
      return {
        ok: true, id: id, name: name, isAdmin: isAdmin,
        adminToken: isAdmin ? issueAdminToken_(id) : null,
        sessionToken: issueSession_(id),
        trialDaysLeft: trial.trialDaysLeft, trialExpired: trial.trialExpired
      };
    }
  }
  return { ok: false };
}

// Maintenance mode blocks non-admin logins so an admin can safely edit the
// spreadsheet (e.g. reordering/renaming quiz tabs) without students hitting a
// half-updated state. Stored in Script Properties, not CacheService, since it
// must persist indefinitely until an admin turns it back off.
function isMaintenanceMode_() {
  return PropertiesService.getScriptProperties().getProperty('MAINTENANCE_MODE') === 'true';
}

function getMaintenanceStatus() {
  return { enabled: isMaintenanceMode_() };
}

function setMaintenanceMode(adminToken, enabled) {
  requireAdmin_(adminToken);
  PropertiesService.getScriptProperties().setProperty('MAINTENANCE_MODE', enabled ? 'true' : 'false');
  return { ok: true, enabled: !!enabled };
}

const TRIAL_MONTHS = 5;

// Free 5-month trial: no payment to verify, so accounts are approved
// immediately rather than left Pending for manual review. Trial end date
// (column G) and a live "days left" countdown (column H, a formula that
// recalculates on its own whenever the sheet is opened) are recorded so you
// can see at a glance who's about to run out.
function registerMember(fields) {
  const name = String((fields && fields.name) || '').trim();
  const email = String((fields && fields.email) || '').trim();
  const password = String((fields && fields.password) || '').trim();

  if (!name || !email || !password) {
    throw new Error('Name, email, and password are required.');
  }

  const trialEnd = new Date();
  trialEnd.setMonth(trialEnd.getMonth() + TRIAL_MONTHS);

  withLock_(function () {
    const sheet = getSheet_('Members');
    if (findMemberRow_(sheet, email) !== -1) {
      throw new Error('This email is already registered.');
    }
    appendMemberRow_(sheet, email, name, password, 'Approved', trialEnd);
  });

  MailApp.sendEmail({
    to: getNotifyEmails_(),
    replyTo: email,
    subject: 'New Passyoulike registration (5-month trial): ' + name,
    body: 'A new account started its 5-month free trial and can log in immediately.\n\n' +
      'Name: ' + name + '\n' +
      'Email: ' + email + '\n' +
      'Trial ends: ' + trialEnd.toDateString()
  });

  return { ok: true };
}

// ---------- Members sheet helpers ----------
// Text-typed cells matter here: without it Sheets turns "012345" into the
// number 12345 (so that password could never match what the person types)
// and "1/2" or "3-4" into dates.
function setText_(range, value) {
  range.setNumberFormat('@');
  range.setValue(value);
}

function ensureMemberHeaders_(sheet) {
  [[6, 'Status'], [7, 'Trial Ends'], [8, 'Trial Countdown']].forEach(function (h) {
    const cell = sheet.getRange(1, h[0]);
    if (String(cell.getValue() || '').trim() === '') cell.setValue(h[1]);
  });
}

function findMemberRow_(sheet, email) {
  const target = String(email || '').trim().toLowerCase();
  if (!target) return -1;
  const col = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < col.length; i++) {
    if (String(col[i][0] || '').trim().toLowerCase() === target) return i + 1;
  }
  return -1;
}

function trialCountdownFormula_(row) {
  return '=IF(TODAY()>G' + row + ',"Expired",DATEDIF(TODAY(),G' + row + ',"D")&" days left")';
}

function setTrialEnd_(sheet, row, date) {
  const cell = sheet.getRange(row, 7);
  cell.setNumberFormat('yyyy-mm-dd');
  cell.setValue(date);
  sheet.getRange(row, 8).setFormula(trialCountdownFormula_(row));
}

// Columns D (Referral Code) and E (Gcash confirmation) are left blank —
// kept so the sheet's column layout stays compatible with older rows.
function appendMemberRow_(sheet, email, name, password, status, trialEnd) {
  ensureMemberHeaders_(sheet);
  const row = sheet.getLastRow() + 1;
  if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
  const range = sheet.getRange(row, 1, 1, 7);
  range.setNumberFormats([['@', '@', '@', '@', '@', '@', 'yyyy-mm-dd']]);
  range.setValues([[email, name, hashPassword_(password), '', '', status, trialEnd || '']]);
  if (trialEnd) sheet.getRange(row, 8).setFormula(trialCountdownFormula_(row));
  return row;
}

// Plain-object view of a Members row for the admin panel. Never includes
// the password. Dates are sent as 'yyyy-MM-dd' strings because
// google.script.run can't return Date objects.
function memberFromRow_(row) {
  const trial = trialInfoFromRow_(row);
  let trialEnds = '';
  if (row[6]) {
    const d = new Date(row[6]);
    if (!isNaN(d.getTime())) trialEnds = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const email = String(row[0] || '').trim();
  return {
    email: email,
    name: String(row[1] || '').trim(),
    status: String(row[5] || '').trim() || 'Approved',
    referral: String(row[3] || '').trim(),
    gcash: String(row[4] || '').trim(),
    trialEnds: trialEnds,
    trialDaysLeft: trial.trialDaysLeft,
    trialExpired: trial.trialExpired,
    isAdmin: isAdminId_(email)
  };
}

// 'yyyy-MM-dd' -> that day at 23:59 so the chosen date is the last day the
// trial still works.
function endOfDayFromYmd_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || '').trim());
  if (!m) throw new Error('Trial end must be a date like 2027-03-31.');
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 23, 59, 0);
  if (isNaN(d.getTime()) || d.getMonth() !== Number(m[2]) - 1) throw new Error('That date is not valid.');
  return d;
}

const MEMBER_STATUSES_ = ['Approved', 'Pending', 'Suspended'];

// ---------- Admin: members ----------
function adminListMembers(adminToken) {
  requireAdmin_(adminToken);
  const data = getSheet_('Members').getDataRange().getValues();
  const out = [];
  for (let i = 1; i < data.length; i++) {
    if (!String(data[i][0] || '').trim()) continue;
    out.push(memberFromRow_(data[i]));
  }
  return out;
}

// updates may contain: name, status, password (blank = unchanged),
// trialEnds ('yyyy-MM-dd', or '' to clear the trial), extendMonths (adds to
// whichever is later: the current end date or today).
function adminSaveMember(adminToken, email, updates) {
  requireAdmin_(adminToken);
  const u = updates || {};
  return withLock_(function () {
    const sheet = getSheet_('Members');
    const rowNum = findMemberRow_(sheet, email);
    if (rowNum === -1) throw new Error('Member not found. Reload the list and try again.');
    const current = sheet.getRange(rowNum, 1, 1, 8).getValues()[0];
    const isAdminRow = isAdminId_(current[0]);
    ensureMemberHeaders_(sheet);

    if (u.name !== undefined) {
      const name = String(u.name).trim();
      if (!name) throw new Error('Name can\'t be empty.');
      if (name.length > 100) throw new Error('Name is too long.');
      setText_(sheet.getRange(rowNum, 2), name);
    }
    if (u.status !== undefined) {
      const status = String(u.status).trim();
      if (MEMBER_STATUSES_.indexOf(status) === -1) throw new Error('Invalid status.');
      if (isAdminRow && status !== 'Approved') throw new Error('Admin accounts must stay Approved.');
      setText_(sheet.getRange(rowNum, 6), status);
    }
    if (u.password !== undefined && String(u.password).trim() !== '') {
      const pw = String(u.password).trim();
      if (pw.length < 6) throw new Error('Password must be at least 6 characters.');
      setText_(sheet.getRange(rowNum, 3), hashPassword_(pw));
    }
    if (u.trialEnds !== undefined) {
      if (String(u.trialEnds).trim() === '') {
        sheet.getRange(rowNum, 7, 1, 2).clearContent();
      } else {
        setTrialEnd_(sheet, rowNum, endOfDayFromYmd_(u.trialEnds));
      }
    } else if (u.extendMonths) {
      const n = Number(u.extendMonths);
      if (!(n >= 1 && n <= 60)) throw new Error('Extend by 1 to 60 months.');
      const existing = current[6] ? new Date(current[6]) : null;
      const base = (existing && !isNaN(existing.getTime()) && existing.getTime() > Date.now())
        ? new Date(existing.getTime()) : new Date();
      base.setMonth(base.getMonth() + n);
      setTrialEnd_(sheet, rowNum, base);
    }
    return memberFromRow_(sheet.getRange(rowNum, 1, 1, 8).getValues()[0]);
  });
}

function adminDeleteMember(adminToken, email) {
  requireAdmin_(adminToken);
  return withLock_(function () {
    if (isAdminId_(email)) throw new Error('Admin accounts can\'t be deleted here.');
    const sheet = getSheet_('Members');
    const rowNum = findMemberRow_(sheet, email);
    if (rowNum === -1) throw new Error('Member not found. Reload the list and try again.');
    sheet.deleteRow(rowNum);
    return { ok: true };
  });
}

// fields: name, email (their login), password, status (default Approved),
// trialMonths (default TRIAL_MONTHS; 0 = no trial limit).
function adminAddMember(adminToken, fields) {
  requireAdmin_(adminToken);
  const f = fields || {};
  const name = String(f.name || '').trim();
  const email = String(f.email || '').trim();
  const password = String(f.password || '').trim();
  const status = String(f.status || 'Approved').trim();
  const months = (f.trialMonths === undefined || f.trialMonths === '') ? TRIAL_MONTHS : Number(f.trialMonths);

  if (!name || !email || !password) throw new Error('Name, email and password are required.');
  if (name.length > 100 || email.length > 100) throw new Error('Name or email is too long.');
  if (password.length < 6) throw new Error('Password must be at least 6 characters.');
  if (MEMBER_STATUSES_.indexOf(status) === -1) throw new Error('Invalid status.');
  if (!(months >= 0 && months <= 60)) throw new Error('Trial months must be 0 to 60.');

  let trialEnd = null;
  if (months > 0) {
    trialEnd = new Date();
    trialEnd.setMonth(trialEnd.getMonth() + months);
  }

  return withLock_(function () {
    const sheet = getSheet_('Members');
    if (findMemberRow_(sheet, email) !== -1) throw new Error('That email is already registered.');
    const row = appendMemberRow_(sheet, email, name, password, status, trialEnd);
    return memberFromRow_(sheet.getRange(row, 1, 1, 8).getValues()[0]);
  });
}

// ---------- Main categories (Immersion, College, PNLE, NCLEX) ----------
// Which main categories each quiz category belongs to, as { category: [names] }.
// A category can be in several. Kept in Script Properties, like maintenance mode.
const MAIN_GROUPS_ = ['Immersion', 'College', 'PNLE', 'NCLEX'];
const MAIN_GROUPS_KEY_ = 'CATEGORY_GROUPS';

function cleanMainGroups_(map) {
  const clean = {};
  CATEGORY_ORDER.forEach(function (cat) {
    const picked = map && Array.isArray(map[cat]) ? map[cat] : [];
    clean[cat] = MAIN_GROUPS_.filter(function (g) { return picked.indexOf(g) !== -1; });
  });
  return clean;
}

function mainGroupMap_() {
  let saved = null;
  try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty(MAIN_GROUPS_KEY_)); } catch (e) { /* unreadable: nothing sorted */ }
  return cleanMainGroups_(saved);
}

function adminGetMainGroups(adminToken) {
  requireAdmin_(adminToken);
  const map = mainGroupMap_();
  const counts = {};
  categoryCounts_().forEach(function (s) { counts[s.category] = s.testCount; });
  return {
    groups: MAIN_GROUPS_,
    categories: CATEGORY_ORDER.map(function (cat) {
      return { category: cat, testCount: counts[cat] || 0, groups: map[cat] };
    })
  };
}

function adminSaveMainGroups(adminToken, map) {
  requireAdmin_(adminToken);
  if (!map || typeof map !== 'object' || Array.isArray(map)) throw new Error('Nothing to save. Please reload the page and try again.');
  PropertiesService.getScriptProperties().setProperty(MAIN_GROUPS_KEY_, JSON.stringify(cleanMainGroups_(map)));
  return adminGetMainGroups(adminToken);
}

// ---------- Admin: questions ----------
const NEW_QUESTION_HEADERS_ = ['Question', 'Choice A', 'Choice B', 'Choice C', 'Choice D', 'Correct Answer', 'Rationale'];
const CANONICAL_PREFIX_ = { 'MCN - Maternal & Child': 'MCN', 'Medical Surgical Nursing': 'Med Surg', 'Pediatric': 'Pediatric', 'Psychiatric Nursing': 'Psychiatric', 'Prioritization, Delegation and Assignment': 'PDA', 'Comprehensive': 'Comprehensive', 'Fundamentals in Nursing': 'Fundamentals', 'Pharmacologic Nursing': 'Pharmacology' };

function topicSheetNames_() {
  return getQuestionSheetNames_().filter(function (name) {
    return !!resolveCategory_(splitSheetName_(name).prefix);
  });
}

function requireTopicSheet_(sheetName) {
  if (topicSheetNames_().indexOf(String(sheetName)) === -1) throw new Error('Unknown topic.');
  return getSheet_(sheetName);
}

function cleanQuestion_(q) {
  const get = function (k) { return String(q && q[k] != null ? q[k] : '').trim(); };
  const out = {
    question: get('question'), A: get('A'), B: get('B'), C: get('C'), D: get('D'),
    answer: get('answer').toUpperCase(), rationale: get('rationale')
  };
  if (!out.question) throw new Error('Please enter the question.');
  ['A', 'B', 'C', 'D'].forEach(function (k) {
    if (!out[k]) throw new Error('Please fill in Choice ' + k + '.');
    if (out[k].length > 1000) throw new Error('Choice ' + k + ' is too long.');
  });
  if (['A', 'B', 'C', 'D'].indexOf(out.answer) === -1) throw new Error('Pick the correct answer (A, B, C or D).');
  if (out.question.length > 3000) throw new Error('The question is too long.');
  if (out.rationale.length > 5000) throw new Error('The rationale is too long.');
  return out;
}

function adminListTopics(adminToken) {
  requireAdmin_(adminToken);
  const names = topicSheetNames_();
  const dataBySheet = batchGetSheetValues_(names);
  return names.map(function (name) {
    const parts = splitSheetName_(name);
    const data = dataBySheet[name] || [];
    return {
      sheet: name,
      category: resolveCategory_(parts.prefix),
      topic: parts.topic,
      questionCount: countQuestionsFromData_(data),
      editable: !!(data.length && deriveColumnLayout_(data[0]))
    };
  });
}

function adminGetQuestions(adminToken, sheetName) {
  requireAdmin_(adminToken);
  const sheet = requireTopicSheet_(sheetName);
  const data = sheet.getDataRange().getValues();
  const layout = data.length ? deriveColumnLayout_(data[0]) : null;
  if (!layout) {
    throw new Error('This tab has no "Question" / "Correct Answer" header row, so it can\'t be edited here.');
  }
  const cell = function (row, idx) { return idx === -1 ? '' : String(row[idx] == null ? '' : row[idx]); };
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const q = {
      row: i + 1,
      question: cell(row, layout.question),
      A: cell(row, layout.A), B: cell(row, layout.B), C: cell(row, layout.C), D: cell(row, layout.D),
      answer: cell(row, layout.answer).trim().toUpperCase(),
      rationale: cell(row, layout.rationale),
      files: parseFiles_(cell(row, layout.files))
    };
    if (!q.question && !q.A && !q.B && !q.C && !q.D) continue;
    q.valid = ['A', 'B', 'C', 'D'].indexOf(q.answer) !== -1 && !!q.question;
    out.push(q);
  }
  return out;
}

// row = the sheet row to update, or null/0 to add a new question at the end.
function adminSaveQuestion(adminToken, sheetName, row, q) {
  requireAdmin_(adminToken);
  const clean = cleanQuestion_(q);
  return withLock_(function () {
    const sheet = requireTopicSheet_(sheetName);
    const lastCol = sheet.getLastColumn();
    if (lastCol === 0) throw new Error('This tab is empty.');
    const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const layout = deriveColumnLayout_(header);
    if (!layout) throw new Error('This tab has no "Question" / "Correct Answer" header row, so it can\'t be edited here.');
    ['A', 'B', 'C', 'D'].forEach(function (k) {
      if (layout[k] === -1) throw new Error('This tab is missing the "Choice ' + k + '" header.');
    });
    const itemIdx = header.map(function (h) { return String(h || '').trim().toLowerCase(); }).indexOf('item #');
    const lastRow = sheet.getLastRow();

    let targetRow;
    if (row) {
      targetRow = Number(row);
      if (!(targetRow >= 2 && targetRow <= lastRow)) throw new Error('That question no longer exists. Reload the list.');
    } else {
      targetRow = lastRow + 1;
      if (targetRow > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
    }

    const range = sheet.getRange(targetRow, 1, 1, lastCol);
    const values = row ? range.getValues()[0] : new Array(lastCol).fill('');
    const formats = range.getNumberFormats()[0];

    const textCols = [layout.question, layout.A, layout.B, layout.C, layout.D, layout.answer];
    values[layout.question] = clean.question;
    values[layout.A] = clean.A;
    values[layout.B] = clean.B;
    values[layout.C] = clean.C;
    values[layout.D] = clean.D;
    values[layout.answer] = clean.answer;
    if (layout.rationale !== -1) {
      values[layout.rationale] = clean.rationale;
      textCols.push(layout.rationale);
    }
    textCols.forEach(function (idx) { formats[idx] = '@'; });

    if (!row && itemIdx !== -1) {
      let maxItem = 0;
      if (lastRow >= 2) {
        sheet.getRange(2, itemIdx + 1, lastRow - 1, 1).getValues().forEach(function (r) {
          const n = Number(r[0]);
          if (!isNaN(n) && n > maxItem) maxItem = n;
        });
      }
      values[itemIdx] = maxItem + 1;
      formats[itemIdx] = '0';
    }

    range.setNumberFormats([formats]);
    range.setValues([values]);
    invalidateQuizCaches_();
    return { ok: true, row: targetRow };
  });
}

// expectedQuestion guards against deleting the wrong row if the sheet was
// edited by hand since the list was loaded.
function adminDeleteQuestion(adminToken, sheetName, row, expectedQuestion) {
  requireAdmin_(adminToken);
  return withLock_(function () {
    const sheet = requireTopicSheet_(sheetName);
    const lastCol = sheet.getLastColumn();
    const layout = lastCol ? deriveColumnLayout_(sheet.getRange(1, 1, 1, lastCol).getValues()[0]) : null;
    if (!layout) throw new Error('This tab has no "Question" / "Correct Answer" header row.');
    const targetRow = Number(row);
    if (!(targetRow >= 2 && targetRow <= sheet.getLastRow())) {
      throw new Error('That question no longer exists. Reload the list.');
    }
    const actual = String(sheet.getRange(targetRow, layout.question + 1).getValue() || '').trim().slice(0, 80);
    if (actual !== String(expectedQuestion || '').trim().slice(0, 80)) {
      throw new Error('The sheet changed since you loaded it. Reload the list and try again.');
    }
    sheet.deleteRow(targetRow);
    invalidateQuizCaches_();
    return { ok: true };
  });
}

// Creates the quiz tab "<Prefix> - <Topic>" with the standard header row so
// admins never have to touch the spreadsheet to add a topic.
function adminCreateTopic(adminToken, category, topic) {
  requireAdmin_(adminToken);
  const prefix = CANONICAL_PREFIX_[category];
  if (!prefix) throw new Error('Pick a category.');
  const clean = String(topic || '').replace(/\s+/g, ' ').trim();
  if (!clean) throw new Error('Enter a topic name.');
  if (clean.length > 60) throw new Error('Topic name is too long (60 characters max).');
  if (/[\[\]*?:\/\\]/.test(clean)) throw new Error('Topic name can\'t contain [ ] * ? : / \\');
  const name = prefix + ' - ' + clean;
  return withLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const exists = ss.getSheets().some(function (s) { return s.getName().toLowerCase() === name.toLowerCase(); });
    if (exists) throw new Error('A topic named "' + name + '" already exists.');
    const sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, NEW_QUESTION_HEADERS_.length).setValues([NEW_QUESTION_HEADERS_]).setFontWeight('bold');
    sheet.setFrozenRows(1);
    invalidateQuizCaches_();
    return { ok: true, sheet: name };
  });
}

// ---------- Review photos ----------
// Photos an admin attaches to a test: the first one is the test's card picture
// and students look through all of them before the test starts. They live as
// base64 text in their own spreadsheet ("Passyoulike Photos", created on the
// first upload) so the quiz spreadsheet stays small, and so the app needs no
// Google Drive permission. A cell holds 50,000 characters at most, so each
// photo is split across several cells; every piece starts with "x" so Sheets
// can never read one as a formula.
// Columns: A ID, B Test (tab name), C Order, D Parts, E Thumbnail, F.. pieces.
const PHOTO_SHEET_PROP_ = 'PHOTO_SPREADSHEET_ID';
const PHOTO_PART_CHARS_ = 45000;
const PHOTO_MAX_PARTS_ = 21; // columns F..Z
const PHOTO_MAX_PER_TEST_ = 20;
const PHOTO_DATA_RE_ = /^data:image\/jpeg;base64,[A-Za-z0-9+\/]+=*$/;

function photoSheet_(createIfMissing) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(PHOTO_SHEET_PROP_);
  if (id) return SpreadsheetApp.openById(id).getSheets()[0];
  if (!createIfMissing) return null;
  const ss = SpreadsheetApp.create('Passyoulike Photos');
  const sheet = ss.getSheets()[0];
  sheet.setName('Photos');
  sheet.getRange(1, 1, 1, 6).setValues([['ID', 'Test', 'Order', 'Parts', 'Thumbnail', 'Photo data (do not edit)']]);
  props.setProperty(PHOTO_SHEET_PROP_, ss.getId());
  return sheet;
}

// Every photo's details without the (large) picture data, in display order.
function photoIndex_(sheet) {
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0]), test: String(r[1]), order: Number(r[2]), parts: Number(r[3]) };
  }).filter(function (p) { return p.id; }).sort(function (a, b) { return a.order - b.order; });
}

// Fetches ID + thumbnail together and drops any row whose ID no longer
// matches, in case a photo was deleted between the two reads.
function photoThumbs_(sheet, photos) {
  const out = {};
  if (!photos.length) return out;
  const res = Sheets.Spreadsheets.Values.batchGet(sheet.getParent().getId(), {
    ranges: photos.map(function (p) { return "'" + sheet.getName().replace(/'/g, "''") + "'!A" + p.row + ':E' + p.row; })
  });
  (res.valueRanges || []).forEach(function (vr, i) {
    const row = (vr.values || [])[0] || [];
    if (String(row[0]) === photos[i].id) out[photos[i].id] = String(row[4] || '').slice(1);
  });
  return out;
}

// { "<tab name>": { thumb, count } } for every test that has photos.
function getTestThumbs(token) {
  sessionEmail_(token);
  const sheet = photoSheet_(false);
  const byTest = {};
  photoIndex_(sheet).forEach(function (p) {
    if (byTest[p.test]) byTest[p.test].count++;
    else byTest[p.test] = { first: p, count: 1 };
  });
  const tests = Object.keys(byTest);
  const thumbs = photoThumbs_(sheet, tests.map(function (t) { return byTest[t].first; }));
  const out = {};
  tests.forEach(function (t) {
    out[t] = { thumb: thumbs[byTest[t].first.id] || '', count: byTest[t].count };
  });
  return out;
}

function getTestPhotos(setKey, token) {
  sessionEmail_(token);
  const sheet = photoSheet_(false);
  const photos = photoIndex_(sheet).filter(function (p) { return p.test === String(setKey); });
  const thumbs = photoThumbs_(sheet, photos);
  return photos.map(function (p) { return { id: p.id, thumb: thumbs[p.id] || '' }; });
}

function getTestPhoto(id, token) {
  sessionEmail_(token);
  const sheet = photoSheet_(false);
  const p = photoIndex_(sheet).filter(function (x) { return x.id === String(id); })[0];
  const row = p ? sheet.getRange(p.row, 1, 1, 5 + p.parts).getValues()[0] : null;
  if (!row || String(row[0]) !== p.id) throw new Error('That photo is no longer available.');
  return row.slice(5).map(function (part) { return String(part).slice(1); }).join('');
}

function adminAddPhoto(adminToken, sheetName, photo, thumb) {
  requireAdmin_(adminToken);
  const full = String(photo || '');
  const small = String(thumb || '');
  if (!PHOTO_DATA_RE_.test(full) || !PHOTO_DATA_RE_.test(small)) throw new Error('That file is not a usable photo.');
  if (full.length > PHOTO_PART_CHARS_ * PHOTO_MAX_PARTS_ || small.length > PHOTO_PART_CHARS_) {
    throw new Error('That photo is too large.');
  }
  return withLock_(function () {
    requireTopicSheet_(sheetName);
    const sheet = photoSheet_(true);
    const mine = photoIndex_(sheet).filter(function (p) { return p.test === String(sheetName); });
    if (mine.length >= PHOTO_MAX_PER_TEST_) throw new Error('A test can have up to ' + PHOTO_MAX_PER_TEST_ + ' photos.');
    const parts = [];
    for (let i = 0; i < full.length; i += PHOTO_PART_CHARS_) parts.push('x' + full.slice(i, i + PHOTO_PART_CHARS_));
    const id = 'p' + Utilities.getUuid();
    const order = mine.length ? mine[mine.length - 1].order + 1 : 1;
    const row = sheet.getLastRow() + 1;
    if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
    sheet.getRange(row, 1, 1, 5 + parts.length)
      .setValues([[id, String(sheetName), order, parts.length, 'x' + small].concat(parts)]);
    return { ok: true, id: id };
  });
}

function requirePhoto_(sheet, id) {
  const p = photoIndex_(sheet).filter(function (x) { return x.id === String(id); })[0];
  if (!p) throw new Error('That photo no longer exists. Reload and try again.');
  return p;
}

function adminDeletePhoto(adminToken, id) {
  requireAdmin_(adminToken);
  return withLock_(function () {
    const sheet = photoSheet_(false);
    sheet.deleteRow(requirePhoto_(sheet, id).row);
    return { ok: true };
  });
}

// Moves a photo to the front, which makes it the card picture.
function adminSetCoverPhoto(adminToken, id) {
  requireAdmin_(adminToken);
  return withLock_(function () {
    const sheet = photoSheet_(false);
    const p = requirePhoto_(sheet, id);
    const first = photoIndex_(sheet).filter(function (x) { return x.test === p.test; })[0];
    if (first.id !== p.id) sheet.getRange(p.row, 3).setValue(first.order - 1);
    return { ok: true };
  });
}

// ---------- Rationale files ----------
// Photos and PDFs attached to a question's rationale. The question's own row
// keeps the list, as JSON [{ id, name, type }] in a "Rationale Files" column
// added on first use, so the files stay with the question when rows move. The
// contents go in a "Files" tab of the photo spreadsheet, split up the same way
// as review photos. Columns: A ID, B Name, C Type, D Parts, E.. pieces.
const FILES_HEADER_ = 'Rationale Files';
const FILE_MAX_CHARS_ = 7000000; // a PDF of about 5 MB
const FILE_MAX_PER_QUESTION_ = 5;
const FILE_WRITE_PARTS_ = 40; // pieces written per call
const FILE_DATA_RE_ = /^data:(image\/jpeg|application\/pdf);base64,[A-Za-z0-9+\/]+=*$/;

function parseFiles_(cell) {
  try {
    const list = JSON.parse(String(cell || '[]'));
    return Array.isArray(list) ? list.filter(function (f) { return f && f.id; }).map(function (f) {
      return { id: String(f.id), name: String(f.name || 'File'), type: f.type === 'pdf' ? 'pdf' : 'image' };
    }) : [];
  } catch (err) {
    return [];
  }
}

function filesSheet_(createIfMissing) {
  const photos = photoSheet_(createIfMissing);
  if (!photos) return null;
  const ss = photos.getParent();
  let sheet = ss.getSheetByName('Files');
  if (!sheet && createIfMissing) {
    sheet = ss.insertSheet('Files', ss.getSheets().length); // last, so Photos stays the first tab
    sheet.getRange(1, 1, 1, 5).setValues([['ID', 'Name', 'Type', 'Parts', 'File data (do not edit)']]);
  }
  return sheet;
}

function findFile_(sheet, id) {
  if (!sheet || sheet.getLastRow() < 2) return null;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id)) return { row: i + 2, parts: Number(rows[i][3]) };
  }
  return null;
}

function getRationaleFile(id, token) {
  sessionEmail_(token);
  const sheet = filesSheet_(false);
  const f = findFile_(sheet, id);
  const row = f ? sheet.getRange(f.row, 1, 1, 4 + f.parts).getValues()[0] : null;
  if (!row || String(row[0]) !== String(id)) throw new Error('That file is no longer available.');
  return row.slice(4).map(function (part) { return String(part).slice(1); }).join('');
}

// Finds a question's row, making sure it is still the question the admin was
// looking at.
function requireQuestionRow_(sheetName, row, expectedQuestion) {
  const sheet = requireTopicSheet_(sheetName);
  const lastCol = sheet.getLastColumn();
  const layout = lastCol ? deriveColumnLayout_(sheet.getRange(1, 1, 1, lastCol).getValues()[0]) : null;
  if (!layout) throw new Error('This tab has no "Question" / "Correct Answer" header row.');
  const targetRow = Number(row);
  if (!(targetRow >= 2 && targetRow <= sheet.getLastRow())) {
    throw new Error('That question no longer exists. Reload the list.');
  }
  const actual = String(sheet.getRange(targetRow, layout.question + 1).getValue() || '').trim().slice(0, 80);
  if (actual !== String(expectedQuestion || '').trim().slice(0, 80)) {
    throw new Error('The sheet changed since you loaded it. Reload the list and try again.');
  }
  return { sheet: sheet, layout: layout, row: targetRow, lastCol: lastCol };
}

function adminAddRationaleFile(adminToken, sheetName, row, expectedQuestion, name, data) {
  requireAdmin_(adminToken);
  const content = String(data || '');
  if (content.length > FILE_MAX_CHARS_) throw new Error('That file is too large. The limit is 5 MB.');
  const kind = FILE_DATA_RE_.exec(content);
  if (!kind) throw new Error('Only photos and PDF files can be attached.');
  const file = {
    id: 'f' + Utilities.getUuid(),
    name: String(name || '').replace(/\s+/g, ' ').trim().slice(0, 100) || 'File',
    type: kind[1] === 'application/pdf' ? 'pdf' : 'image'
  };
  return withLock_(function () {
    const q = requireQuestionRow_(sheetName, row, expectedQuestion);
    let col = q.layout.files + 1;
    if (!col) {
      col = q.lastCol + 1;
      if (col > q.sheet.getMaxColumns()) q.sheet.insertColumnsAfter(q.sheet.getMaxColumns(), 1);
      q.sheet.getRange(1, col).setValue(FILES_HEADER_);
    }
    const cell = q.sheet.getRange(q.row, col);
    const list = parseFiles_(cell.getValue());
    if (list.length >= FILE_MAX_PER_QUESTION_) {
      throw new Error('A question can have up to ' + FILE_MAX_PER_QUESTION_ + ' files.');
    }

    const parts = [];
    for (let i = 0; i < content.length; i += PHOTO_PART_CHARS_) parts.push('x' + content.slice(i, i + PHOTO_PART_CHARS_));
    const sheet = filesSheet_(true);
    const newRow = sheet.getLastRow() + 1;
    if (newRow > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
    const extraCols = 4 + parts.length - sheet.getMaxColumns();
    if (extraCols > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), extraCols);
    // "x" keeps a name such as "=1" from being read as a formula.
    sheet.getRange(newRow, 1, 1, 4).setValues([[file.id, 'x' + file.name, file.type, parts.length]]);
    for (let i = 0; i < parts.length; i += FILE_WRITE_PARTS_) {
      const some = parts.slice(i, i + FILE_WRITE_PARTS_);
      sheet.getRange(newRow, 5 + i, 1, some.length).setValues([some]);
      SpreadsheetApp.flush();
    }

    // Linked last, so students never see a half-saved file.
    cell.setValue(JSON.stringify(list.concat([file])));
    return { ok: true, file: file };
  });
}

function adminDeleteRationaleFile(adminToken, sheetName, row, expectedQuestion, id) {
  requireAdmin_(adminToken);
  return withLock_(function () {
    const q = requireQuestionRow_(sheetName, row, expectedQuestion);
    if (q.layout.files !== -1) {
      const cell = q.sheet.getRange(q.row, q.layout.files + 1);
      const left = parseFiles_(cell.getValue()).filter(function (f) { return f.id !== String(id); });
      cell.setValue(left.length ? JSON.stringify(left) : '');
    }
    const sheet = filesSheet_(false);
    const f = findFile_(sheet, id);
    if (f) sheet.deleteRow(f.row);
    return { ok: true };
  });
}

// ---------- Topic suggestions ----------
// Students ask for a topic they can't find. One row per topic in the "Topic
// Suggestions" tab (created on the first one); the same topic from another
// student adds a vote. Only admins can see them.
const SUGGESTIONS_SHEET_ = 'Topic Suggestions';
const SUGGESTION_HEADERS_ = ['ID', 'First asked', 'Last asked', 'Status', 'Topic', 'Category', 'Votes', 'Students', 'Notes'];
const SUGGESTION_STATUSES_ = ['New', 'Planned', 'Done', 'Declined'];
const SUGGESTIONS_PER_DAY_ = 3; // per student

// "Heart-Failure " and "heart failure" are the same topic.
function suggestionKey_(topic) {
  return String(topic).toLowerCase().replace(/[^\p{L}\p{N}]+/gu, ' ').trim();
}

function submitTopicSuggestion(suggestion) {
  const s = suggestion || {};
  const member = requireMember_(s.token);
  const text = function (v, max) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max); };
  const topic = text(s.topic, 100);
  const note = text(s.note, 500);
  const category = CATEGORY_ORDER.indexOf(s.category) !== -1 ? s.category : '';
  const key = suggestionKey_(topic);
  if (key.length < 3) throw new Error('Please enter the topic you are looking for.');

  return withLock_(function () {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SUGGESTIONS_SHEET_);
    if (!sheet) {
      sheet = ss.insertSheet(SUGGESTIONS_SHEET_, ss.getSheets().length);
      sheet.getRange(1, 1, 1, SUGGESTION_HEADERS_.length).setValues([SUGGESTION_HEADERS_]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    const last = sheet.getLastRow();
    const rows = last > 1 ? sheet.getRange(2, 1, last - 1, SUGGESTION_HEADERS_.length).getValues() : [];
    // The Students cell holds one "id|date" line per vote.
    const votes = rows.map(function (r) {
      return String(r[7]).split('\n').filter(Boolean).map(function (line) {
        const cut = line.lastIndexOf('|');
        return { id: line.slice(0, cut).toLowerCase(), day: line.slice(cut + 1) };
      });
    });
    const me = member.id.toLowerCase();
    // A topic marked Done can be asked for again; that starts a new row.
    const at = rows.findIndex(function (r) { return r[3] !== 'Done' && suggestionKey_(r[4]) === key; });
    if (at !== -1 && votes[at].some(function (v) { return v.id === me; })) return { ok: true, already: true };

    const now = new Date();
    const today = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const usedToday = votes.reduce(function (n, list) {
      return n + list.filter(function (v) { return v.id === me && v.day === today; }).length;
    }, 0);
    if (usedToday >= SUGGESTIONS_PER_DAY_) {
      throw new Error('You can suggest ' + SUGGESTIONS_PER_DAY_ + ' topics a day. Please try again tomorrow.');
    }

    const vote = member.id + '|' + today;
    const noteLine = note ? (member.name || member.id) + ': ' + note : '';
    if (at !== -1) {
      const r = rows[at];
      const notes = [String(r[8]), noteLine].filter(Boolean).join('\n').slice(0, 20000);
      sheet.getRange(at + 2, 3).setValue(now);
      sheet.getRange(at + 2, 6, 1, 4).setValues([[
        r[5] || category, votes[at].length + 1, plainText_(String(r[7]) + '\n' + vote), plainText_(notes)
      ]]);
    } else {
      const row = last + 1;
      if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
      sheet.getRange(row, 1, 1, SUGGESTION_HEADERS_.length).setValues([[
        's' + Utilities.getUuid(), now, now, 'New', plainText_(topic), category, 1, plainText_(vote), plainText_(noteLine)
      ]]);
    }
    return { ok: true };
  });
}

function adminListSuggestions(adminToken) {
  requireAdmin_(adminToken);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SUGGESTIONS_SHEET_);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, SUGGESTION_HEADERS_.length).getValues().filter(function (r) {
    return r[0];
  }).map(function (r) {
    const date = new Date(r[2]);
    const time = date.getTime() || 0;
    return {
      id: String(r[0]), time: time,
      date: time ? Utilities.formatDate(date, Session.getScriptTimeZone(), 'MMM d, yyyy') : '',
      status: SUGGESTION_STATUSES_.indexOf(r[3]) !== -1 ? r[3] : 'New',
      topic: String(r[4]), category: String(r[5]), votes: Number(r[6]) || 1, notes: String(r[8])
    };
  }).sort(function (a, b) { return b.votes - a.votes || b.time - a.time; });
}

function adminSetSuggestionStatus(adminToken, id, status) {
  requireAdmin_(adminToken);
  if (SUGGESTION_STATUSES_.indexOf(status) === -1) throw new Error('Unknown status.');
  return withLock_(function () {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SUGGESTIONS_SHEET_);
    const ids = sheet ? sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues() : [];
    for (let i = 1; i < ids.length; i++) {
      if (String(ids[i][0]) === String(id)) {
        sheet.getRange(i + 1, 4).setValue(status);
        return { ok: true };
      }
    }
    throw new Error('That suggestion no longer exists. Reload the list.');
  });
}

// ---------- Mistake reports ----------
// Students flag a mistake in a question; each report is a row in the "Mistake
// Reports" tab (created on the first report), an email to the notify list, and
// an entry in the Admin Panel until it's marked fixed.
const REPORTS_SHEET_ = 'Mistake Reports';
const REPORT_HEADERS_ = ['ID', 'Date', 'Status', 'Test', 'Question', 'Marked parts', 'Comment', 'Name', 'Email', 'Student ID'];
const REPORT_PARTS_ = ['Question', 'Choice A', 'Choice B', 'Choice C', 'Choice D', 'Rationale'];
const REPORTS_PER_HOUR_ = 15;      // per student
const REPORT_EMAILS_PER_6H_ = 20;  // the daily email allowance is shared with password resets

// Counts uses of a key within a time window; false once the limit is reached.
function underLimit_(key, limit, seconds) {
  const cache = CacheService.getScriptCache();
  const used = Number(cache.get(key) || 0);
  if (used >= limit) return false;
  cache.put(key, String(used + 1), seconds);
  return true;
}

// A leading apostrophe makes Sheets store the text as typed, so a report can't
// smuggle in a formula. Sheets doesn't include it when the cell is read back.
function plainText_(value) {
  return "'" + value;
}

function submitMistakeReport(report) {
  const r = report || {};
  const text = function (v, max) { return String(v == null ? '' : v).trim().slice(0, max); };
  const test = String(r.test || '');
  const question = text(r.question, 3000);
  const comment = text(r.comment, 2000);
  const name = text(r.name, 100);
  const email = text(r.email, 100);
  const studentId = requireMember_(r.token).id;
  const parts = REPORT_PARTS_.filter(function (p) { return Array.isArray(r.parts) && r.parts.indexOf(p) !== -1; });

  if (!parts.length) throw new Error('Please tick the part that has the mistake.');
  if (!comment) throw new Error('Please describe what is wrong.');
  if (!name) throw new Error('Please enter your name.');
  if (email && !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email)) throw new Error('Please check the email address.');
  if (!question || topicSheetNames_().indexOf(test) === -1) throw new Error('That question could not be found.');

  withLock_(function () {
    if (!underLimit_('reports_' + studentId.toLowerCase(), REPORTS_PER_HOUR_, 3600)) {
      throw new Error('You have sent a lot of reports. Please try again in an hour.');
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(REPORTS_SHEET_);
    if (!sheet) {
      sheet = ss.insertSheet(REPORTS_SHEET_, ss.getSheets().length);
      sheet.getRange(1, 1, 1, REPORT_HEADERS_.length).setValues([REPORT_HEADERS_]).setFontWeight('bold');
      sheet.setFrozenRows(1);
    }
    const row = sheet.getLastRow() + 1;
    if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 50);
    sheet.getRange(row, 1, 1, REPORT_HEADERS_.length).setValues([[
      'r' + Utilities.getUuid(), new Date(), 'Open', plainText_(test), plainText_(question), parts.join(', '),
      plainText_(comment), plainText_(name), plainText_(email), plainText_(studentId)
    ]]);
  });

  // The report is already saved, so a mail problem mustn't look like a failure.
  try {
    if (underLimit_('reportEmails', REPORT_EMAILS_PER_6H_, 21600)) {
      const mail = {
        to: getNotifyEmails_(),
        subject: 'Mistake reported: ' + test,
        body: 'A student reported a mistake in ' + test + '.\n\n' +
          'Question: ' + question + '\n\n' +
          'Marked: ' + parts.join(', ') + '\n' +
          'What is wrong: ' + comment + '\n\n' +
          'From: ' + name + (email ? ' (' + email + ')' : '') + '\n\n' +
          'To correct it, log in as admin and open Admin Panel > Reports.'
      };
      if (email) mail.replyTo = email;
      MailApp.sendEmail(mail);
    }
  } catch (err) {
    console.error('Mistake report email failed: ' + err);
  }
  return { ok: true };
}

// Every open report plus the 30 most recently received fixed ones, newest first.
function adminListReports(adminToken) {
  requireAdmin_(adminToken);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(REPORTS_SHEET_);
  if (!sheet || sheet.getLastRow() < 2) return [];
  let fixed = 0;
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, REPORT_HEADERS_.length).getValues().reverse().filter(function (r) {
    return r[0] && (r[2] !== 'Fixed' || ++fixed <= 30);
  }).map(function (r) {
    const test = String(r[3]);
    const split = splitSheetName_(test);
    const date = new Date(r[1]);
    return {
      id: String(r[0]),
      date: isNaN(date.getTime()) ? '' : Utilities.formatDate(date, Session.getScriptTimeZone(), 'MMM d, yyyy h:mm a'),
      fixed: r[2] === 'Fixed',
      sheet: test, topic: split.topic, category: resolveCategory_(split.prefix),
      question: String(r[4]), parts: String(r[5]), comment: String(r[6]), name: String(r[7]), email: String(r[8])
    };
  });
}

function adminSetReportFixed(adminToken, id, fixed) {
  requireAdmin_(adminToken);
  return withLock_(function () {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(REPORTS_SHEET_);
    const ids = sheet ? sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues() : [];
    for (let i = 1; i < ids.length; i++) {
      if (String(ids[i][0]) === String(id)) {
        sheet.getRange(i + 1, 3).setValue(fixed ? 'Fixed' : 'Open');
        return { ok: true };
      }
    }
    throw new Error('That report no longer exists. Reload the list.');
  });
}

// ---------- Forgot password ----------
// A 6-digit code is emailed to the address on file and cached (not stored in
// the sheet) for 10 minutes with a limited number of guesses, so a reset
// requires proving control of the email rather than just knowing it.
const RESET_CODE_TTL_SECONDS = 600;
const RESET_CODE_MAX_ATTEMPTS = 5;

function resetCacheKey_(email) {
  return 'pwreset_' + String(email || '').trim().toLowerCase();
}

function requestPasswordReset(email) {
  const emailIn = String(email || '').trim();
  if (!emailIn) throw new Error('Please enter your email address.');
  const emailLower = emailIn.toLowerCase();

  const data = getSheet_('Members').getDataRange().getValues();
  const found = data.some(function (row, i) {
    return i > 0 && String(row[0] || '').trim().toLowerCase() === emailLower;
  });

  // Always return ok, whether or not the email is registered, so this can't be
  // used to test which emails exist in the Members sheet.
  if (!found) return { ok: true };

  const code = String(Math.floor(100000 + Math.random() * 900000));
  CacheService.getScriptCache().put(
    resetCacheKey_(emailIn),
    JSON.stringify({ code: code, attempts: 0 }),
    RESET_CODE_TTL_SECONDS
  );

  MailApp.sendEmail(
    emailIn,
    'Passyoulike password reset code',
    'Your password reset code is: ' + code + '\n\n' +
    'This code expires in 10 minutes. If you did not request this, you can ignore this email.'
  );

  return { ok: true };
}

function resetPasswordWithCode(email, code, newPassword) {
  const emailIn = String(email || '').trim();
  const codeIn = String(code || '').trim();
  const pwIn = String(newPassword || '').trim();

  if (!emailIn || !codeIn || !pwIn) throw new Error('All fields are required.');
  if (pwIn.length < 6) throw new Error('New password must be at least 6 characters.');

  const cache = CacheService.getScriptCache();
  const key = resetCacheKey_(emailIn);
  const cached = cache.get(key);
  if (!cached) throw new Error('That code has expired. Please request a new one.');

  const entry = JSON.parse(cached);
  if (entry.attempts >= RESET_CODE_MAX_ATTEMPTS) {
    cache.remove(key);
    throw new Error('Too many incorrect attempts. Please request a new code.');
  }
  if (codeIn !== entry.code) {
    entry.attempts++;
    cache.put(key, JSON.stringify(entry), RESET_CODE_TTL_SECONDS);
    throw new Error('Incorrect code. Please try again.');
  }

  const sheet = getSheet_('Members');
  const data = sheet.getDataRange().getValues();
  const emailLower = emailIn.toLowerCase();
  let rowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim().toLowerCase() === emailLower) {
      rowIndex = i + 1; // sheet rows are 1-indexed
      break;
    }
  }
  if (rowIndex === -1) throw new Error('Account not found.');

  setText_(sheet.getRange(rowIndex, 3), hashPassword_(pwIn)); // column C: Password
  cache.remove(key);
  return { ok: true };
}

// ---------- Contact Us ----------
function getOrCreateContactSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Contact Us');
  if (!sheet) {
    sheet = ss.insertSheet('Contact Us');
    sheet.appendRow(['Timestamp', 'Ticket #', 'Email', 'Subject', 'Message']);
  }
  return sheet;
}

function submitContactRequest(fields) {
  const email = String((fields && fields.email) || '').trim();
  const subject = String((fields && fields.subject) || '').trim();
  const message = String((fields && fields.message) || '').trim();

  if (!email || !subject || !message) {
    throw new Error('Email, subject, and message are all required.');
  }

  const sheet = getOrCreateContactSheet_();
  // Ticket number = next row number, so it's always unique and sequential
  // without needing a separate counter to keep in sync.
  const ticketNumber = 'TCK-' + String(sheet.getLastRow()).padStart(4, '0');

  sheet.appendRow([new Date(), ticketNumber, email, subject, message]);

  MailApp.sendEmail({
    to: getNotifyEmails_(),
    replyTo: email,
    subject: '[' + ticketNumber + '] ' + subject,
    body: 'New Contact Us ticket ' + ticketNumber + '\n\n' +
      'From: ' + email + '\n' +
      'Subject: ' + subject + '\n\n' +
      message + '\n\n' +
      'Reply directly to this email to respond to ' + email + '.'
  });

  return { ok: true, ticketNumber: ticketNumber };
}

// Locates each question sheet's columns by header name instead of assuming a
// fixed position, so a sheet can have extra columns (e.g. an "Item #" column
// before "Question", as some tabs do) without breaking parsing. Returns null
// if the header doesn't contain recognizable "Question"/"Answer" columns at
// all — that means the tab isn't actually a quiz sheet (a pivot table, a
// roster, a backup copy, etc.), and callers should skip it WITHOUT reading
// the sheet's full data, since a spreadsheet can accumulate a lot of large
// non-quiz tabs over time and reading all of them on every cache-cold
// dashboard load is what was making loading slow.
// Takes an already-fetched header row (rather than reading the sheet itself)
// so callers can get the layout from the same getDataRange() call they use
// for the sheet's actual rows — one spreadsheet call per sheet instead of
// two. Reading each quiz sheet twice (once for the header, once for the
// data) across 40+ tabs was the main reason loading was slow.
function deriveColumnLayout_(headerRow) {
  const header = (headerRow || []).map(function (h) {
    return String(h || '').trim().toLowerCase();
  });

  function find(aliases) {
    for (let i = 0; i < header.length; i++) {
      if (aliases.indexOf(header[i]) !== -1) return i;
    }
    return -1;
  }

  const layout = {
    question: find(['question']),
    A: find(['choice a', 'a']),
    B: find(['choice b', 'b']),
    C: find(['choice c', 'c']),
    D: find(['choice d', 'd']),
    answer: find(['correct answer', 'answer']),
    rationale: find(['rationale']),
    files: find([FILES_HEADER_.toLowerCase()])
  };

  // No recognizable Question/Answer columns — not actually a quiz sheet
  // (a pivot table, a roster, a backup copy, etc.).
  if (layout.question === -1 || layout.answer === -1) return null;
  return layout;
}

// Counts gradable questions in already-fetched sheet data the same way
// getQuestionSet() filters them, so the count shown to students always
// matches what they'll actually be asked. Split from countQuestions_ so
// getTestsForCategory() can reuse it against data fetched in one batch call
// instead of a separate read per sheet.
function countQuestionsFromData_(data) {
  if (!data || data.length === 0) return 0;
  const layout = deriveColumnLayout_(data[0]);
  if (!layout) return 0;
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[layout.question]) continue;
    const answer = String(row[layout.answer] || '').trim().toUpperCase();
    if (!answer || answer.indexOf(',') !== -1 || ['A', 'B', 'C', 'D'].indexOf(answer) === -1) continue;
    count++;
  }
  return count;
}

function countQuestions_(sheetName) {
  return countQuestionsFromData_(getSheet_(sheetName).getDataRange().getValues());
}

// Fetches every listed sheet's full data in a single Sheets API call instead
// of one SpreadsheetApp call per sheet. This is the difference between a
// category with ~20 sheets taking ~1-2s (one HTTP call) vs ~10-20s (20
// sequential calls, each with its own fixed round-trip latency) — the
// latter was slow enough to occasionally hit Google's own timeout for
// serving the web app request. Requires the Sheets Advanced Service
// (see appsscript.json).
function batchGetSheetValues_(sheetNames) {
  if (!sheetNames || sheetNames.length === 0) return {};
  const ssId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const ranges = sheetNames.map(function (name) {
    return "'" + name.replace(/'/g, "''") + "'";
  });
  const response = Sheets.Spreadsheets.Values.batchGet(ssId, { ranges: ranges });
  const result = {};
  (response.valueRanges || []).forEach(function (vr, i) {
    result[sheetNames[i]] = vr.values || [];
  });
  return result;
}

// Building this list means reading quiz sheets in full just to count their
// questions. Cache it so concurrent students and repeat visits don't each
// pay that cost. getTestsForCategory() now fetches a whole category's sheets
// in one batched Sheets API call (see batchGetSheetValues_), so the cold
// path is fast enough (~1-2s) that a short TTL is fine — a newly added quiz
// sheet shows up within this long.
const TEST_LIST_CACHE_SECONDS = 300;

function getTestList() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('testList');
  if (cached) return JSON.parse(cached);

  // A single malformed/unreadable sheet shouldn't take down the whole
  // dashboard for every student — skip it and keep going.
  const tests = getQuestionSheetNames_().map(function (name) {
    try {
      const parts = splitSheetName_(name);
      const category = resolveCategory_(parts.prefix);
      if (!category) return null;
      return {
        key: name,
        label: name,
        shortLabel: parts.topic,
        category: category,
        totalQuestions: countQuestions_(name)
      };
    } catch (err) {
      return null;
    }
  }).filter(function (t) { return t && t.totalQuestions > 0; });

  cache.put('testList', JSON.stringify(tests), TEST_LIST_CACHE_SECONDS);
  return tests;
}

// Returns the test list annotated with each test's completion status for the given student,
// based on their best recorded attempt in the Quiz Results sheet.
function getTestListForStudent(token) {
  const studentId = sessionEmail_(token);
  const tests = getTestList();
  const completedMap = getCompletedTestsForStudent_(studentId);
  return tests.map(function (t) {
    const c = completedMap[t.label];
    return {
      key: t.key,
      label: t.label,
      shortLabel: t.shortLabel,
      category: t.category,
      totalQuestions: t.totalQuestions,
      completed: !!c,
      bestPct: c ? c.bestPct : null,
      bestScore: c ? c.bestScore : null,
      bestTotal: c ? c.bestTotal : null
    };
  });
}

// ---------- Lazy per-category loading ----------
// getTestList()/getTestListForStudent() scan every quiz sheet across every
// category, which is expensive with 40+ tabs. These two split that into a
// cheap dashboard-level summary (sheet names/counts only, no per-sheet
// content reads) and a per-category scan that only touches the sheets in
// the category actually being opened — the dashboard no longer pays for
// categories the student never clicks into.

// Each category's main groups are added on every call, outside the cache, so an
// admin's change shows on the student's next page load.
function getCategorySummary() {
  const map = mainGroupMap_();
  return categoryCounts_().map(function (s) {
    return { category: s.category, testCount: s.testCount, groups: map[s.category] || [] };
  });
}

function categoryCounts_() {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'categorySummary';
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const byCategory = {};
  getQuestionSheetNames_().forEach(function (name) {
    const parts = splitSheetName_(name);
    const cat = resolveCategory_(parts.prefix);
    if (!cat) return;
    byCategory[cat] = (byCategory[cat] || 0) + 1;
  });

  const summary = Object.keys(byCategory).map(function (cat) {
    return { category: cat, testCount: byCategory[cat] };
  });

  cache.put(cacheKey, JSON.stringify(summary), TEST_LIST_CACHE_SECONDS);
  return summary;
}

function getTestsForCategory(categoryName, token) {
  const studentId = sessionEmail_(token);
  const cache = CacheService.getScriptCache();
  const cacheKey = 'categoryTests_' + categoryName;
  let tests = cache.get(cacheKey);

  if (tests) {
    tests = JSON.parse(tests);
  } else {
    const sheetNames = getQuestionSheetNames_().filter(function (name) {
      const parts = splitSheetName_(name);
      return resolveCategory_(parts.prefix) === categoryName;
    });

    const dataBySheet = batchGetSheetValues_(sheetNames);

    tests = sheetNames.map(function (name) {
      try {
        const parts = splitSheetName_(name);
        return {
          key: name,
          label: name,
          shortLabel: parts.topic,
          category: categoryName,
          totalQuestions: countQuestionsFromData_(dataBySheet[name])
        };
      } catch (err) {
        return null;
      }
    }).filter(function (t) { return t && t.totalQuestions > 0; });

    cache.put(cacheKey, JSON.stringify(tests), TEST_LIST_CACHE_SECONDS);
  }

  const completedMap = getCompletedTestsForStudent_(studentId);
  return tests.map(function (t) {
    const c = completedMap[t.label];
    return {
      key: t.key,
      label: t.label,
      shortLabel: t.shortLabel,
      category: t.category,
      totalQuestions: t.totalQuestions,
      completed: !!c,
      bestPct: c ? c.bestPct : null,
      bestScore: c ? c.bestScore : null,
      bestTotal: c ? c.bestTotal : null
    };
  });
}

// This scans the entire (and ever-growing) Quiz Results sheet, so it's the
// slowest part of loading the dashboard/category view — cache each student's
// result briefly. saveResult() below clears that student's entry immediately
// so a just-finished test still shows up right away.
const COMPLETED_CACHE_SECONDS = 60;

function completedCacheKey_(studentId) {
  return 'completed_' + String(studentId || '').trim().toLowerCase();
}

function getCompletedTestsForStudent_(studentId) {
  const cache = CacheService.getScriptCache();
  const cacheKey = completedCacheKey_(studentId);
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const result = {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Quiz Results');
  if (!sheet || sheet.getLastRow() < 2) return result;

  const data = sheet.getDataRange().getValues();
  const idIn = String(studentId || '').trim().toLowerCase();

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const sid = String(row[1] || '').trim().toLowerCase();
    if (sid !== idIn) continue;
    const test = String(row[3] || '').trim();
    if (!test) continue;
    const score = Number(row[4]);
    const total = Number(row[5]);
    const pct = Number(row[6]);
    if (!result[test] || pct > result[test].bestPct) {
      result[test] = { bestScore: score, bestTotal: total, bestPct: pct };
    }
  }

  cache.put(cacheKey, JSON.stringify(result), COMPLETED_CACHE_SECONDS);
  return result;
}

// A tab's rows as quiz questions, or null if it isn't laid out as a quiz.
function parseQuestions_(data) {
  const layout = data.length ? deriveColumnLayout_(data[0]) : null;
  if (!layout) return null;

  const questions = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const question = row[layout.question];
    if (!question) continue;

    const answer = String(row[layout.answer] || '').trim().toUpperCase();
    // Skip malformed rows: multi-answer "select all that apply" items (e.g. "A,C,E")
    // aren't gradable by this single-answer A-D quiz format.
    if (!answer || answer.indexOf(',') !== -1 || ['A', 'B', 'C', 'D'].indexOf(answer) === -1) continue;

    questions.push({
      question: String(question),
      choices: {
        A: String(row[layout.A] || ''),
        B: String(row[layout.B] || ''),
        C: String(row[layout.C] || ''),
        D: String(row[layout.D] || '')
      },
      answer: answer,
      rationale: String(row[layout.rationale] || ''),
      files: layout.files === -1 ? [] : parseFiles_(row[layout.files])
    });
  }
  return questions;
}

// ---------- Mixed quiz ----------
const MIX_MAX_QUESTIONS_ = 100;
// Reading every tab would be slow, so a large choice of topics is narrowed to
// this many, picked at random each time.
const MIX_MAX_TOPICS_ = 40;

function shuffle_(list) {
  for (let i = list.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const t = list[i]; list[i] = list[j]; list[j] = t;
  }
  return list;
}

// Random questions drawn from the chosen topics, spread as evenly as the
// topics allow. Each carries the tab it came from, for mistakes and reports.
function getMixedSet(setKeys, count, token) {
  requireMember_(token);
  const allowed = {};
  topicSheetNames_().forEach(function (n) { allowed[n] = true; });
  const seen = {};
  const keys = (Array.isArray(setKeys) ? setKeys : []).filter(function (k) {
    if (!allowed[k] || seen[k]) return false;
    seen[k] = true;
    return true;
  });
  if (!keys.length) throw new Error('Please choose at least one topic.');
  const wanted = Math.max(1, Math.min(MIX_MAX_QUESTIONS_, Math.floor(Number(count)) || 25));

  const chosen = shuffle_(keys).slice(0, MIX_MAX_TOPICS_);
  const data = batchGetSheetValues_(chosen);
  const piles = chosen.map(function (name) {
    return shuffle_((parseQuestions_(data[name] || []) || []).map(function (q) { q.set = name; return q; }));
  }).filter(function (p) { return p.length; });

  const out = [];
  while (out.length < wanted && piles.some(function (p) { return p.length; })) {
    for (let i = 0; i < piles.length && out.length < wanted; i++) {
      if (piles[i].length) out.push(piles[i].pop());
    }
  }
  if (!out.length) throw new Error('No questions were found in those topics.');
  return shuffle_(out);
}

function getQuestionSet(setKey, token) {
  requireMember_(token);
  const sheetName = setKey;
  if (RESERVED_SHEETS.indexOf(sheetName) !== -1 || !SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName)) {
    throw new Error('Unknown question set: ' + setKey);
  }

  const questions = parseQuestions_(getSheet_(sheetName).getDataRange().getValues());
  if (!questions) throw new Error('Unknown question set: ' + setKey);
  return questions;
}

function saveResult(record) {
  const member = requireMember_(record && record.token);
  const test = String(record.test || '');
  const score = Number(record.score);
  const total = Number(record.total);
  if (topicSheetNames_().indexOf(test) === -1) throw new Error('Unknown test.');
  if (!(total >= 1 && total <= 2000 && score >= 0 && score <= total && score % 1 === 0 && total % 1 === 0)) {
    throw new Error('That score is not valid.');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Quiz Results');
  if (!sheet) {
    sheet = ss.insertSheet('Quiz Results');
    sheet.appendRow(['Timestamp', 'Student ID', 'Student Name', 'Test', 'Score', 'Total', 'Percentage']);
  }
  sheet.appendRow([
    new Date(),
    member.id,
    plainText_(member.name),
    test,
    score,
    total,
    Math.round(score / total * 100)
  ]);
  CacheService.getScriptCache().remove(completedCacheKey_(member.id));
  return { ok: true };
}

function getResultsSummary(adminToken) {
  requireAdmin_(adminToken);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Quiz Results');
  if (!sheet || sheet.getLastRow() < 2) return { tests: [], leaderboard: {} };

  const data = sheet.getDataRange().getValues();
  const testStats = {};          // test -> { attempts, sumPct, studentSet }
  const studentTestBest = {};    // "studentId||test" -> best record
  const studentTestAttempts = {};// "studentId||test" -> attempt count

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const timestamp = row[0];
    const studentId = String(row[1] || '').trim();
    const studentName = String(row[2] || '').trim();
    const test = String(row[3] || '').trim();
    const score = Number(row[4]);
    const total = Number(row[5]);
    const pct = Number(row[6]);
    if (!studentId || !test) continue;

    if (!testStats[test]) testStats[test] = { attempts: 0, sumPct: 0, studentSet: {} };
    testStats[test].attempts++;
    testStats[test].sumPct += pct;
    testStats[test].studentSet[studentId] = true;

    const key = studentId + '||' + test;
    studentTestAttempts[key] = (studentTestAttempts[key] || 0) + 1;

    const best = studentTestBest[key];
    if (!best || pct > best.bestPct) {
      studentTestBest[key] = {
        studentId: studentId,
        studentName: studentName,
        test: test,
        bestScore: score,
        bestTotal: total,
        bestPct: pct,
        lastDate: timestamp
      };
    }
  }

  const tests = Object.keys(testStats).map(function (test) {
    return {
      label: test,
      attempts: testStats[test].attempts,
      avgPct: Math.round(testStats[test].sumPct / testStats[test].attempts),
      uniqueStudents: Object.keys(testStats[test].studentSet).length
    };
  });

  const leaderboard = {};
  Object.keys(studentTestBest).forEach(function (key) {
    const rec = studentTestBest[key];
    rec.attempts = studentTestAttempts[key];
    rec.lastDate = rec.lastDate ? new Date(rec.lastDate).toISOString() : '';
    if (!leaderboard[rec.test]) leaderboard[rec.test] = [];
    leaderboard[rec.test].push(rec);
  });
  Object.keys(leaderboard).forEach(function (test) {
    leaderboard[test].sort(function (a, b) { return b.bestPct - a.bestPct; });
  });

  return { tests: tests, leaderboard: leaderboard };
}
