/**
 * Eagan Tech Careers backend (Google Apps Script)
 * ------------------------------------------------
 * Paste this whole file into Extensions > Apps Script of a Google Sheet,
 * add a Script property ADMIN_PASSWORD, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Full steps are in careers/SETUP.md.
 *
 * What it does
 *  - Stores job openings in the "Jobs" tab of the sheet.
 *  - Serves the open jobs to the Careers page (eagantech.in/#careers).
 *  - Lets the admin page (eagantech.in/admin.html) add, edit, close and delete jobs
 *    after checking the admin password here, on Google's side.
 *  - Receives applications: saves the CV / cover letter to a private Google Drive
 *    folder, logs the application in the "Applications" tab and emails it, with the
 *    files attached, to NOTIFY_EMAIL.
 */

var NOTIFY_EMAIL = 'digital@eagantech.in';
var FOLDER_NAME = 'Eagan Tech - Job Applications';
var MAX_FILE_BYTES = 5 * 1024 * 1024;           // 5 MB per file
var ALLOWED_EXT = ['pdf', 'doc', 'docx'];
var SESSION_SECONDS = 6 * 60 * 60;              // admin stays signed in for 6 hours
var MAX_LOGIN_FAILS = 10;                       // then logins pause for 15 minutes

var JOB_COLS = ['id', 'status', 'title', 'department', 'location', 'type', 'mode', 'experience', 'salary', 'closes', 'summary', 'description', 'posted', 'updated'];
var APP_COLS = ['Received', 'Position', 'Name', 'Email', 'Phone', 'Location', 'Profile link', 'Message', 'CV', 'Cover letter', 'Folder'];
var JOB_LIMITS = { title: 120, department: 80, location: 120, type: 40, mode: 40, experience: 80, salary: 120, closes: 10, summary: 400, description: 8000 };

// ---------- entry points ----------
function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'jobs';
    if (action === 'jobs') return json_({ ok: true, jobs: publicJobs_() });
    if (action === 'ping') return json_({ ok: true, ready: !!adminPassword_() });
    return json_({ ok: false, error: 'Unknown request.' });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'Server error. Please try again.' });
  }
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, error: 'Bad request.' });
  }
  try {
    switch (body.action) {
      case 'apply': return json_(apply_(body));
      case 'login': return json_(login_(body));
      case 'logout': if (body.token) cache_().remove('s_' + body.token); return json_({ ok: true });
      case 'listJobs': requireAdmin_(body); return json_({ ok: true, jobs: readJobs_() });
      case 'saveJob': requireAdmin_(body); return json_(saveJob_(body.job || {}));
      case 'deleteJob': requireAdmin_(body); return json_(deleteJob_(String(body.id || '')));
      case 'listApplications': requireAdmin_(body); return json_({ ok: true, applications: readApplications_(100) });
      default: return json_({ ok: false, error: 'Unknown request.' });
    }
  } catch (err) {
    if (err && err.userMessage) return json_({ ok: false, error: err.userMessage, auth: !!err.auth });
    console.error(err);
    return json_({ ok: false, error: 'Server error. Please try again.' });
  }
}

// ---------- jobs ----------
function publicJobs_() {
  var cached = cache_().get('publicJobs');
  if (cached) return JSON.parse(cached);
  var today = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  var jobs = readJobs_().filter(function (j) {
    return j.status === 'open' && (!j.closes || j.closes >= today);
  }).map(function (j) {
    var o = {}; JOB_COLS.forEach(function (k) { if (k !== 'status' && k !== 'updated') o[k] = j[k]; }); return o;
  });
  cache_().put('publicJobs', JSON.stringify(jobs), 300);
  return jobs;
}

function readJobs_() {
  var sh = sheet_('Jobs', JOB_COLS);
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, JOB_COLS.length).getDisplayValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) { var o = {}; JOB_COLS.forEach(function (k, i) { o[k] = String(r[i]); }); return o; })
    .sort(function (a, b) { return a.posted < b.posted ? 1 : a.posted > b.posted ? -1 : 0; });
}

function saveJob_(input) {
  var job = {};
  Object.keys(JOB_LIMITS).forEach(function (k) { job[k] = clean_(input[k], JOB_LIMITS[k]); });
  if (!job.title) return { ok: false, error: 'Please give the job a title.' };
  if (job.closes && !/^\d{4}-\d{2}-\d{2}$/.test(job.closes)) return { ok: false, error: 'Closing date must be a date.' };
  job.status = input.status === 'closed' ? 'closed' : 'open';
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_('Jobs', JOB_COLS);
    var now = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm');
    var id = String(input.id || '');
    var row = id ? findRow_(sh, id) : 0;
    if (id && !row) return { ok: false, error: 'That job no longer exists. Reload the page.' };
    if (row) {
      var old = sh.getRange(row, 1, 1, JOB_COLS.length).getDisplayValues()[0];
      job.id = id; job.posted = old[JOB_COLS.indexOf('posted')]; job.updated = now;
    } else {
      job.id = Utilities.getUuid().slice(0, 8); job.posted = now; job.updated = now;
      row = sh.getLastRow() + 1;
    }
    // the row is formatted as plain text, so nothing typed here can run as a formula
    var values = JOB_COLS.map(function (k) { return String(job[k] || ''); });
    sh.getRange(row, 1, 1, JOB_COLS.length).setNumberFormat('@').setValues([values]);
    cache_().remove('publicJobs');
    return { ok: true, job: job };
  } finally { lock.releaseLock(); }
}

function deleteJob_(id) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = sheet_('Jobs', JOB_COLS);
    var row = findRow_(sh, id);
    if (row) sh.deleteRow(row);
    cache_().remove('publicJobs');
    return { ok: true };
  } finally { lock.releaseLock(); }
}

function findRow_(sh, id) {
  var n = sh.getLastRow() - 1;
  if (n < 1 || !id) return 0;
  var ids = sh.getRange(2, 1, n, 1).getDisplayValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

// ---------- applications ----------
function apply_(b) {
  if (b.website) return { ok: true }; // spam trap filled in: pretend success
  var a = {
    position: clean_(b.position, 160), name: clean_(b.name, 120), email: clean_(b.email, 160),
    phone: clean_(b.phone, 40), location: clean_(b.location, 120), link: clean_(b.link, 300), message: clean_(b.message, 5000)
  };
  if (!a.name || !a.email || !a.phone || !a.position) return { ok: false, error: 'Please fill in the required fields.' };
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(a.email)) return { ok: false, error: 'Please enter a valid email address.' };
  if (a.link && !/^https?:\/\//i.test(a.link)) a.link = 'https://' + a.link;

  var files = [];
  var problem = '';
  [['cv', 'CV'], ['cover', 'Cover letter']].forEach(function (p) {
    var f = b[p[0]];
    if (!f || !f.data) return;
    var name = String(f.name || 'file').replace(/[\\\/:*?"<>|\r\n]+/g, '_').slice(0, 120);
    var ext = (name.split('.').pop() || '').toLowerCase();
    if (ALLOWED_EXT.indexOf(ext) < 0) { problem = p[1] + ' must be a PDF or Word file.'; return; }
    var bytes;
    try { bytes = Utilities.base64Decode(String(f.data)); } catch (err) { problem = p[1] + ' could not be read.'; return; }
    if (!bytes.length) { problem = p[1] + ' is empty.'; return; }
    if (bytes.length > MAX_FILE_BYTES) { problem = p[1] + ' is larger than 5 MB.'; return; }
    var mime = ext === 'pdf' ? 'application/pdf' : ext === 'doc' ? 'application/msword'
      : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    files.push({ label: p[1], blob: Utilities.newBlob(bytes, mime, p[1] + ' - ' + a.name + ' - ' + name) });
  });
  if (problem) return { ok: false, error: problem };
  if (!files.length) return { ok: false, error: 'Please attach your CV or cover letter.' };

  // simple flood guard: at most 5 applications per email address per hour
  var key = 'ap_' + a.email.toLowerCase();
  var count = Number(cache_().get(key) || 0);
  if (count >= 5) return { ok: false, error: 'We have already received several applications from this email. Please try again later.' };
  cache_().put(key, String(count + 1), 3600);

  var stamp = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm');
  var folder = rootFolder_().createFolder(stamp + ' - ' + a.name + ' - ' + a.position);
  var links = {};
  files.forEach(function (f) { links[f.label] = folder.createFile(f.blob).getUrl(); });

  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    sheet_('Applications', APP_COLS).appendRow([stamp, a.position, a.name, a.email, a.phone, a.location, a.link, a.message,
      links['CV'] || '', links['Cover letter'] || '', folder.getUrl()].map(safeCell_));
  } finally { lock.releaseLock(); }

  var rows = [['Position', a.position], ['Name', a.name], ['Email', a.email], ['Phone', a.phone],
    ['Location', a.location || '-'], ['Profile link', a.link || '-'], ['Received', stamp + ' IST']];
  var html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#111">' +
    '<h2 style="margin:0 0 12px">New job application: ' + esc_(a.position) + '</h2><table cellpadding="6" style="border-collapse:collapse">' +
    rows.map(function (r) { return '<tr><td style="color:#666;vertical-align:top">' + r[0] + '</td><td><b>' + esc_(r[1]) + '</b></td></tr>'; }).join('') +
    '</table><h3 style="margin:18px 0 6px">Reason / interest / message</h3><div style="white-space:pre-wrap">' + esc_(a.message || '-') + '</div>' +
    '<p style="margin-top:18px">Attached: ' + files.map(function (f) { return f.label; }).join(' and ') +
    '. Also saved in Google Drive: <a href="' + folder.getUrl() + '">open folder</a>.</p></div>';
  try {
    MailApp.sendEmail({
      to: NOTIFY_EMAIL, replyTo: a.email, name: 'Eagan Tech Careers',
      subject: 'Job application: ' + a.position + ' - ' + a.name,
      htmlBody: html, attachments: files.map(function (f) { return f.blob; })
    });
  } catch (err) {
    console.error('Email failed, application is still saved in the sheet and Drive: ' + err);
  }
  return { ok: true };
}

function readApplications_(limit) {
  var sh = sheet_('Applications', APP_COLS);
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var start = Math.max(2, sh.getLastRow() - limit + 1);
  return sh.getRange(start, 1, sh.getLastRow() - start + 1, APP_COLS.length).getDisplayValues().reverse()
    .map(function (r) { var o = {}; APP_COLS.forEach(function (k, i) { o[k] = String(r[i]).replace(/^'/, ''); }); return o; });
}

// ---------- admin sign-in ----------
function login_(b) {
  var pw = adminPassword_();
  if (!pw) return { ok: false, error: 'Admin password is not set yet. Add ADMIN_PASSWORD in the script settings.' };
  var c = cache_();
  var fails = Number(c.get('loginFails') || 0);
  if (fails >= MAX_LOGIN_FAILS) return { ok: false, error: 'Too many wrong passwords. Please wait 15 minutes and try again.' };
  if (!sameText_(String(b.password || ''), pw)) {
    c.put('loginFails', String(fails + 1), 900);
    Utilities.sleep(800);
    return { ok: false, error: 'Wrong password.' };
  }
  c.remove('loginFails');
  var token = Utilities.getUuid() + Utilities.getUuid();
  c.put('s_' + token, '1', SESSION_SECONDS);
  return { ok: true, token: token };
}

function requireAdmin_(b) {
  if (!b.token || !cache_().get('s_' + b.token)) {
    var err = new Error('auth'); err.userMessage = 'Your admin session has ended. Please sign in again.'; err.auth = true; throw err;
  }
}

function adminPassword_() {
  return String(PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD') || '').trim();
}

function sameText_(a, b) {
  var ha = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, a, Utilities.Charset.UTF_8);
  var hb = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, b, Utilities.Charset.UTF_8);
  var diff = 0;
  for (var i = 0; i < ha.length; i++) diff |= ha[i] ^ hb[i];
  return diff === 0;
}

// ---------- helpers ----------
function sheet_(name, cols) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rootFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) { /* deleted: make a new one */ } }
  var folder = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', folder.getId());
  return folder;
}

function cache_() { return CacheService.getScriptCache(); }

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').trim().slice(0, max);
}

// stop a typed value from being treated as a spreadsheet formula
function safeCell_(v) { v = String(v); return /^[=+\-@]/.test(v) ? "'" + v : v; }

function esc_(s) {
  return String(s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Optional: run this once from the editor to create the tabs and the Drive folder,
 *  and to give the script its Google permissions before deploying. */
function setup() {
  sheet_('Jobs', JOB_COLS);
  sheet_('Applications', APP_COLS);
  rootFolder_();
  MailApp.getRemainingDailyQuota();
  console.log(adminPassword_() ? 'Setup done. Admin password is set.' : 'Setup done. Now add the ADMIN_PASSWORD script property.');
}
