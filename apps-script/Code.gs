/**
 * MIESCOR Job Order Automation System
 * Backend API: Google Apps Script (bound to the Google Sheet that receives the Google Form responses)
 * Frontend: index.html (hosted on Vercel) calls this script's Web app URL.
 * Accounts: users sign up on the website; an admin approves them (Users tab).
 *
 * Flow:
 *   Employee submits Google Form  ->  response row lands in "Job Order Requests" sheet
 *   Website lists pending rows     ->  admin opens one, fills in processing details
 *   Submit                         ->  row is updated in the sheet + confirmation email to requester
 *
 * First-time setup: run setupSystem() once from the Apps Script editor (see README.md).
 */

// ---------------------------------------------------------------------------
// Configuration
// ---------------------------------------------------------------------------

const APP = {
  COMPANY: 'MIESCOR',
  SYSTEM_NAME: 'Job Order Automation System',
  REQUEST_SHEET: 'Job Order Requests',
  PERSONNEL_SHEET: 'Personnel',
  USERS_SHEET: 'Users',
  JO_PREFIX: 'JO',
  EMAIL_SENDER_NAME: 'MIESCOR Job Order System',
};

// Column headers. The first group is written by Google Forms (question titles),
// the second group is added by this system to the right of the form columns.
const FIELDS = {
  timestamp: 'Timestamp',
  email: 'Email Address',
  name: 'Full Name',
  employeeId: 'Employee ID',
  department: 'Department',
  contact: 'Contact Number',
  location: 'Location / Site',
  type: 'Request Type',
  description: 'Description of Work',
  preferredDate: 'Preferred Date',
  urgency: 'Urgency',
  // ---- processing columns (system) ----
  joNumber: 'JO Number',
  status: 'Status',
  priority: 'Priority',
  scheduledDate: 'Scheduled Date',
  targetDate: 'Target Completion',
  personnel: 'Assigned Personnel',
  remarks: 'Remarks',
  processedBy: 'Processed By',
  processedAt: 'Processed At',
  emailSent: 'Email Sent',
};

const FORM_FIELD_KEYS = ['timestamp', 'email', 'name', 'employeeId', 'department', 'contact',
  'location', 'type', 'description', 'preferredDate', 'urgency'];
const PROCESS_FIELD_KEYS = ['joNumber', 'status', 'priority', 'scheduledDate', 'targetDate',
  'personnel', 'remarks', 'processedBy', 'processedAt', 'emailSent'];
const DATE_ONLY_KEYS = ['preferredDate', 'scheduledDate', 'targetDate'];

const OPTIONS = {
  departments: ['Engineering', 'Operations', 'Finance', 'Human Resources', 'Information Technology',
    'Procurement', 'Safety & Quality', 'Administration'],
  requestTypes: ['Electrical', 'Mechanical', 'Civil / Structural', 'Plumbing', 'Aircon / HVAC',
    'IT / Network', 'General Maintenance'],
  urgency: ['Low', 'Medium', 'High', 'Critical'],
  statuses: ['Approved', 'In Progress', 'Completed', 'On Hold', 'Rejected'],
  priorities: ['Low', 'Medium', 'High', 'Critical'],
};

// ---------------------------------------------------------------------------
// Web API (called by the website hosted on Vercel / GitHub Pages)
//
// All calls are POST with a JSON body {action, token, ...}:
//   publicInfo                       -> form link (for the login page)
//   signup  {name,username,email,department,password}
//   login   {login,password}         -> {token, user}   (login = username or email)
//   session {token}                  -> {user} if the session is still valid
//   logout  {token}
//   data    {token}                  -> dashboard data (any approved user)
//   process {token,payload}          -> admin: update sheet + send email
//   users   {token}                  -> admin: list accounts
//   updateUser {token,email,status?,role?} -> admin: approve / reject / disable / change role
//
// Deploy as Web app with "Execute as: Me" and "Who has access: Anyone".
// Accounts live in the "Users" tab. Passwords are stored as salted hashes.
// ---------------------------------------------------------------------------

const SESSION_HOURS = 6;
const USER_FIELDS = ['Email', 'Name', 'Department', 'Role', 'Status', 'Requested At',
  'Approved By', 'Approved At', 'Last Login', 'Password Hash', 'Salt', 'Username'];
const ROLES = ['Viewer', 'Admin'];
const USER_STATUSES = ['Pending', 'Approved', 'Rejected', 'Disabled'];

function doGet() {
  return ContentService.createTextOutput(APP.COMPANY + ' ' + APP.SYSTEM_NAME + ' API is running.');
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { /* ignore */ }
  return json_(handle_(body));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(b) {
  try {
    switch (b.action) {
      case 'publicInfo':
        return { ok: true, data: { formUrl: PropertiesService.getScriptProperties().getProperty('FORM_URL') || '' } };
      case 'signup':
        return { ok: true, data: signup_(b) };
      case 'login':
        return { ok: true, data: login_(b.login || b.email, b.password) };
      case 'session':
        return { ok: true, data: { user: requireUser_(b.token) } };
      case 'logout':
        CacheService.getScriptCache().remove('sess_' + b.token);
        return { ok: true, data: {} };
      case 'data':
        return { ok: true, data: getAppData_(requireUser_(b.token)) };
      case 'process':
        requireUser_(b.token, 'Admin');
        return { ok: true, data: processJobOrder_(b.payload, requireUser_(b.token)) };
      case 'users':
        requireUser_(b.token, 'Admin');
        return { ok: true, data: { users: listUsers_() } };
      case 'updateUser':
        return { ok: true, data: { user: updateUser_(requireUser_(b.token, 'Admin'), b) } };
      default:
        return { ok: false, error: 'Unknown action.' };
    }
  } catch (err) {
    return { ok: false, code: err.code || '', error: err.message || String(err) };
  }
}

function fail_(message, code) {
  const err = new Error(message);
  err.code = code || '';
  throw err;
}

// ---------------------------------------------------------------------------
// Accounts
// ---------------------------------------------------------------------------

/** Returns the Users sheet, creating it (with dropdowns) the first time. */
function getUsersSheet_() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(APP.USERS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP.USERS_SHEET);
    sh.getRange(1, 1, 1, USER_FIELDS.length).setValues([USER_FIELDS]).setFontWeight('bold').setBackground('#e8f0fe');
    sh.setFrozenRows(1);
    const role = SpreadsheetApp.newDataValidation().requireValueInList(ROLES, true).build();
    const status = SpreadsheetApp.newDataValidation().requireValueInList(USER_STATUSES, true).build();
    sh.getRange(2, USER_FIELDS.indexOf('Role') + 1, 999, 1).setDataValidation(role);
    sh.getRange(2, USER_FIELDS.indexOf('Status') + 1, 999, 1).setDataValidation(status);
    sh.setColumnWidth(1, 220);
    sh.hideColumns(USER_FIELDS.indexOf('Password Hash') + 1, 2);
  }
  const uCol = USER_FIELDS.indexOf('Username') + 1;
  if (sh.getRange(1, uCol).getValue() !== 'Username') {
    sh.getRange(1, uCol).setValue('Username').setFontWeight('bold').setBackground('#e8f0fe');
  }
  return sh;
}

/** Run once from the editor if you want to create the Users tab right away. */
function setupAccounts() {
  getUsersSheet_();
  Logger.log('Users tab ready. Sign up on the website, then set your row to Role = Admin and Status = Approved.');
}

function readUsers_() {
  const sh = getUsersSheet_();
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, USER_FIELDS.length).getValues()
    .map(function (r, i) {
      const u = { row: i + 2 };
      USER_FIELDS.forEach(function (f, j) { u[f] = r[j]; });
      return u;
    })
    .filter(function (u) { return u.Email; });
}

function findUser_(email) {
  email = normEmail_(email);
  return readUsers_().filter(function (u) { return normEmail_(u.Email) === email; })[0] || null;
}

/** Finds a user by username or email. */
function findLogin_(login) {
  const key = normEmail_(login);
  return readUsers_().filter(function (u) {
    return normEmail_(u.Email) === key || normEmail_(u.Username) === key;
  })[0] || null;
}

function normEmail_(s) { return String(s || '').trim().toLowerCase(); }

function publicUser_(u) {
  const iso = function (d) { return d instanceof Date ? d.toISOString() : (d || ''); };
  return {
    email: u.Email, username: u.Username || String(u.Email).split('@')[0], name: u.Name, department: u.Department, role: u.Role || 'Viewer', status: u.Status || 'Pending',
    requestedAt: iso(u['Requested At']), approvedBy: u['Approved By'] || '', approvedAt: iso(u['Approved At']),
    lastLogin: iso(u['Last Login']),
  };
}

function hashPassword_(password, salt) {
  let h = salt + '|' + password;
  for (let i = 0; i < 200; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + '|' + salt, Utilities.Charset.UTF_8));
  }
  return h;
}

function signup_(b) {
  const name = String(b.name || '').trim();
  const username = String(b.username || '').trim();
  const email = normEmail_(b.email);
  const department = String(b.department || '').trim();
  const password = String(b.password || '');
  if (!name) fail_('Please enter your full name.');
  if (!/^[A-Za-z0-9._]{3,20}$/.test(username)) fail_('Username must be 3-20 characters: letters, numbers, dots or underscores.');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) fail_('Please enter a valid email address.');
  if (password.length < 8) fail_('Password must be at least 8 characters.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (findUser_(email)) fail_('An account with this email already exists.');
    if (findLogin_(username)) fail_('That username is already taken.');
    const salt = Utilities.getUuid();
    const row = {};
    row['Email'] = email; row['Username'] = username; row['Name'] = name; row['Department'] = department;
    row['Role'] = 'Viewer'; row['Status'] = 'Pending'; row['Requested At'] = new Date();
    row['Password Hash'] = hashPassword_(password, salt); row['Salt'] = salt;
    getUsersSheet_().appendRow(USER_FIELDS.map(function (f) { return row[f] !== undefined ? row[f] : ''; }));
  } finally {
    lock.releaseLock();
  }
  notifyAdminsOfSignup_(name + ' (@' + username + ')', email, department);
  return { message: 'Account created. An administrator needs to approve it before you can log in.' };
}

function login_(login, password) {
  const u = findLogin_(login);
  if (!u || hashPassword_(String(password || ''), String(u.Salt)) !== u['Password Hash']) {
    Utilities.sleep(1200); // slows down password guessing
    fail_('Incorrect username/email or password.', 'LOGIN');
  }
  if (u.Status === 'Pending') fail_('Your account is waiting for administrator approval.', 'PENDING');
  if (u.Status !== 'Approved') fail_('Your account has been ' + String(u.Status || 'disabled').toLowerCase() + '. Please contact an administrator.', 'BLOCKED');

  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put('sess_' + token, normEmail_(u.Email), SESSION_HOURS * 3600);
  getUsersSheet_().getRange(u.row, USER_FIELDS.indexOf('Last Login') + 1).setValue(new Date());
  return { token: token, user: publicUser_(u) };
}

/** Returns the logged-in user (re-checked against the Users tab on every call). */
function requireUser_(token, role) {
  const email = token ? CacheService.getScriptCache().get('sess_' + token) : null;
  if (!email) fail_('Your session has expired. Please log in again.', 'AUTH');
  const u = findUser_(email);
  if (!u || u.Status !== 'Approved') {
    CacheService.getScriptCache().remove('sess_' + token);
    fail_('Your account is no longer active.', 'AUTH');
  }
  if (role === 'Admin' && u.Role !== 'Admin') fail_('Only administrators can do this.', 'FORBIDDEN');
  return publicUser_(u);
}

function listUsers_() {
  return readUsers_().map(publicUser_).sort(function (a, b) { return String(b.requestedAt).localeCompare(String(a.requestedAt)); });
}

function updateUser_(admin, b) {
  const u = findUser_(b.email);
  if (!u) fail_('User not found.');
  const isSelf = normEmail_(u.Email) === normEmail_(admin.email);
  if (isSelf && ((b.status && b.status !== 'Approved') || (b.role && b.role !== 'Admin'))) {
    fail_('You cannot disable or demote your own account.');
  }
  if (b.status && USER_STATUSES.indexOf(b.status) === -1) fail_('Invalid status.');
  if (b.role && ROLES.indexOf(b.role) === -1) fail_('Invalid role.');

  const sh = getUsersSheet_();
  const col = function (f) { return USER_FIELDS.indexOf(f) + 1; };
  const before = u.Status;
  if (b.role) sh.getRange(u.row, col('Role')).setValue(b.role);
  if (b.status) {
    sh.getRange(u.row, col('Status')).setValue(b.status);
    if (b.status === 'Approved' && before !== 'Approved') {
      sh.getRange(u.row, col('Approved By')).setValue(admin.email);
      sh.getRange(u.row, col('Approved At')).setValue(new Date());
    }
  }
  SpreadsheetApp.flush();
  const updated = findUser_(u.Email);
  if (b.status && b.status !== before && (b.status === 'Approved' || b.status === 'Rejected')) {
    try { sendAccountEmail_(updated); } catch (err) { /* email is best effort */ }
  }
  return publicUser_(updated);
}

function notifyAdminsOfSignup_(name, email, department) {
  const admins = readUsers_().filter(function (u) { return u.Role === 'Admin' && u.Status === 'Approved'; })
    .map(function (u) { return u.Email; });
  if (!admins.length) return;
  try {
    MailApp.sendEmail({
      to: admins.join(','),
      subject: 'New account request: ' + name,
      htmlBody: emailShell_('New account request',
        '<p style="margin:0 0 12px">' + esc_(name) + ' (' + esc_(email) + (department ? ', ' + esc_(department) : '') +
        ') created an account and is waiting for approval.</p><p style="margin:0">Open the website and go to <b>User Accounts</b> to approve or reject it.</p>'),
      name: APP.EMAIL_SENDER_NAME,
    });
  } catch (err) { /* best effort */ }
}

function sendAccountEmail_(u) {
  const approved = u.Status === 'Approved';
  MailApp.sendEmail({
    to: u.Email,
    subject: approved ? 'Your account has been approved' : 'Your account request was not approved',
    htmlBody: emailShell_(approved ? 'Your account has been approved' : 'Your account request was not approved',
      '<p style="margin:0 0 12px">Hi ' + esc_(u.Name) + ',</p>' +
      (approved
        ? '<p style="margin:0">You can now log in to the ' + APP.SYSTEM_NAME + ' with your username <b>' + esc_(u.Username || u.Email) + '</b> and your password. Your role: <b>' + esc_(u.Role) + '</b>.</p>'
        : '<p style="margin:0">An administrator did not approve your account request. Please contact your administrator if you think this is a mistake.</p>')),
    name: APP.EMAIL_SENDER_NAME,
  });
}

function emailShell_(title, inner) {
  return '<div style="background:#f3f5f9;padding:24px;font-family:Segoe UI,Arial,sans-serif">' +
    '<div style="max-width:560px;margin:0 auto;background:#fff;border-radius:12px;overflow:hidden;border:1px solid #e3e7ee">' +
    '<div style="background:#0b2545;padding:18px 24px;color:#fff;font-weight:700">' + APP.COMPANY +
    ' <span style="color:#f7a440">•</span> <span style="font-weight:400">' + APP.SYSTEM_NAME + '</span></div>' +
    '<div style="padding:24px;font-size:14px;color:#374151;line-height:1.5"><h2 style="margin:0 0 12px;font-size:19px;color:#111827">' +
    esc_(title) + '</h2>' + inner + '</div></div></div>';
}

function esc_(s) {
  return String(s === undefined || s === null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Everything the dashboard needs in one call. */
function getAppData_(user) {
  const sheet = getRequestSheet_();
  const props = PropertiesService.getScriptProperties();
  const admin = user.role === 'Admin';
  return {
    user: user,
    admin: admin,
    pendingUsers: admin ? readUsers_().filter(function (u) { return u.Status === 'Pending'; }).length : 0,
    requests: readRequests_(sheet),
    personnel: readPersonnel_(),
    options: OPTIONS,
    formUrl: props.getProperty('FORM_URL') || '',
    sheetUrl: admin ? sheet.getParent().getUrl() : '',
    serverTime: new Date().toISOString(),
  };
}

/**
 * Process (or update) a job order.
 * @param {Object} p {row, timestamp, status, priority, scheduledDate, targetDate,
 *                    personnel, remarks, sendEmail}
 */
function processJobOrder_(p, admin) {
  if (!p || !p.row) throw new Error('Missing request reference.');
  if (OPTIONS.statuses.indexOf(p.status) === -1) throw new Error('Please choose a valid status.');
  if (!p.personnel && p.status !== 'Rejected') throw new Error('Please assign personnel.');
  if (!p.scheduledDate && p.status !== 'Rejected') throw new Error('Please set a scheduled date.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getRequestSheet_();
    const map = getHeaderMap_(sheet);
    const row = Number(p.row);
    if (row < 2 || row > sheet.getLastRow()) throw new Error('Request no longer exists in the sheet.');

    const lastCol = sheet.getLastColumn();
    const values = sheet.getRange(row, 1, 1, lastCol).getValues()[0];

    // Guard against the sheet being sorted/edited while the form was open.
    const ts = values[map[FIELDS.timestamp]];
    if (p.timestamp && ts instanceof Date && ts.toISOString() !== p.timestamp) {
      throw new Error('The sheet changed while you were editing. Please refresh and try again.');
    }

    const joNumber = values[map[FIELDS.joNumber]] || nextJoNumber_(sheet, map);
    const updates = {
      joNumber: joNumber,
      status: p.status,
      priority: p.priority || '',
      scheduledDate: parseDate_(p.scheduledDate),
      targetDate: parseDate_(p.targetDate),
      personnel: p.personnel || '',
      remarks: p.remarks || '',
      processedBy: (admin && admin.email) || Session.getEffectiveUser().getEmail(),
      processedAt: new Date(),
    };
    Object.keys(updates).forEach(function (key) {
      values[map[FIELDS[key]]] = updates[key];
    });

    // Send the confirmation email.
    let emailResult = 'Not sent';
    if (p.sendEmail !== false) {
      const request = rowToObject_(values, map, row);
      try {
        sendConfirmationEmail_(request);
        emailResult = 'Sent ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
      } catch (err) {
        emailResult = 'Failed: ' + err.message;
      }
    }
    values[map[FIELDS.emailSent]] = emailResult;

    // Write only the processing columns back (never touch the form's own columns).
    PROCESS_FIELD_KEYS.forEach(function (key) {
      const col = map[FIELDS[key]];
      sheet.getRange(row, col + 1).setValue(values[col]);
    });
    SpreadsheetApp.flush();

    return {
      request: rowToObject_(values, map, row),
      emailSent: emailResult.indexOf('Sent') === 0,
      emailMessage: emailResult,
    };
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// Sheet helpers
// ---------------------------------------------------------------------------

function getSpreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function getRequestSheet_() {
  const sheet = getSpreadsheet_().getSheetByName(APP.REQUEST_SHEET);
  if (!sheet) throw new Error('Sheet "' + APP.REQUEST_SHEET + '" not found. Run setupSystem() first.');
  return sheet;
}

/** Returns {headerText: zeroBasedColumnIndex}, adding any missing processing columns. */
function getHeaderMap_(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  let headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const missing = PROCESS_FIELD_KEYS.map(function (k) { return FIELDS[k]; })
    .filter(function (h) { return headers.indexOf(h) === -1; });
  if (missing.length) {
    const start = headers.filter(String).length + 1;
    sheet.getRange(1, start, 1, missing.length).setValues([missing])
      .setFontWeight('bold').setBackground('#fff4e5');
    headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(String);
  }
  const map = {};
  headers.forEach(function (h, i) { if (h) map[h] = i; });
  return map;
}

function readRequests_(sheet) {
  const map = getHeaderMap_(sheet);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  const out = [];
  values.forEach(function (r, i) {
    if (!r[map[FIELDS.timestamp]]) return; // skip blank rows
    out.push(rowToObject_(r, map, i + 2));
  });
  return out;
}

function rowToObject_(r, map, rowNumber) {
  const tz = Session.getScriptTimeZone();
  const obj = { row: rowNumber };
  Object.keys(FIELDS).forEach(function (key) {
    const idx = map[FIELDS[key]];
    let v = idx === undefined ? '' : r[idx];
    if (v instanceof Date) {
      v = DATE_ONLY_KEYS.indexOf(key) > -1 ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v.toISOString();
    }
    obj[key] = v === null || v === undefined ? '' : v;
  });
  obj.status = obj.status || 'Pending';
  return obj;
}

function readPersonnel_() {
  const sheet = getSpreadsheet_().getSheetByName(APP.PERSONNEL_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) { return { name: String(r[0]), role: String(r[1]), specialization: String(r[2]) }; });
}

function nextJoNumber_(sheet, map) {
  const year = new Date().getFullYear();
  const prefix = APP.JO_PREFIX + '-' + year + '-';
  let max = 0;
  if (sheet.getLastRow() >= 2) {
    sheet.getRange(2, map[FIELDS.joNumber] + 1, sheet.getLastRow() - 1, 1).getValues()
      .forEach(function (r) {
        const s = String(r[0]);
        if (s.indexOf(prefix) === 0) max = Math.max(max, parseInt(s.slice(prefix.length), 10) || 0);
      });
  }
  return prefix + ('0000' + (max + 1)).slice(-4);
}

function parseDate_(s) {
  if (!s) return '';
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : s;
}

// ---------------------------------------------------------------------------
// Email
// ---------------------------------------------------------------------------

function sendConfirmationEmail_(req) {
  if (!req.email) throw new Error('Requester has no email address.');

  const headline = {
    'Approved': 'Your job order request has been approved',
    'In Progress': 'Work on your job order has started',
    'Completed': 'Your job order has been completed',
    'On Hold': 'Your job order is on hold',
    'Rejected': 'Your job order request could not be approved',
  }[req.status] || 'Your job order has been updated';

  const fmt = function (d) {
    if (!d) return '—';
    const m = String(d).match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? Utilities.formatDate(new Date(+m[1], +m[2] - 1, +m[3]), Session.getScriptTimeZone(), 'MMMM d, yyyy') : String(d);
  };
  const esc = function (s) {
    return String(s === undefined || s === null || s === '' ? '—' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  };
  const row = function (label, value) {
    return '<tr><td style="padding:8px 12px;color:#5b6475;font-size:13px;width:42%;border-bottom:1px solid #eef0f4">' +
      label + '</td><td style="padding:8px 12px;color:#111827;font-size:13px;font-weight:600;border-bottom:1px solid #eef0f4">' +
      value + '</td></tr>';
  };

  const html =
    '<div style="background:#f3f5f9;padding:24px;font-family:Segoe UI,Arial,sans-serif">' +
    '<div style="max-width:600px;margin:0 auto;background:#ffffff;border-radius:12px;overflow:hidden;border:1px solid #e3e7ee">' +
    '<div style="background:#0b2545;padding:20px 24px;color:#ffffff">' +
    '<div style="font-size:18px;font-weight:700;letter-spacing:.5px">' + APP.COMPANY +
    ' <span style="color:#f7a440">•</span> <span style="font-weight:400;font-size:14px">' + APP.SYSTEM_NAME + '</span></div></div>' +
    '<div style="padding:24px">' +
    '<p style="margin:0 0 6px;font-size:13px;color:#5b6475">Job Order No. <b style="color:#0b2545">' + esc(req.joNumber) + '</b></p>' +
    '<h2 style="margin:0 0 14px;font-size:20px;color:#111827">' + esc(headline) + '</h2>' +
    '<p style="margin:0 0 18px;font-size:14px;color:#374151;line-height:1.5">Hi ' + esc(req.name) +
    ', this is to confirm that your job order request submitted on ' + esc(fmtTimestamp_(req.timestamp)) +
    ' has been processed. Please see the details below.</p>' +
    '<table style="width:100%;border-collapse:collapse;border:1px solid #eef0f4;border-radius:8px">' +
    row('Status', esc(req.status)) +
    row('Request Type', esc(req.type)) +
    row('Location / Site', esc(req.location)) +
    row('Description', esc(req.description)) +
    row('Priority', esc(req.priority)) +
    row('Scheduled Date', esc(fmt(req.scheduledDate))) +
    row('Target Completion', esc(fmt(req.targetDate))) +
    row('Assigned Personnel', esc(req.personnel)) +
    row('Remarks', esc(req.remarks)) +
    '</table>' +
    '<p style="margin:18px 0 0;font-size:12px;color:#6b7280;line-height:1.5">This is an automated message from the ' +
    APP.COMPANY + ' ' + APP.SYSTEM_NAME + '. For concerns, please reply to this email and reference your Job Order No.</p>' +
    '</div></div></div>';

  MailApp.sendEmail({
    to: req.email,
    subject: '[' + req.joNumber + '] ' + headline,
    htmlBody: html,
    name: APP.EMAIL_SENDER_NAME,
  });
}

function fmtTimestamp_(iso) {
  if (!iso) return '—';
  return Utilities.formatDate(new Date(iso), Session.getScriptTimeZone(), 'MMMM d, yyyy h:mm a');
}

// ---------------------------------------------------------------------------
// One-time setup: creates the Google Form, links it to this sheet,
// adds the processing columns, a Personnel sheet and dummy data.
// Run from the editor: select setupSystem -> Run.
// ---------------------------------------------------------------------------

function setupSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this script from the Google Sheet (Extensions > Apps Script).');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());

  if (ss.getSheetByName(APP.REQUEST_SHEET)) {
    throw new Error('"' + APP.REQUEST_SHEET + '" already exists. Delete it (and unlink its form) to run setup again.');
  }

  // 1) Google Form
  const form = FormApp.create(APP.COMPANY + ' Job Order Request Form');
  form.setDescription('Submit a job order request. You will receive a confirmation email once it has been processed.');
  try { form.setCollectEmail(true); } catch (e) { /* older/newer API differences */ }
  form.addTextItem().setTitle(FIELDS.name).setRequired(true);
  form.addTextItem().setTitle(FIELDS.employeeId).setRequired(true);
  form.addListItem().setTitle(FIELDS.department).setChoiceValues(OPTIONS.departments).setRequired(true);
  form.addTextItem().setTitle(FIELDS.contact).setRequired(true);
  form.addTextItem().setTitle(FIELDS.location).setRequired(true);
  form.addListItem().setTitle(FIELDS.type).setChoiceValues(OPTIONS.requestTypes).setRequired(true);
  form.addParagraphTextItem().setTitle(FIELDS.description).setRequired(true);
  form.addDateItem().setTitle(FIELDS.preferredDate).setRequired(false);
  form.addMultipleChoiceItem().setTitle(FIELDS.urgency).setChoiceValues(OPTIONS.urgency).setRequired(true);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  Utilities.sleep(2000);

  // 2) Find + rename the response sheet the form just created
  let sheet = null;
  ss.getSheets().forEach(function (s) { if (!sheet && s.getFormUrl()) sheet = s; });
  if (!sheet) throw new Error('Could not find the form response sheet. Try running setupSystem() again.');
  sheet.setName(APP.REQUEST_SHEET);

  // Make sure the form headers exist (Forms normally writes them immediately)
  const formHeaders = FORM_FIELD_KEYS.map(function (k) { return FIELDS[k]; });
  if (!sheet.getRange(1, 1).getValue()) {
    sheet.getRange(1, 1, 1, formHeaders.length).setValues([formHeaders]);
  }
  const map = getHeaderMap_(sheet); // adds processing columns
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, sheet.getLastColumn()).setFontWeight('bold');

  // 3) Personnel sheet
  let ps = ss.getSheetByName(APP.PERSONNEL_SHEET) || ss.insertSheet(APP.PERSONNEL_SHEET);
  ps.clear();
  ps.getRange(1, 1, 1, 3).setValues([['Name', 'Role', 'Specialization']]).setFontWeight('bold');
  ps.getRange(2, 1, DUMMY_PERSONNEL.length, 3).setValues(DUMMY_PERSONNEL);
  ps.setFrozenRows(1);
  ps.autoResizeColumns(1, 3);

  // 4) Dummy requests
  seedDummyRequests_(sheet, map);

  // 5) Clean up the default empty sheet
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  props.setProperty('FORM_URL', form.getPublishedUrl());
  props.setProperty('FORM_EDIT_URL', form.getEditUrl());

  Logger.log('Setup complete.');
  Logger.log('Form (share with employees): ' + form.getPublishedUrl());
  Logger.log('Form (edit): ' + form.getEditUrl());
  getUsersSheet_();
  Logger.log('Next: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).');
  Logger.log('Then sign up on the website and set your row in the Users tab to Role = Admin, Status = Approved.');
}

const DUMMY_PERSONNEL = [
  ['Engr. Ramon Villanueva', 'Electrical Engineer', 'Electrical'],
  ['Mark Anthony Dizon', 'Electrician', 'Electrical'],
  ['Joel Santiago', 'Mechanical Technician', 'Mechanical'],
  ['Engr. Patricia Lim', 'Civil Engineer', 'Civil / Structural'],
  ['Rodel Manalo', 'Plumber', 'Plumbing'],
  ['Arnel Bautista', 'HVAC Technician', 'Aircon / HVAC'],
  ['Kevin Ong', 'Network Administrator', 'IT / Network'],
  ['Danilo Ramos', 'Maintenance Staff', 'General Maintenance'],
];

/**
 * Run from the editor to delete ALL job order requests (the 14 samples and
 * any test submissions). The column headers and the Google Form stay.
 */
function clearAllRequests() {
  const sheet = getRequestSheet_();
  const n = sheet.getLastRow() - 1;
  if (n > 0) sheet.deleteRows(2, n);
  Logger.log('Deleted ' + Math.max(n, 0) + ' request row(s).');
}

/**
 * Run from the editor to delete the sample personnel. Then type your real
 * personnel into the Personnel tab (Name, Role, Specialization).
 */
function clearPersonnel() {
  const ps = getSpreadsheet_().getSheetByName(APP.PERSONNEL_SHEET);
  const n = ps ? ps.getLastRow() - 1 : 0;
  if (n > 0) ps.deleteRows(2, n);
  Logger.log('Deleted ' + Math.max(n, 0) + ' personnel row(s). Add your real personnel in the Personnel tab.');
}

/**
 * Adds realistic sample requests. Requester emails are "plus" aliases of YOUR
 * account (e.g. you+jdelacruz@gmail.com) so confirmation emails land in your
 * own inbox during the demo.
 */
function seedDummyRequests_(sheet, map) {
  const me = Session.getEffectiveUser().getEmail() || 'demo@example.com';
  const at = me.indexOf('@');
  const alias = function (tag) { return me.slice(0, at) + '+' + tag + me.slice(at); };

  // [daysAgo, hour, name, empId, dept, contact, location, type, description, preferredInDays, urgency, status, personnel, priority, remarks]
  const rows = [
    [0, 9, 'Juan Dela Cruz', 'EMP-10231', 'Operations', '0917 123 4567', 'Main Office – 3rd Floor', 'Electrical', 'Flickering ceiling lights along the operations hallway. Two fixtures already busted.', 2, 'Medium'],
    [0, 8, 'Maria Clara Santos', 'EMP-10452', 'Finance', '0918 234 5678', 'Main Office – 2nd Floor', 'Aircon / HVAC', 'Split-type aircon in the Finance room is leaking water onto the carpet.', 1, 'High'],
    [1, 15, 'Jose Rizalino Cruz', 'EMP-10877', 'Information Technology', '0919 345 6789', 'Server Room', 'IT / Network', 'Network switch in rack 2 keeps rebooting; intermittent connectivity on 3F.', 0, 'Critical'],
    [1, 10, 'Angelica Reyes', 'EMP-11003', 'Human Resources', '0920 456 7890', 'Main Office – Ground Floor', 'Plumbing', 'Clogged sink in the ground floor pantry.', 3, 'Low'],
    [2, 13, 'Paolo Mendoza', 'EMP-10566', 'Engineering', '0921 567 8901', 'Warehouse A', 'Mechanical', 'Roll-up door motor in Warehouse A makes grinding noise and stops halfway.', 2, 'High'],
    [3, 11, 'Kristine Aquino', 'EMP-10719', 'Procurement', '0922 678 9012', 'Main Office – 2nd Floor', 'General Maintenance', 'Request to repaint the procurement office wall and fix two loose cabinet hinges.', 7, 'Low'],
    [4, 14, 'Ricardo Gomez', 'EMP-10144', 'Safety & Quality', '0923 789 0123', 'Motor Pool', 'Civil / Structural', 'Cracks on the motor pool ramp; potential tripping hazard.', 5, 'Medium', 'Approved', 'Engr. Patricia Lim', 'Medium', 'Site inspection scheduled before repair.'],
    [5, 9, 'Liza Fernandez', 'EMP-10988', 'Administration', '0924 890 1234', 'Main Office – Lobby', 'Electrical', 'Replace the busted emergency light at the lobby exit.', 2, 'High', 'Completed', 'Mark Anthony Dizon', 'High', 'Emergency light replaced and tested.'],
    [6, 16, 'Benjamin Torres', 'EMP-10322', 'Operations', '0925 901 2345', 'Substation Building', 'Electrical', 'Thermal scan showed hot spot on panel board PB-3.', 1, 'Critical', 'In Progress', 'Engr. Ramon Villanueva', 'Critical', 'Load transferred; awaiting replacement breaker.'],
    [8, 10, 'Catherine Uy', 'EMP-10601', 'Finance', '0926 012 3456', 'Main Office – 2nd Floor', 'IT / Network', 'Set up a network printer for the Finance team.', 4, 'Medium', 'Completed', 'Kevin Ong', 'Low', 'Printer installed and shared to Finance group.'],
    [9, 13, 'Ernesto Navarro', 'EMP-10245', 'Engineering', '0927 123 4560', 'Warehouse B', 'Aircon / HVAC', 'Exhaust fan in Warehouse B not working.', 3, 'Medium', 'Completed', 'Arnel Bautista', 'Medium', 'Replaced capacitor. Fan running normally.'],
    [11, 8, 'Grace Villareal', 'EMP-10833', 'Human Resources', '0928 234 5601', 'Training Room', 'General Maintenance', 'Replace broken chairs and fix projector screen in the training room.', 6, 'Low', 'On Hold', 'Danilo Ramos', 'Low', 'Waiting for procurement of new chairs.'],
    [13, 15, 'Noel Castillo', 'EMP-10477', 'Operations', '0929 345 6012', 'Main Office – 3rd Floor', 'Plumbing', 'Leaking pipe under the 3F comfort room sink.', 1, 'High', 'Completed', 'Rodel Manalo', 'High', 'Pipe fitting replaced.'],
    [15, 11, 'Sheila Marquez', 'EMP-10699', 'Procurement', '0930 456 0123', 'Main Office – 2nd Floor', 'Mechanical', 'Request to install additional shelving in the supply room.', 10, 'Low', 'Rejected', '', 'Low', 'Out of scope for maintenance; please coordinate with Admin for furniture requests.'],
  ];

  const now = new Date();
  const width = sheet.getLastColumn();
  let jo = 0;
  // Oldest first, like real form responses (also keeps JO numbers in date order)
  const out = rows.slice().reverse().map(function (d) {
    // never in the future: N days ago, a few hours before "now"
    const ts = new Date(now.getTime() - (d[0] * 24 + (d[1] % 6) + 1) * 3600e3 - Math.floor(Math.random() * 50) * 60e3);
    const pref = new Date(ts.getFullYear(), ts.getMonth(), ts.getDate() + d[9]);
    const r = new Array(width).fill('');
    const set = function (key, v) { r[map[FIELDS[key]]] = v; };
    const tag = d[2].toLowerCase().replace(/[^a-z ]/g, '').split(' ');
    set('timestamp', ts);
    set('email', alias(tag[0].charAt(0) + tag[tag.length - 1]));
    set('name', d[2]); set('employeeId', d[3]); set('department', d[4]); set('contact', d[5]);
    set('location', d[6]); set('type', d[7]); set('description', d[8]); set('preferredDate', pref); set('urgency', d[10]);
    if (d[11]) {
      jo++;
      const processed = new Date(ts.getTime() + 3 * 3600 * 1000);
      set('joNumber', APP.JO_PREFIX + '-' + now.getFullYear() + '-' + ('0000' + jo).slice(-4));
      set('status', d[11]); set('personnel', d[12]); set('priority', d[13]); set('remarks', d[14]);
      set('scheduledDate', d[11] === 'Rejected' ? '' : pref);
      set('targetDate', d[11] === 'Rejected' ? '' : new Date(pref.getTime() + 2 * 86400000));
      set('processedBy', Session.getEffectiveUser().getEmail());
      set('processedAt', processed);
      set('emailSent', 'Sample data (no email)');
    }
    return r;
  });
  sheet.getRange(2, 1, out.length, width).setValues(out);
}
