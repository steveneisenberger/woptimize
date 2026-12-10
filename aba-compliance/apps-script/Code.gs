/**
 * ACQ Compliance Tracker — backend for the GitHub Pages site.
 * Paste this whole file into Extensions › Apps Script of a new Google Sheet.
 * Then, back in the Sheet: Compliance Tracker menu › 1. Set up sheet, then 2. Set passwords.
 * Deploy › New deployment › Web app · Execute as: Me · Who has access: Anyone.
 *
 * Passwords live in Script Properties, never in the public website code.
 * Do not put patient names or other PHI in task notes.
 */

const FREQ_MONTHS = { M: 1, Q: 3, S: 6, A: 12 };
const FREQ_OK = ['', 'M', 'Q', 'S', 'A', 'N', 'X'];
const TASK_COLS = ['id', 'std', 'sec', 'text', 'cond', 'freq', 'owner', 'next', 'last', 'lastBy', 'lastNote', 'order', 'custom'];
const LOG_COLS = ['logId', 'at', 'taskId', 'std', 'date', 'by', 'note', 'role', 'undone', 'prev'];

/* ---------- Sheet menu ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Compliance Tracker')
    .addItem('1. Set up sheet', 'setupSheet')
    .addItem('2. Set passwords', 'setPasswords')
    .addToUi();
}

function setupSheet() {
  const ss = SpreadsheetApp.getActive();
  const ui = SpreadsheetApp.getUi();
  let t = ss.getSheetByName('Tasks');
  if (t && t.getLastRow() > 1) {
    ui.alert('The Tasks tab already has data, so nothing was changed.');
    return;
  }
  if (!t) t = ss.insertSheet('Tasks');
  let l = ss.getSheetByName('Log') || ss.insertSheet('Log');
  t.clear(); l.clear();
  t.getRange(1, 1, 1000, TASK_COLS.length).setNumberFormat('@');
  l.getRange(1, 1, 5000, LOG_COLS.length).setNumberFormat('@');
  t.getRange(1, 1, 1, TASK_COLS.length).setValues([TASK_COLS]).setFontWeight('bold');
  l.getRange(1, 1, 1, LOG_COLS.length).setValues([LOG_COLS]).setFontWeight('bold');
  const rows = SEED.map((s, i) => TASK_COLS.map(c => {
    if (c === 'order') return String(i + 1);
    if (c === 'custom') return '';
    return s[c] == null ? '' : String(s[c]);
  }));
  t.getRange(2, 1, rows.length, TASK_COLS.length).setValues(rows);
  t.setFrozenRows(1); l.setFrozenRows(1);
  t.setColumnWidth(4, 520);
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  ui.alert('Loaded ' + rows.length + ' ACQ tasks. Next: Compliance Tracker › 2. Set passwords.');
}

function setPasswords() {
  const ui = SpreadsheetApp.getUi();
  const a = ui.prompt('Admin password', 'At least 10 characters. Used on the /admin/ page.', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  const tm = ui.prompt('Team password', 'At least 8 characters. Shared by everyone who completes tasks.', ui.ButtonSet.OK_CANCEL);
  if (tm.getSelectedButton() !== ui.Button.OK) return;
  const ap = a.getResponseText().trim(), tp = tm.getResponseText().trim();
  if (ap.length < 10 || tp.length < 8 || ap === tp) {
    ui.alert('Not saved. Admin needs 10+ characters, team needs 8+, and they must be different.');
    return;
  }
  PropertiesService.getScriptProperties().setProperties({ ADMIN_PW: ap, TEAM_PW: tp });
  ui.alert('Passwords saved. To change them later, run this menu item again.');
}

/* ---------- Web API ---------- */

function doGet() {
  return json_({ ok: true, service: 'acq-tracker' });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  const role = auth_(req.pw);
  if (!role) { Utilities.sleep(800); return json_({ ok: false, error: 'bad_password' }); }
  if (req.need === 'admin' && role !== 'admin') return json_({ ok: false, error: 'bad_password' });
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    switch (req.action) {
      case 'list': return json_({ ok: true, role: role, tasks: readTasks_(), today: today_() });
      case 'history': return json_({ ok: true, rows: history_(String(req.id)) });
      case 'complete': return json_(complete_(req, role));
      case 'undo': return json_(undo_(req));
      case 'update': return role === 'admin' ? json_(update_(req)) : json_({ ok: false, error: 'admin_only' });
      case 'add': return role === 'admin' ? json_(add_(req)) : json_({ ok: false, error: 'admin_only' });
      case 'delete': return role === 'admin' ? json_(del_(req)) : json_({ ok: false, error: 'admin_only' });
      default: return json_({ ok: false, error: 'bad_action' });
    }
  } catch (err) {
    return json_({ ok: false, error: 'server', detail: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function auth_(pw) {
  const p = PropertiesService.getScriptProperties().getProperties();
  if (!p.ADMIN_PW || !p.TEAM_PW || typeof pw !== 'string' || !pw) return null;
  if (pw === p.ADMIN_PW) return 'admin';
  if (pw === p.TEAM_PW) return 'team';
  return null;
}

/* ---------- Data helpers ---------- */

function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }
function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'America/New_York'; }
function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function str_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return v == null ? '' : String(v);
}
function isDate_(s) { return typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s); }
function clip_(s, n) { return String(s == null ? '' : s).trim().slice(0, n); }
function addMonths_(iso, n) {
  const p = iso.split('-').map(Number);
  const lastDay = new Date(p[0], p[1] - 1 + n + 1, 0).getDate();
  const d = new Date(p[0], p[1] - 1 + n, Math.min(p[2], lastDay));
  return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2);
}

function readTasks_() {
  const sh = sheet_('Tasks');
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const vals = sh.getRange(2, 1, n, TASK_COLS.length).getValues();
  return vals.filter(r => r[0] !== '').map(r => {
    const o = {};
    TASK_COLS.forEach((c, i) => { o[c] = str_(r[i]); });
    o.sec = Number(o.sec) || 0; o.order = Number(o.order) || 0; o.custom = o.custom === 'yes';
    return o;
  });
}

function findRow_(id) {
  const sh = sheet_('Tasks');
  const n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return -1;
}

function setFields_(row, fields) {
  const sh = sheet_('Tasks');
  Object.keys(fields).forEach(k => {
    const c = TASK_COLS.indexOf(k);
    if (c >= 0) sh.getRange(row, c + 1).setNumberFormat('@').setValue(String(fields[k]));
  });
}

function getTask_(row) {
  const r = sheet_('Tasks').getRange(row, 1, 1, TASK_COLS.length).getValues()[0];
  const o = {}; TASK_COLS.forEach((c, i) => { o[c] = str_(r[i]); });
  return o;
}

/* ---------- Actions ---------- */

function complete_(req, role) {
  const id = String(req.id || ''), date = String(req.date || '');
  if (!isDate_(date) || date > today_()) return { ok: false, error: 'bad_date' };
  const by = clip_(req.by, 80);
  if (!by) return { ok: false, error: 'need_name' };
  const row = findRow_(id);
  if (row < 0) return { ok: false, error: 'not_found' };
  const t = getTask_(row);
  const prev = { last: t.last, next: t.next, lastBy: t.lastBy, lastNote: t.lastNote };
  const note = clip_(req.note, 500);
  const logId = 'L' + Date.now().toString(36) + Math.floor(Math.random() * 1e6).toString(36);
  const newer = !t.last || date >= t.last;
  if (newer) {
    const m = FREQ_MONTHS[t.freq];
    setFields_(row, { last: date, next: m ? addMonths_(date, m) : t.next, lastBy: by, lastNote: note });
  }
  sheet_('Log').appendRow([logId, new Date().toISOString(), id, t.std, date, by, note, role, '', JSON.stringify(newer ? prev : null)]);
  return { ok: true, logId: logId, task: getTask_(row) };
}

function undo_(req) {
  const sh = sheet_('Log');
  const n = sh.getLastRow() - 1;
  if (n < 1) return { ok: false, error: 'not_found' };
  const vals = sh.getRange(2, 1, n, LOG_COLS.length).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]) !== String(req.logId)) continue;
    const at = new Date(vals[i][1]).getTime();
    if (vals[i][8] === 'yes' || Date.now() - at > 15 * 60 * 1000) return { ok: false, error: 'too_late' };
    const prev = JSON.parse(vals[i][9] || 'null');
    const row = findRow_(String(vals[i][2]));
    if (prev && row > 0) setFields_(row, prev);
    sh.getRange(i + 2, 9).setValue('yes');
    return { ok: true };
  }
  return { ok: false, error: 'not_found' };
}

function history_(id) {
  const sh = sheet_('Log');
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, LOG_COLS.length).getValues()
    .filter(r => String(r[2]) === id && r[8] !== 'yes')
    .map(r => ({ date: str_(r[4]), by: str_(r[5]), note: str_(r[6]), at: str_(r[1]) }))
    .sort((a, b) => (b.date + b.at).localeCompare(a.date + a.at));
}

function update_(req) {
  const row = findRow_(String(req.id || ''));
  if (row < 0) return { ok: false, error: 'not_found' };
  const f = req.fields || {}, out = {};
  if ('freq' in f) { if (FREQ_OK.indexOf(f.freq) < 0) return { ok: false, error: 'bad_freq' }; out.freq = f.freq; }
  if ('owner' in f) out.owner = clip_(f.owner, 80);
  if ('next' in f) { if (f.next !== '' && !isDate_(f.next)) return { ok: false, error: 'bad_date' }; out.next = f.next; }
  if ('text' in f) { const tx = clip_(f.text, 400); if (!tx) return { ok: false, error: 'need_text' }; out.text = tx; }
  if ('freq' in out) {
    const t = getTask_(row), m = FREQ_MONTHS[out.freq];
    if (m && !('next' in out)) out.next = t.last ? addMonths_(t.last, m) : (t.next || addMonths_(today_(), m));
  }
  setFields_(row, out);
  return { ok: true, task: getTask_(row) };
}

function add_(req) {
  const a = req.task || {};
  const text = clip_(a.text, 400), std = clip_(a.std, 12);
  if (!text || !std) return { ok: false, error: 'need_text' };
  const freq = FREQ_OK.indexOf(a.freq) >= 0 ? a.freq : '';
  const m = FREQ_MONTHS[freq];
  const next = m ? (isDate_(a.next) ? a.next : addMonths_(today_(), m)) : '';
  const tasks = readTasks_();
  const order = tasks.reduce((x, t) => Math.max(x, t.order), 0) + 1;
  const id = 'c' + Date.now().toString(36);
  const sec = Number(a.sec) >= 1 && Number(a.sec) <= 9 ? Number(a.sec) : (Number(std[0]) || 1);
  const t = { id: id, std: std, sec: sec, text: text, cond: '', freq: freq, owner: clip_(a.owner, 80), next: next, last: '', lastBy: '', lastNote: '', order: order, custom: 'yes' };
  const sh = sheet_('Tasks');
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, TASK_COLS.length).setNumberFormat('@').setValues([TASK_COLS.map(c => String(t[c]))]);
  return { ok: true, id: id };
}

function del_(req) {
  const row = findRow_(String(req.id || ''));
  if (row < 0) return { ok: false, error: 'not_found' };
  if (getTask_(row).custom !== 'yes') return { ok: false, error: 'not_custom' };
  sheet_('Tasks').deleteRow(row);
  return { ok: true };
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- The 129 ACQ requirements (loaded once by "Set up sheet") ---------- */
const SEED = [
  {"id": "t101_1", "std": "1.01", "sec": 1, "text": "Organization makes their guiding principles available to staff, leadership, and the public.", "cond": ""},
  {"id": "t102_1", "std": "1.02", "sec": 1, "text": "Review and maintain business authorizations and licenses when regulations, service locations, jurisdictions, or service lines change", "cond": ""},
  {"id": "t103_1", "std": "1.03", "sec": 1, "text": "Review leadership responsibilities and organizational structure as needed", "cond": ""},
  {"id": "t103_2", "std": "1.03", "sec": 1, "text": "Conduct leadership performance evaluations", "cond": ""},
  {"id": "t104_1", "std": "1.04", "sec": 1, "text": "Update website and marketing materials to accurately reflect current services, settings, age groups, and modalities offered", "cond": ""},
  {"id": "t105_1", "std": "1.05", "sec": 1, "text": "Regularly review and update policy and procedure manuals", "cond": ""},
  {"id": "t105_2", "std": "1.05", "sec": 1, "text": "Update policies and procedures when regulatory requirements or organizational needs change", "cond": ""},
  {"id": "t105_3", "std": "1.05", "sec": 1, "text": "Train impacted employees on new or updated policies and procedures", "cond": ""},
  {"id": "t106_1", "std": "1.06", "sec": 1, "text": "Review and update employee capacity expectations based on position responsibilities and organizational needs", "cond": ""},
  {"id": "t106_2", "std": "1.06", "sec": 1, "text": "Monitor organizational capacity and communicate changes affecting patient access to services", "cond": ""},
  {"id": "t107_1", "std": "1.07", "sec": 1, "text": "Review, update, and renew contracts and agreements as necessary, ensuring all required signatures are obtained", "cond": ""},
  {"id": "t108_1", "std": "1.08", "sec": 1, "text": "Monitor and audit subcontractors and delegated functions", "cond": ""},
  {"id": "t108_2", "std": "1.08", "sec": 1, "text": "Review and update delegation policies and procedures as needed", "cond": ""},
  {"id": "t109_1", "std": "1.09", "sec": 1, "text": "Review insurance coverage to ensure it remains appropriate for organizational needs and service locations", "cond": ""},
  {"id": "t110_1", "std": "1.10", "sec": 1, "text": "Review marketing materials to ensure services and provider qualifications are accurately represented", "cond": ""},
  {"id": "t111_1", "std": "1.11", "sec": 1, "text": "Review testimonial practices to ensure compliance with privacy regulations, ethical guidelines, and informed consent requirements", "cond": ""},
  {"id": "t111_2", "std": "1.11", "sec": 1, "text": "Monitor use of patient testimonials to ensure advertising restrictions and consent requirements are followed", "cond": ""},
  {"id": "t201_1", "std": "2.01", "sec": 2, "text": "Maintain and update the organization's HR management program, including hiring, performance reviews, terminations, and employee satisfaction", "cond": ""},
  {"id": "t201_2", "std": "2.01", "sec": 2, "text": "Review and update the Employee Handbook to ensure it reflects current policies, procedures, and regulatory requirements", "cond": ""},
  {"id": "t201_3", "std": "2.01", "sec": 2, "text": "Distribute updated versions of the Employee Handbook to employees", "cond": ""},
  {"id": "t201_4", "std": "2.01", "sec": 2, "text": "Review and maintain non-discrimination and equal employment opportunity policies and ensure they are communicated to employees and applicants", "cond": ""},
  {"id": "t202_1", "std": "2.02", "sec": 2, "text": "Verify candidate qualifications, credentials, and required licenses before hiring", "cond": ""},
  {"id": "t202_2", "std": "2.02", "sec": 2, "text": "Conduct required background checks and screenings for employees and contractors", "cond": ""},
  {"id": "t202_3", "std": "2.02", "sec": 2, "text": "Ensure hiring practices comply with equal employment opportunity and applicable regulations", "cond": ""},
  {"id": "t203_1", "std": "2.03", "sec": 2, "text": "Provide and document orientation training for all new hires, including applicable training checklists", "cond": ""},
  {"id": "t203_2", "std": "2.03", "sec": 2, "text": "Provide and document ongoing staff training relevant to employee positions and regulatory requirements", "cond": ""},
  {"id": "t203_3", "std": "2.03", "sec": 2, "text": "Review training programs to ensure staff receive updated training at appropriate intervals", "cond": ""},
  {"id": "t301_1", "std": "3.01", "sec": 3, "text": "Review budgets, financial reports, and revenue cycle", "cond": ""},
  {"id": "t301_2", "std": "3.01", "sec": 3, "text": "Monitor and analyze financial KPIs (revenue, expenses, profit margins, collections, accounts receivable, and claim denials)", "cond": ""},
  {"id": "t302_1", "std": "3.02", "sec": 3, "text": "Review and update fee schedules and contracted rates as needed", "cond": ""},
  {"id": "t302_2", "std": "3.02", "sec": 3, "text": "Ensure services are billed according to the documented fee schedule", "cond": ""},
  {"id": "t303_1", "std": "3.03", "sec": 3, "text": "Ensure patients are informed of applicable financial responsibilities, including copays, deductibles, and coinsurance", "cond": ""},
  {"id": "t303_2", "std": "3.03", "sec": 3, "text": "Notify patients or caregivers in advance of any additional fees", "cond": ""},
  {"id": "t303_3", "std": "3.03", "sec": 3, "text": "Provide applicable fee schedules to patients or guardians upon request", "cond": ""},
  {"id": "t304_1", "std": "3.04", "sec": 3, "text": "Monitor collection of patient copays, coinsurance, and deductibles", "cond": ""},
  {"id": "t304_2", "std": "3.04", "sec": 3, "text": "Review and process patient financial hardship requests according to established policies", "cond": ""},
  {"id": "t304_3", "std": "3.04", "sec": 3, "text": "Monitor and return patient overpayments within 60 days or sooner when required", "cond": ""},
  {"id": "t304_4", "std": "3.04", "sec": 3, "text": "Maintain standardized payment plan policies and procedures", "cond": ""},
  {"id": "t305_1", "std": "3.05", "sec": 3, "text": "Verify and document required service authorizations before services begin", "cond": ""},
  {"id": "t305_2", "std": "3.05", "sec": 3, "text": "Monitor authorization requests and respond to concurrent and retrospective payer requests", "cond": ""},
  {"id": "t305_3", "std": "3.05", "sec": 3, "text": "Submit updated treatment plans according to payer and internal requirements to maintain authorization continuity", "cond": ""},
  {"id": "t305_4", "std": "3.05", "sec": 3, "text": "Review and appeal adverse authorization determinations when appropriate", "cond": ""},
  {"id": "t305_5", "std": "3.05", "sec": 3, "text": "Inform patients and caregivers of their appeal rights and provide supporting letters when needed", "cond": ""},
  {"id": "t401_1", "std": "4.01", "sec": 4, "text": "Maintain and review the organization's compliance program to prevent fraud, waste, and abuse", "cond": ""},
  {"id": "t401_2", "std": "4.01", "sec": 4, "text": "Conduct internal audits and implement safeguards to detect and prevent billing and compliance issues", "cond": ""},
  {"id": "t401_3", "std": "4.01", "sec": 4, "text": "Monitor compliance with applicable federal and state regulations, professional ethical codes, and health plan policies", "cond": ""},
  {"id": "t401_4", "std": "4.01", "sec": 4, "text": "Investigate detected compliance risks and noncompliance and develop preventative recommendations", "cond": ""},
  {"id": "t402_1", "std": "4.02", "sec": 4, "text": "Maintain and update HIPAA privacy and security policies, procedures, and staff training", "cond": ""},
  {"id": "t402_2", "std": "4.02", "sec": 4, "text": "Maintain safeguards, secure systems, and risk assessments to protect patient PHI", "cond": ""},
  {"id": "t402_3", "std": "4.02", "sec": 4, "text": "Maintain procedures for reporting and responding to PHI breaches and privacy violations", "cond": ""},
  {"id": "t402_4", "std": "4.02", "sec": 4, "text": "Ensure patients receive the Notice of Privacy Practices and acknowledge receipt before services begin", "cond": ""},
  {"id": "t402_5", "std": "4.02", "sec": 4, "text": "Maintain a designated Privacy and Security Officer and inform patients of their privacy rights", "cond": ""},
  {"id": "t403_1", "std": "4.03", "sec": 4, "text": "Maintain and review the organization's health and safety program", "cond": ""},
  {"id": "t403_2", "std": "4.03", "sec": 4, "text": "Investigate and respond to patient injuries, illnesses, and safety incidents", "cond": ""},
  {"id": "t403_3", "std": "4.03", "sec": 4, "text": "Investigate and respond to employee injuries, illnesses, and workplace safety incidents", "cond": ""},
  {"id": "t403_4", "std": "4.03", "sec": 4, "text": "Analyze health and safety data to identify trends and recurring concerns", "cond": ""},
  {"id": "t403_5", "std": "4.03", "sec": 4, "text": "Conduct risk assessments to identify potential health and safety risks", "cond": ""},
  {"id": "t403_6", "std": "4.03", "sec": 4, "text": "Train staff on health and safety policies and procedures", "cond": ""},
  {"id": "t403_7", "std": "4.03", "sec": 4, "text": "Monitor and maintain employee health and safety training records and certifications (e.g., CPR/BLS)", "cond": ""},
  {"id": "t403_8", "std": "4.03", "sec": 4, "text": "Review and update health and safety policies and procedures as needed", "cond": ""},
  {"id": "t404_1", "std": "4.04", "sec": 4, "text": "Review and update disaster, crisis, and emergency management plans", "cond": ""},
  {"id": "t404_2", "std": "4.04", "sec": 4, "text": "Conduct staff training on disaster, crisis, and emergency management plans", "cond": ""},
  {"id": "t404_3", "std": "4.04", "sec": 4, "text": "Review and maintain emergency response protocols and emergency contact information", "cond": ""},
  {"id": "t501_1", "std": "5.01", "sec": 5, "text": "Maintain and update credentialing records for all clinical providers", "cond": ""},
  {"id": "t501_2", "std": "5.01", "sec": 5, "text": "Track provider license, certification, and credential expiration dates and renewals", "cond": ""},
  {"id": "t501_3", "std": "5.01", "sec": 5, "text": "Complete recredentialing of existing clinical providers as required", "cond": ""},
  {"id": "t501_4", "std": "5.01", "sec": 5, "text": "Conduct primary and secondary source verification of provider credentials", "cond": ""},
  {"id": "t501_5", "std": "5.01", "sec": 5, "text": "Monitor and resolve credentialing issues, denials, and provider grievances or appeals", "cond": ""},
  {"id": "t502_1", "std": "5.02", "sec": 5, "text": "Monitor Clinical Leader credentials and ensure they remain in good standing", "cond": ""},
  {"id": "t502_2", "std": "5.02", "sec": 5, "text": "Provide ongoing professional development and training opportunities for Clinical Leaders", "cond": ""},
  {"id": "t502_3", "std": "5.02", "sec": 5, "text": "Conduct and monitor quality assurance activities across clinical operations", "cond": ""},
  {"id": "t502_4", "std": "5.02", "sec": 5, "text": "Review Clinical Leader performance and provide supervision and feedback", "cond": ""},
  {"id": "t503_1", "std": "5.03", "sec": 5, "text": "Monitor Behavior Analyst credentials and ensure they remain in good standing", "cond": ""},
  {"id": "t503_2", "std": "5.03", "sec": 5, "text": "Monitor compliance with applicable Behavior Analyst supervision requirements and documentation", "cond": ""},
  {"id": "t504_1", "std": "5.04", "sec": 5, "text": "Monitor Assistant Behavior Analyst credentials and ensure they remain in good standing", "cond": ""},
  {"id": "t504_2", "std": "5.04", "sec": 5, "text": "Maintain documentation of required supervision for Assistant Behavior Analysts", "cond": ""},
  {"id": "t505_1", "std": "5.05", "sec": 5, "text": "Track Behavior Technician credentialing requirements and ensure required credentials or qualifications are obtained within 180 days of employment", "cond": ""},
  {"id": "t505_2", "std": "5.05", "sec": 5, "text": "Monitor RBT credentials and ensure they remain in good standing", "cond": ""},
  {"id": "t505_3", "std": "5.05", "sec": 5, "text": "Ensure each Behavior Technician is assigned a qualified supervising Behavior Analyst", "cond": ""},
  {"id": "t506_1", "std": "5.06", "sec": 5, "text": "Maintain complete and accurate clinical supervision records for Assistant Behavior Analysts, Behavior Technicians, and trainees", "cond": ""},
  {"id": "t506_2", "std": "5.06", "sec": 5, "text": "Conduct ongoing evaluations of supervisee performance and competency", "cond": ""},
  {"id": "t506_3", "std": "5.06", "sec": 5, "text": "Provide ongoing supervision, feedback, training, and remediation of skill deficits", "cond": ""},
  {"id": "t506_4", "std": "5.06", "sec": 5, "text": "Ensure supervision documentation is properly transitioned or finalized when a supervisee leaves the organization", "cond": ""},
  {"id": "t601_1", "std": "6.01", "sec": 6, "text": "Review treatment progress and determine the need for continued services, modifications, transitions, or discharge.", "cond": ""},
  {"id": "t601_2", "std": "6.01", "sec": 6, "text": "Communicate with families regarding intake, insurance, staffing, scheduling, and service delays.", "cond": ""},
  {"id": "t601_3", "std": "6.01", "sec": 6, "text": "Document family communications and coordinate interpreter services when needed.", "cond": ""},
  {"id": "t601_4", "std": "6.01", "sec": 6, "text": "Maintain and communicate patient access timelines and follow up with families awaiting services.", "cond": ""},
  {"id": "t601_5", "std": "6.01", "sec": 6, "text": "Maintain evidence-based clinical practice guidelines and review them at least annually.", "cond": ""},
  {"id": "t602_1", "std": "6.02", "sec": 6, "text": "Ensure medical necessity determinations are documented and based on clinical judgment and accepted standards of care.", "cond": ""},
  {"id": "t603_1", "std": "6.03", "sec": 6, "text": "Monitor BCBA caseloads and provider capacity.", "cond": ""},
  {"id": "t603_2", "std": "6.03", "sec": 6, "text": "Adjust caseloads and clinical time based on patient needs and provider availability.", "cond": ""},
  {"id": "t603_3", "std": "6.03", "sec": 6, "text": "Monitor supervision, caregiver training, documentation, and service utilization.", "cond": ""},
  {"id": "t603_4", "std": "6.03", "sec": 6, "text": "Address provider workload concerns and implement necessary support or corrective actions.", "cond": ""},
  {"id": "t604_1", "std": "6.04", "sec": 6, "text": "Complete manual patient intake and document required information and acknowledgments in the EHR.", "cond": ""},
  {"id": "t605_1", "std": "6.05", "sec": 6, "text": "Ensure clinical assessments are individualized, evidence-based, and completed by qualified providers.", "cond": ""},
  {"id": "t606_1", "std": "6.06", "sec": 6, "text": "Develop individualized treatment plans based on assessments, patient needs, and family input.", "cond": ""},
  {"id": "t606_2", "std": "6.06", "sec": 6, "text": "Review treatment plans and progress at least every six months and update them as needed.", "cond": ""},
  {"id": "t607_1", "std": "6.07", "sec": 6, "text": "Ensure services are provided in appropriate settings (home, school, daycare, or community) that support treatment goals and meet safety requirements.", "cond": ""},
  {"id": "t607_2", "std": "6.07", "sec": 6, "text": "Ensure qualified supervisors oversee services in each setting and communicate their availability to families and staff.", "cond": ""},
  {"id": "t608_1", "std": "6.08", "sec": 6, "text": "Monitor treatment implementation through data collection, progress review, and treatment fidelity checks.", "cond": ""},
  {"id": "t609_1", "std": "6.09", "sec": 6, "text": "Coordinate care with families, healthcare providers, schools, and other relevant professionals, as appropriate.", "cond": ""},
  {"id": "t609_2", "std": "6.09", "sec": 6, "text": "Refer patients to other qualified professionals when needs fall outside the provider's scope of expertise.", "cond": ""},
  {"id": "t610_1", "std": "6.10", "sec": 6, "text": "Monitor authorized and delivered treatment hours and address underutilization or barriers to services.", "cond": ""},
  {"id": "t610_2", "std": "6.10", "sec": 6, "text": "Document efforts to resolve authorization barriers, including appeals when appropriate.", "cond": ""},
  {"id": "t611_1", "std": "6.11", "sec": 6, "text": "Maintain telehealth policies, consent, safety procedures, and provider oversight, if applicable.", "cond": ""},
  {"id": "t612_1", "std": "6.12", "sec": 6, "text": "Maintain standardized clinical documentation requirements and train staff on them.", "cond": ""},
  {"id": "t612_2", "std": "6.12", "sec": 6, "text": "Conduct periodic internal documentation audits and follow up on identified deficiencies.", "cond": ""},
  {"id": "t701_1", "std": "7.01", "sec": 7, "text": "Maintain and communicate a Patient Rights and Responsibilities Policy, including nondiscrimination protections.", "cond": ""},
  {"id": "t701_2", "std": "7.01", "sec": 7, "text": "Inform patients and caregivers of their rights and responsibilities during intake.", "cond": ""},
  {"id": "t701_3", "std": "7.01", "sec": 7, "text": "Train staff on patient rights and responsibilities before they interact with patients, caregivers, or medical records.", "cond": ""},
  {"id": "t702_1", "std": "7.02", "sec": 7, "text": "Maintain and update the Patient Handbook or Patient Packet to include organizational information, patient rights and responsibilities, and complaint and grievance procedures.", "cond": ""},
  {"id": "t702_2", "std": "7.02", "sec": 7, "text": "Provide the current Patient Handbook or Packet during intake and verify receipt by the patient or legal guardian.", "cond": ""},
  {"id": "t703_1", "std": "7.03", "sec": 7, "text": "Obtain written consent before initiating services, making substantial treatment changes, or sharing or releasing confidential patient information.", "cond": ""},
  {"id": "t703_2", "std": "7.03", "sec": 7, "text": "Ensure consent includes the purpose, procedures, risks, benefits, privacy considerations, and applicable rights to withdraw or deny information sharing.", "cond": ""},
  {"id": "t703_3", "std": "7.03", "sec": 7, "text": "Verify consent before coordinating or exchanging information with other providers, and provide families with a contact for questions or concerns.", "cond": ""},
  {"id": "t704_1", "std": "7.04", "sec": 7, "text": "Prioritize least-restrictive practices and use restraint or seclusion only when permitted by the standard and applicable regulations.", "cond": "Applies only if restraint or seclusion is used."},
  {"id": "t704_2", "std": "7.04", "sec": 7, "text": "Ensure restraint or seclusion procedures are systematic, manualized, approved, monitored, and implemented by formally trained staff after obtaining consent.", "cond": "Applies only if restraint or seclusion is used."},
  {"id": "t704_3", "std": "7.04", "sec": 7, "text": "Document, debrief, and communicate restraint or seclusion events within 24 hours or sooner, as required.", "cond": "Applies only if restraint or seclusion is used."},
  {"id": "t801_1", "std": "8.01", "sec": 8, "text": "Measure and review patient and caregiver satisfaction at least annually and use feedback to identify opportunities for operational improvement.", "cond": ""},
  {"id": "t802_1", "std": "8.02", "sec": 8, "text": "Maintain a quality assurance program with defined quality indicators, ongoing monitoring, review, and reporting across clinical and business operations.", "cond": ""},
  {"id": "t802_2", "std": "8.02", "sec": 8, "text": "Assign qualified staff or consultants to oversee the quality assurance program.", "cond": ""},
  {"id": "t802_3", "std": "8.02", "sec": 8, "text": "Conduct ongoing quality reviews and use findings to identify and implement improvements in service delivery and organizational processes.", "cond": ""},
  {"id": "t803_1", "std": "8.03", "sec": 8, "text": "Conduct evidence-based, developmentally appropriate clinical assessments for each patient at least every six months to evaluate progress toward treatment goals and clinical outcomes.", "cond": ""},
  {"id": "t901_1", "std": "9.01", "sec": 9, "text": "Maintain and periodically review an organizational Code of Ethics that incorporates applicable regulations, professional standards, and organizational values.", "cond": ""},
  {"id": "t901_2", "std": "9.01", "sec": 9, "text": "Distribute the Code of Ethics and provide staff training on ethical responsibilities and expectations.", "cond": ""},
  {"id": "t902_1", "std": "9.02", "sec": 9, "text": "Maintain and communicate a complaints and grievances policy that explains how patients, families, and staff can submit concerns confidentially and without fear of retaliation.", "cond": ""},
  {"id": "t902_2", "std": "9.02", "sec": 9, "text": "Assign qualified staff to oversee complaints and grievances, including investigating concerns and providing written responses when required.", "cond": ""},
  {"id": "t902_3", "std": "9.02", "sec": 9, "text": "Maintain a record of complaints and grievances, track resolutions, and review complaint trends to identify opportunities for improvement.", "cond": ""},
  {"id": "t902_4", "std": "9.02", "sec": 9, "text": "Ensure grievance procedures comply with applicable regulations, including reporting concerns to external oversight agencies when required.", "cond": ""}
];
