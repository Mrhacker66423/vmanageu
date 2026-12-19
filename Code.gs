/* Gym Management - Google Sheets backend (secure + invoices + plans)
   Setup: Google Sheet > Extensions > Apps Script > paste this > Deploy > New deployment
   Type: Web app | Execute as: Me | Who has access: Anyone > Deploy > copy Web app URL
   SECRETS: LICENSE_URL aur LICENSE_KEY code mein nahi likhni.
   Apps Script > Project Settings > Script properties mein ye 2 properties add karein:
   LICENSE_URL = (License.gs ka Web app URL)    LICENSE_KEY = (is client ki key)  */

const P_ = PropertiesService.getScriptProperties();
const GYM_NAME = 'PASHA GYM';
const LICENSE_URL = P_.getProperty('LICENSE_URL') || '';
const LICENSE_KEY = P_.getProperty('LICENSE_KEY') || '';

const HEAD = {
  Members: ['ID','Name','Phone','Gender','Plan','Fee','Joined','Expiry','Access','Notes','Email'],
  Bills: ['BillNo','Date','MemberID','Name','Plan','Months','Amount','Discount','Total','Method','From','To','Status','PaidDate','PrevExpiry','DueDate','TxnId','PaidVia'],
  Attendance: ['Date','Time','MemberID','Name','Result','Type'],
  Users: ['Email','Salt','Hash','Role','Status','Created'],
  Expenses: ['ID','Date','Category','Amount','Note'],
  Employees: ['ID','Name','Phone','Role','Salary','Joined','Status','Notes'],
  Plans: ['Name','Months','Price','Status','Notes'],
  Settings: ['Key','Value'],
  Log: ['Time','User','Action','Details']
};

const PAYVIA = ['Easypaisa', 'JazzCash', 'Cash', 'Bank transfer', 'Card'];
const SET_KEYS = ['Phone','Currency','Address','CC','Reminders','Easypaisa','JazzCash','AccountTitle','InvoiceDays'];
const MEMO = {};
const CACHE = CacheService.getScriptCache();
const PUBLIC = ['register', 'verifyRegister', 'login', 'forgot', 'reset'];
const OWNER_ONLY = ['deleteMember', 'listStaff', 'addStaff', 'removeStaff', 'setStaffStatus', 'saveSettings', 'addExpense', 'deleteExpense', 'importMembers', 'saveEmployee', 'deleteEmployee', 'savePlan', 'deletePlan'];

// ---------- helpers ----------
function plans() { return rows('Plans').map(p => ({ Name: p.Name, Months: Number(p.Months) || 0, Price: Number(p.Price) || 0, Status: p.Status || 'Active', Notes: p.Notes || '' })); }
function plan(n) { return plans().find(p => p.Name === n); }
// Sheet formula injection se bachav
const safe = v => { v = String(v == null ? '' : v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, ' ').trim().slice(0, 300); return /^[=@]|^[+\-](?![\d\s])/.test(v) ? ' ' + v : v; };
const isDate = d => /^\d{4}-\d{2}-\d{2}$/.test(d);
const rcode = n => Utilities.getUuid().replace(/-/g, '').slice(0, n).toUpperCase();
function addDays(d, n) { const t = new Date(d + 'T00:00:00'); t.setDate(t.getDate() + n); return Utilities.formatDate(t, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function eq(a, b) { a = String(a); b = String(b); let r = a.length ^ b.length; for (let i = 0; i < Math.max(a.length, b.length); i++) r |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0); return r === 0; }
const hx = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
function validEmail(e) { return /^[A-Za-z0-9._%+\-]{1,64}@[A-Za-z0-9.\-]{1,190}\.[A-Za-z]{2,}$/.test(e); }

function cleanMember(x) {
  x = x || {}; const m = {};
  ['ID','Name','Phone','Gender','Plan','Joined','Expiry','Access','Notes','Email'].forEach(k => m[k] = safe(x[k]));
  m.Name = m.Name.slice(0, 80);
  if (!m.Name) throw new Error('Name is required');
  if (m.ID && !/^M\d+$/.test(m.ID)) throw new Error('Invalid ID');
  m.Email = m.Email.toLowerCase(); if (m.Email && !validEmail(m.Email)) throw new Error('Invalid email');
  if (m.Phone && !/^[0-9+\-\s()]{6,20}$/.test(m.Phone)) throw new Error('Invalid phone number');
  if (['Male', 'Female'].indexOf(m.Gender) < 0) m.Gender = 'Male';
  m.Access = m.Access === 'OFF' ? 'OFF' : 'ON';
  ['Joined', 'Expiry'].forEach(k => { if (m[k] && !isDate(m[k])) throw new Error('Invalid ' + k + ' date'); });
  if (m.Plan && !plan(m.Plan)) throw new Error('Unknown plan');
  m.Fee = x.Fee === '' || x.Fee == null ? '' : String(Math.min(1e7, Math.max(0, Number(x.Fee) || 0)));
  return m;
}

function sh(n) {
  if (MEMO[n]) return MEMO[n];
  let s = SpreadsheetApp.getActive().getSheetByName(n);
  if (!s) {
    s = SpreadsheetApp.getActive().insertSheet(n);
    s.getRange('A:Z').setNumberFormat('@');
    s.appendRow(HEAD[n]);
    s.setFrozenRows(1);
    s.getRange(1, 1, 1, HEAD[n].length).setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
    if (n === 'Plans') [['Basic', 1, 3000], ['Intermediate', 1, 5000], ['Professional', 1, 8000], ['Monthly', 1, 0], ['Quarterly', 3, 0], ['Half-Yearly', 6, 0], ['Yearly', 12, 0]].forEach(r => s.appendRow(r.concat(['Active', ''])));
  } else {
    const w = HEAD[n].length;   // purani sheet mein naye columns khud add ho jate hain
    if (s.getRange(1, 1, 1, w).getValues()[0].join() !== HEAD[n].join()) s.getRange(1, 1, 1, w).setValues([HEAD[n]]);
  }
  return (MEMO[n] = s);
}
function nextNum(n, p) {
  let m = 1000;
  rows(n).forEach(r => { const x = parseInt(String(r[HEAD[n][0]]).replace(p, '')); if (x > m) m = x; });
  return m + 1;
}
function getSettings() { const o = {}; rows('Settings').forEach(r => o[r.Key] = r.Value); return o; }

function license() {
  if (!LICENSE_URL) return { ok: true, expiry: '' };
  let r = CACHE.get('lic');
  if (!r) {
    try {
      const res = UrlFetchApp.fetch(LICENSE_URL + '?key=' + encodeURIComponent(LICENSE_KEY), { muteHttpExceptions: true, followRedirects: true });
      const j = JSON.parse(res.getContentText());
      if (j.ok === undefined) throw new Error('bad');
      r = JSON.stringify({ ok: j.ok, expiry: j.expiry || '', msg: j.message || '', at: Date.now() });
      P_.setProperty('lic', r);
    } catch (e) {
      const last = P_.getProperty('lic');   // server na mile to pichla result 3 din tak chalega
      r = last && Date.now() - JSON.parse(last).at < 3 * 864e5 ? last : JSON.stringify({ ok: false, expiry: '', msg: 'Cannot verify subscription. Please check internet connection.' });
    }
    CACHE.put('lic', r, 600);
  }
  return JSON.parse(r);
}

function setup() {   // ek baar run karein: roz raat 2 baje backup aur reminders
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyJobs').timeBased().everyDays(1).atHour(2).create();
}
function dailyJobs() { if (!license().ok) return; backup(); reminders(); }
function backup() {
  const ss = SpreadsheetApp.getActive(), it = DriveApp.getFoldersByName('Gym Backups');
  const dir = it.hasNext() ? it.next() : DriveApp.createFolder('Gym Backups');
  DriveApp.getFileById(ss.getId()).makeCopy(ss.getName() + ' backup ' + today(), dir);
  const f = [], fi = dir.getFiles(); while (fi.hasNext()) f.push(fi.next());
  f.sort((x, y) => y.getDateCreated() - x.getDateCreated()).slice(14).forEach(x => x.setTrashed(true));
}
function reminders() {
  if (getSettings().Reminders !== 'ON') return;
  rows('Members').forEach(m => {
    if (!m.Email || m.Access === 'OFF' || !m.Expiry || MailApp.getRemainingDailyQuota() < 5) return;
    const d = Math.round((new Date(m.Expiry) - new Date(today())) / 864e5);
    const t = d === 3 ? 'will expire in 3 days' : d === 0 ? 'expires today' : d === -3 ? 'expired 3 days ago' : '';
    if (t) MailApp.sendEmail(m.Email, GYM_NAME + ' - membership reminder', 'Dear ' + m.Name + ',\n\nYour membership at ' + GYM_NAME + ' ' + t + ' (' + m.Expiry + ').\nPlease renew to continue your access.\n\nThank you.');
  });
}

function rows(n) {
  const v = sh(n).getDataRange().getDisplayValues();
  const hd = v.shift();
  return v.filter(r => r[0] !== '').map(r => Object.fromEntries(hd.map((k, i) => [k, r[i]])));
}
let CUR = 'system';
function log(a, d) { sh('Log').appendRow([now(), CUR, a, d]); }
function now() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss'); }
function today() { return now().slice(0, 10); }
function addMonths(d, m) {   // 31 Jan + 1 month = 28/29 Feb
  const p = d.split('-').map(Number), t = p[1] - 1 + Number(m), yy = p[0] + Math.floor(t / 12), mm = ((t % 12) + 12) % 12;
  const last = new Date(yy, mm + 1, 0).getDate();
  return yy + '-' + String(mm + 1).padStart(2, '0') + '-' + String(Math.min(p[2], last)).padStart(2, '0');
}
function findRow(n, key) {
  const v = sh(n).getRange(1, 1, sh(n).getLastRow(), 1).getDisplayValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === key) return i + 1;
  return 0;
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ---------- public invoice page (member sirf invoice number se bill dekh sakta hai) ----------
function page(title, body) {
  return HtmlService.createHtmlOutput('<!DOCTYPE html><html><body style="font-family:Arial,sans-serif;max-width:480px;margin:24px auto;padding:0 16px;color:#111"><h2>' + hx(GYM_NAME) + '</h2><h3>' + hx(title) + '</h3>' + body + '</body></html>')
    .setTitle(GYM_NAME + ' - Invoice').addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function doGet(e) {
  const inv = String(((e || {}).parameter || {}).inv || '').trim().toUpperCase();
  if (!inv) return out({ ok: true, msg: 'Gym API running' });
  const fails = Number(CACHE.get('pf') || 0);
  if (fails >= 30) return page('Too many requests', '<p>Please try again in a few minutes.</p>');
  if (!license().ok) return page('Unavailable', '<p>Service temporarily unavailable.</p>');
  const r = /^INV-\d+-[0-9A-F]{8}$/.test(inv) ? rows('Bills').find(x => x.BillNo.toUpperCase() === inv) : null;
  if (!r) { CACHE.put('pf', String(fails + 1), 600); return page('Invoice not found', '<p>Please check the invoice number.</p>'); }
  const S = getSettings(), paid = billStatus(r) === 'Paid', exp = !paid && r.DueDate && r.DueDate < today();
  let b = '<p>Invoice: <b>' + hx(r.BillNo) + '</b><br>Name: ' + hx(String(r.Name).split(' ')[0]) + '<br>Plan: ' + hx(r.Plan) + '<br>Amount: <b>' + hx((S.Currency || '') + ' ' + r.Total) + '</b><br>' + (r.DueDate ? 'Valid until: ' + hx(r.DueDate) + '<br>' : '') + 'Status: <b>' + (paid ? 'PAID' : exp ? 'EXPIRED' : 'UNPAID') + '</b></p>';
  if (!paid && !exp) b += '<p><b>How to pay</b><br>' + (S.Easypaisa ? 'Easypaisa: ' + hx(S.Easypaisa) + '<br>' : '') + (S.JazzCash ? 'JazzCash: ' + hx(S.JazzCash) + '<br>' : '') + (S.AccountTitle ? 'Account title: ' + hx(S.AccountTitle) + '<br>' : '') + 'Write this invoice number as reference, then send the transaction ID to the gym.</p>';
  if (exp) b += '<p>This invoice has expired. Please contact the gym' + (S.Phone ? ': ' + hx(S.Phone) : '') + '.</p>';
  return page('Membership invoice', b);
}

function authorize() { SpreadsheetApp.getActive(); MailApp.getRemainingDailyQuota(); DriveApp.getRootFolder(); if (LICENSE_URL) UrlFetchApp.fetch(LICENSE_URL); } // ek baar run karke permissions dein

// ---------- auth ----------
function rnd() { return Utilities.getUuid().replace(/-/g, ''); }
function hash(s, salt) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + s)); }
function hashPw(pw, salt) {
  if (salt.indexOf('v2$') !== 0) return hash(pw, salt);   // purane users bhi login karte rahenge
  let x = salt + pw;
  for (let i = 0; i < 500; i++) x = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, x + salt));
  return x;
}
function getUser(email) { return rows('Users').find(u => u.Email === email); }
function setUserRow(u) {
  const s = sh('Users'), line = HEAD.Users.map(k => u[k] || ''), r = findRow('Users', u.Email);
  if (r) s.getRange(r, 1, 1, line.length).setValues([line]); else s.appendRow(line);
}

function sendOtp(key, email, purpose, extra) {
  if (CACHE.get('cd:' + key)) throw new Error('Please wait one minute before requesting another code');
  const code = String(Math.floor(100000 + Math.random() * 900000)), salt = rnd();
  CACHE.put(key, JSON.stringify(Object.assign({ salt: salt, code: hash(code, salt), tries: 0 }, extra)), 600);
  CACHE.put('cd:' + key, '1', 60);
  MailApp.sendEmail(email, GYM_NAME + ' - verification code',
    'Your verification code for ' + purpose + ' is ' + code + '.\nIt expires in 10 minutes.\nIf you did not request this, please ignore this email.');
}
function checkOtp(key, code) {
  const raw = CACHE.get(key);
  if (!raw) throw new Error('Code expired. Please request a new one');
  const o = JSON.parse(raw);
  if (o.tries >= 5) { CACHE.remove(key); throw new Error('Too many wrong attempts. Request a new code'); }
  if (!eq(hash(String(code).trim(), o.salt), o.code)) { o.tries++; CACHE.put(key, JSON.stringify(o), 600); throw new Error('Wrong code'); }
  CACHE.remove(key);
  return o;
}
// session salt se bandha hai: password badalte hi purane tokens khud band ho jate hain
function session(U) { const t = rnd() + rnd(); CACHE.put('s:' + t, JSON.stringify({ e: U.Email, v: U.Salt }), 21600); return { ok: true, token: t, email: U.Email, role: U.Role }; }

function pub(b) {
  const A = b.action, email = String(b.email || '').trim().toLowerCase();
  if (!validEmail(email)) throw new Error('Enter a valid email');
  const U = getUser(email), count = rows('Users').length;

  if (A === 'register') {
    if (String(b.password || '').length < 8) throw new Error('Password must be at least 8 characters');
    if (U && U.Status === 'Active') throw new Error('Account already exists. Please sign in');
    if (U && U.Status === 'Disabled') throw new Error('This account is disabled. Contact the owner');
    if (count && !U) throw new Error('This email has not been added by the owner');
    const pwSalt = 'v2$' + rnd();
    sendOtp('reg:' + email, email, 'account creation', { pwSalt: pwSalt, pwHash: hashPw(String(b.password), pwSalt) });
    return { ok: true };
  }
  if (A === 'verifyRegister') {
    const o = checkOtp('reg:' + email, b.code);
    if (U && U.Status !== 'Invited') throw new Error('Account already exists');
    if (count && !U) throw new Error('Not allowed');
    const role = U ? U.Role : 'Owner';
    setUserRow({ Email: email, Salt: o.pwSalt, Hash: o.pwHash, Role: role, Status: 'Active', Created: today() });
    CUR = email; log('ACCOUNT_CREATED', role);
    return session(getUser(email));
  }
  if (A === 'login') {
    const fk = 'fl:' + email, fails = Number(CACHE.get(fk) || 0);
    if (fails >= 5) throw new Error('Too many failed attempts. Try again in 10 minutes');
    if (!U || U.Status !== 'Active' || !eq(hashPw(String(b.password || ''), U.Salt), U.Hash)) {
      CACHE.put(fk, String(fails + 1), 600);
      throw new Error(U && U.Status === 'Disabled' ? 'This account is disabled. Contact the owner' : 'Wrong email or password');
    }
    CACHE.remove(fk);
    if (U.Salt.indexOf('v2$') !== 0) { U.Salt = 'v2$' + rnd(); U.Hash = hashPw(String(b.password), U.Salt); setUserRow(U); }   // purana hash khud upgrade
    return session(U);
  }
  if (A === 'forgot') {
    if (U && U.Status === 'Active') sendOtp('rst:' + email, email, 'password reset', {});
    return { ok: true };
  }
  if (A === 'reset') {
    if (String(b.password || '').length < 8) throw new Error('Password must be at least 8 characters');
    checkOtp('rst:' + email, b.code);
    if (!U || U.Status !== 'Active') throw new Error('Account not found');
    const salt = 'v2$' + rnd(); U.Salt = salt; U.Hash = hashPw(String(b.password), salt); setUserRow(U);
    CUR = email; log('PASSWORD_RESET', email);
    return { ok: true };
  }
}

function doPost(e) {
  try {
    if (e.postData.contents.length > 200000) throw new Error('Request too large');
    const b = JSON.parse(e.postData.contents);
    const L = license();
    if (!L.ok) return out({ error: L.msg || 'Subscription expired. Please contact your software provider.' });
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      if (PUBLIC.indexOf(b.action) > -1) return out(pub(b));
      const raw = typeof b.token === 'string' ? CACHE.get('s:' + b.token) : null, sd = raw && JSON.parse(raw);
      const U = sd && getUser(sd.e);
      if (!U || U.Status !== 'Active' || !eq(U.Salt, sd.v)) return out({ error: 'SESSION' });
      const em = U.Email;
      if (OWNER_ONLY.indexOf(b.action) > -1 && U.Role !== 'Owner') return out({ error: 'Owner access required' });
      CUR = em;
      return out(run(b, U));
    } finally { lock.releaseLock(); }
  } catch (err) { return out({ error: String(err.message || err) }); }
}

// ---- Bills helpers: purane bills (Status khali) Paid maane jate hain
function billStatus(b) { return b.Status === 'Unpaid' ? 'Unpaid' : 'Paid'; }
function normBill(b) { if (b.Status !== 'Unpaid') { b.Status = 'Paid'; b.PaidDate = b.PaidDate || b.Date; } return b; }
function billObj(r) {
  const v = sh('Bills').getRange(r, 1, 1, HEAD.Bills.length).getDisplayValues()[0];
  return Object.fromEntries(HEAD.Bills.map((k, i) => [k, v[i]]));
}
function putBill(r, o) { sh('Bills').getRange(r, 1, 1, HEAD.Bills.length).setValues([HEAD.Bills.map(k => String(o[k] === undefined ? '' : o[k]))]); }
function payBill(r, o) {   // paid mark: membership extend, access ON, revenue mein count
  o = o || {};
  const bill = billObj(r);
  if (billStatus(bill) === 'Paid') throw new Error('This bill is already paid');
  if (bill.DueDate && bill.DueDate < today()) throw new Error('This invoice has expired. Extend its due date first');
  const tx = safe(o.txn).slice(0, 40), via = PAYVIA.indexOf(o.via) > -1 ? o.via : (bill.Method || 'Cash');
  if (tx && rows('Bills').some(x => x.TxnId === tx && x.BillNo !== bill.BillNo)) throw new Error('This transaction ID is already used on another bill');
  let start = '', to = '', prev = '';
  if (bill.MemberID && Number(bill.Months) > 0) {
    const mr = findRow('Members', bill.MemberID);
    if (!mr) throw new Error('Member not found. This bill cannot be applied');
    const ms = sh('Members'), m = ms.getRange(mr, 1, 1, 10).getDisplayValues()[0];
    prev = m[7]; start = m[7] && m[7] > today() ? m[7] : today(); to = addMonths(start, bill.Months);
    ms.getRange(mr, 5).setValue(bill.Plan); ms.getRange(mr, 8).setValue(to); ms.getRange(mr, 9).setValue('ON');
  }
  Object.assign(bill, { From: start, To: to, Status: 'Paid', PaidDate: today(), PrevExpiry: prev, TxnId: tx, PaidVia: via, Method: via });
  putBill(r, bill);
  log('BILL_PAID', bill.BillNo + ' ' + bill.MemberID + ' ' + bill.Total + ' ' + via + ' ' + tx);
  return bill;
}

function run(b, U) {
  const A = b.action;
  if (A === 'getAll') {
    const att = rows('Attendance'), own = U.Role === 'Owner', ms = today().slice(0, 8) + '01';
    return { Members: rows('Members'), Bills: rows('Bills').map(normBill), Plans: plans(), Attendance: att.slice(-2000), StaffAtt: att.filter(x => x.Type === 'Staff' && x.Date >= ms),
      Employees: rows('Employees').map(e => own ? e : Object.assign(e, { Salary: '' })), Expenses: own ? rows('Expenses') : [],
      settings: getSettings(), me: { email: U.Email, role: U.Role }, gym: GYM_NAME, license: license().expiry };
  }
  if (A === 'logout') { CACHE.remove('s:' + b.token); return { ok: true }; }

  if (A === 'saveMember') {
    const m = cleanMember(b.member), s = sh('Members');
    if (m.ID && !findRow('Members', m.ID)) throw new Error('Member not found');
    if (!m.ID) { m.ID = 'M' + nextNum('Members', 'M'); m.Joined = m.Joined || today(); m.Access = m.Access || 'ON'; }
    const line = HEAD.Members.map(k => m[k] === undefined ? '' : m[k]);
    const r = findRow('Members', m.ID);
    if (r) s.getRange(r, 1, 1, line.length).setValues([line]); else s.appendRow(line);
    log(r ? 'EDIT_MEMBER' : 'ADD_MEMBER', m.ID + ' ' + m.Name);
    return { ok: true, ID: m.ID };
  }

  if (A === 'deleteMember') {
    const r = findRow('Members', b.id);
    if (r) { const s = sh('Members'); log('DELETE_MEMBER', s.getRange(r, 1, 1, 10).getDisplayValues()[0].join(' | ')); s.deleteRow(r); }
    return { ok: true };
  }

  if (A === 'setAccess') {
    const r = findRow('Members', b.id);
    if (r) { const ac = b.access === 'OFF' ? 'OFF' : 'ON'; sh('Members').getRange(r, 9).setValue(ac); log('ACCESS_' + ac, b.id); }
    return { ok: true };
  }

  if (A === 'saveBill') {
    const custom = b.kind === 'custom';
    let m = null;
    if (b.id) { const mr = findRow('Members', b.id); if (!mr) throw new Error('Member not found'); m = sh('Members').getRange(mr, 1, 1, 10).getDisplayValues()[0]; }
    else if (!custom) throw new Error('Select a member');
    const pl = custom ? null : plan(b.plan);
    if (!custom && (!pl || pl.Status !== 'Active')) throw new Error('Invalid or inactive plan');
    const months = custom ? 0 : pl.Months;
    const amount = Number(b.amount) || (pl ? pl.Price : 0), disc = Number(b.discount || 0);
    if (!(amount > 0) || amount > 1e7) throw new Error('Enter a valid amount');
    if (!(disc >= 0) || disc > amount) throw new Error('Discount cannot be more than the amount');
    const name = m ? m[1] : safe(b.name).slice(0, 80);
    if (!name) throw new Error('Enter a name');
    if (!custom) { const open = rows('Bills').find(x => x.MemberID === m[0] && billStatus(x) === 'Unpaid' && !(x.DueDate && x.DueDate < today())); if (open) throw new Error('This member already has an unpaid bill (' + open.BillNo + '). Mark it paid or delete it first'); }
    const dd = Math.min(90, Math.max(1, parseInt(b.dueDays) || Number(getSettings().InvoiceDays) || 7));
    const seq = Math.max(nextNum('Bills', 'INV-'), Number(P_.getProperty('billSeq') || 0) + 1);   // delete ke baad bhi number dobara use nahi hota
    P_.setProperty('billSeq', String(seq));
    const no = 'INV-' + seq + '-' + rcode(8), method = PAYVIA.indexOf(b.method) > -1 ? b.method : 'Easypaisa';
    const start = months && m ? (m[7] && m[7] > today() ? m[7] : today()) : '', to = months ? addMonths(start, months) : '';
    const label = custom ? ('Custom' + (safe(b.desc) ? ' - ' + safe(b.desc).slice(0, 60) : '')) : b.plan;
    sh('Bills').appendRow([no, today(), m ? m[0] : '', name, label, months, amount, disc, amount - disc, method, start, to, 'Unpaid', '', '', addDays(today(), dd), '', '']);
    log('BILL', no + ' ' + (m ? m[0] : 'walk-in') + ' ' + (amount - disc) + ' unpaid');
    const rr = findRow('Bills', no);
    return { ok: true, bill: b.paidNow ? payBill(rr, { txn: b.txn, via: method }) : billObj(rr) };
  }

  if (A === 'markPaid') {
    const r = findRow('Bills', b.billNo);
    if (!r) throw new Error('Bill not found');
    return { ok: true, bill: payBill(r, { txn: b.txn, via: b.via }) };
  }

  if (A === 'extendBill') {
    const r = findRow('Bills', b.billNo);
    if (!r) throw new Error('Bill not found');
    const bill = billObj(r);
    if (billStatus(bill) === 'Paid') throw new Error('Bill is already paid');
    bill.DueDate = addDays(today(), Math.min(90, Math.max(1, parseInt(b.days) || 7)));
    putBill(r, bill); log('BILL_EXTEND', bill.BillNo + ' ' + bill.DueDate);
    return { ok: true, bill: bill };
  }

  if (A === 'deleteBill') {
    const r = findRow('Bills', b.billNo);
    if (!r) throw new Error('Bill not found');
    const bill = billObj(r), paid = billStatus(bill) === 'Paid';
    if (paid && U.Role !== 'Owner') throw new Error('Only the owner can delete a paid bill');
    let note = '';
    if (paid) {   // paid bill delete ho to expiry wapas pehle wali (agar uske baad renew na hua ho)
      const mr = findRow('Members', bill.MemberID);
      if (mr && Number(bill.Months) > 0 && bill.To) {
        const ms = sh('Members');
        if (ms.getRange(mr, 8).getDisplayValue() === bill.To) ms.getRange(mr, 8).setValue(bill.Status ? bill.PrevExpiry : bill.From);
        else note = 'Bill deleted. Member was renewed again later, so the expiry date was not changed';
      }
    }
    sh('Bills').deleteRow(r);
    log('DELETE_BILL', [bill.BillNo, bill.MemberID, bill.Total, billStatus(bill)].join(' | '));
    return { ok: true, note: note };
  }

  if (A === 'savePlan') {
    const p = b.plan || {}, name = safe(p.Name).slice(0, 40), old = safe(p.Old), months = parseInt(p.Months), price = Number(p.Price);
    if (!name) throw new Error('Plan name is required');
    if (!(months >= 1 && months <= 60)) throw new Error('Duration must be 1 to 60 months');
    if (!(price >= 0 && price <= 1e7)) throw new Error('Enter a valid price');
    const s = sh('Plans'), r = findRow('Plans', old || name);
    if (!old && r) throw new Error('A plan with this name already exists');
    if (old && old !== name && findRow('Plans', name)) throw new Error('A plan with this name already exists');
    const line = [name, String(months), String(price), p.Status === 'Inactive' ? 'Inactive' : 'Active', safe(p.Notes)];
    if (r) {
      s.getRange(r, 1, 1, 5).setValues([line]);
      if (old && old !== name) { const ms = sh('Members'); ms.getRange(2, 5, Math.max(ms.getLastRow() - 1, 1), 1).getDisplayValues().forEach((c, i) => { if (c[0] === old) ms.getRange(i + 2, 5).setValue(name); }); }
    } else s.appendRow(line);
    log(r ? 'EDIT_PLAN' : 'ADD_PLAN', name + ' ' + months + 'm ' + price);
    return { ok: true };
  }
  if (A === 'deletePlan') {
    const r = findRow('Plans', b.name);
    if (!r) throw new Error('Plan not found');
    if (rows('Members').some(m => m.Plan === b.name)) throw new Error('Members are using this plan. Set it to Inactive instead of deleting');
    sh('Plans').deleteRow(r); log('DELETE_PLAN', b.name);
    return { ok: true };
  }

  if (A === 'checkin') {
    const id = String(b.id || '').trim().toUpperCase(), isStaff = /^S\d+$/.test(id), type = isStaff ? 'Staff' : 'Member';
    const r = findRow(isStaff ? 'Employees' : 'Members', id);
    let res = 'Denied - not found', name = '';
    if (r && isStaff) {
      const e = sh('Employees').getRange(r, 1, 1, HEAD.Employees.length).getDisplayValues()[0]; name = e[1];
      if (e[6] === 'Left') res = 'Denied - inactive';
      else {   // pehli scan = In, doosri = Out, teesri = In ...
        const mine = rows('Attendance').filter(x => x.Date === today() && x.MemberID === id && x.Result.indexOf('Staff') === 0);
        const last = mine[mine.length - 1], t = now().slice(11).split(':').map(Number);
        if (last) { const l = last.Time.split(':').map(Number); if ((t[0] * 3600 + t[1] * 60 + t[2]) - (l[0] * 3600 + l[1] * 60 + l[2]) < 60) throw new Error('Already recorded a moment ago'); }
        res = mine.length % 2 === 0 ? 'Staff In' : 'Staff Out';
      }
    } else if (r) {
      const m = sh('Members').getRange(r, 1, 1, 10).getDisplayValues()[0]; name = m[1];
      res = m[8] === 'OFF' ? 'Denied - blocked' : (m[7] && m[7] < today() ? 'Denied - expired' : 'Allowed');
    }
    sh('Attendance').appendRow([today(), now().slice(11), id, name, res, type]);
    return { ok: true, result: res, name: name };
  }

  if (A === 'saveEmployee') {
    const m = b.emp || {}, s = sh('Employees');
    ['ID','Name','Phone','Role','Salary','Joined','Status','Notes'].forEach(k => m[k] = safe(m[k]));
    if (!m.Name) throw new Error('Name is required');
    if (m.ID && !/^S\d+$/.test(m.ID)) throw new Error('Invalid ID');
    if (m.Phone && !/^[0-9+\-\s()]{6,20}$/.test(m.Phone)) throw new Error('Invalid phone number');
    if (m.Joined && !isDate(m.Joined)) throw new Error('Invalid date');
    m.Status = m.Status === 'Left' ? 'Left' : 'Active';
    m.Salary = m.Salary === '' ? '' : String(Math.min(1e8, Math.max(0, Number(m.Salary) || 0)));
    if (m.ID && !findRow('Employees', m.ID)) throw new Error('Employee not found');
    if (!m.ID) { m.ID = 'S' + nextNum('Employees', 'S'); m.Joined = m.Joined || today(); }
    const line = HEAD.Employees.map(k => m[k] === undefined ? '' : m[k]);
    const r = findRow('Employees', m.ID);
    if (r) s.getRange(r, 1, 1, line.length).setValues([line]); else s.appendRow(line);
    log(r ? 'EDIT_EMPLOYEE' : 'ADD_EMPLOYEE', m.ID + ' ' + m.Name);
    return { ok: true, ID: m.ID };
  }

  if (A === 'deleteEmployee') {
    const r = findRow('Employees', b.id);
    if (r) { const s = sh('Employees'); log('DELETE_EMPLOYEE', s.getRange(r, 1, 1, 7).getDisplayValues()[0].join(' | ')); s.deleteRow(r); }
    return { ok: true };
  }
  if (A === 'changePassword') {
    if (!eq(hashPw(String(b.current || ''), U.Salt), U.Hash)) throw new Error('Current password is wrong');
    if (String(b.password || '').length < 8) throw new Error('New password must be at least 8 characters');
    const salt = 'v2$' + rnd(); U.Salt = salt; U.Hash = hashPw(String(b.password), salt); setUserRow(U);
    log('PASSWORD_CHANGED', U.Email);
    return session(U);   // salt badal gaya, is session ko naya token chahiye (baqi purane sessions band)
  }
  if (A === 'saveSettings') {
    const s = sh('Settings');
    Object.keys(b.settings || {}).filter(k => SET_KEYS.indexOf(k) > -1).forEach(k => {
      const r = findRow('Settings', k), line = [k, safe(b.settings[k])];
      if (r) s.getRange(r, 1, 1, 2).setValues([line]); else s.appendRow(line);
    });
    log('SETTINGS', 'updated');
    return { ok: true };
  }
  if (A === 'addExpense') {
    if (!(Number(b.amount) > 0)) throw new Error('Enter a valid amount');
    sh('Expenses').appendRow(['E' + nextNum('Expenses', 'E'), isDate(b.date) ? b.date : today(), safe(b.category) || 'Other', Number(b.amount), safe(b.note)]);
    log('ADD_EXPENSE', safe(b.category) + ' ' + b.amount);
    return { ok: true };
  }
  if (A === 'deleteExpense') {
    const r = findRow('Expenses', b.id);
    if (r) { sh('Expenses').deleteRow(r); log('DELETE_EXPENSE', b.id); }
    return { ok: true };
  }
  if (A === 'importMembers') {
    const s = sh('Members'), base = nextNum('Members', 'M');
    const okm = []; let skipped = 0;
    (b.members || []).slice(0, 1000).forEach(x => { try { okm.push(cleanMember(Object.assign({}, x, { ID: '' }))); } catch (e) { skipped++; } });
    const lines = okm.map((m, i) => HEAD.Members.map(k => k === 'ID' ? 'M' + (base + i) : k === 'Access' ? 'ON' : k === 'Joined' ? (m.Joined || today()) : m[k]));
    if (!lines.length) throw new Error('No valid rows');
    s.getRange(s.getLastRow() + 1, 1, lines.length, lines[0].length).setValues(lines);
    log('IMPORT_MEMBERS', String(lines.length));
    return { ok: true, count: lines.length, skipped: skipped };
  }
  if (A === 'listStaff') return { Staff: rows('Users').map(u => ({ Email: u.Email, Role: u.Role, Status: u.Status, Created: u.Created })) };

  if (A === 'addStaff') {
    const em = String(b.email || '').trim().toLowerCase();
    if (!validEmail(em)) throw new Error('Enter a valid email');
    if (getUser(em)) throw new Error('This email already exists');
    setUserRow({ Email: em, Role: 'Staff', Status: 'Invited', Created: today() });
    log('ADD_STAFF', em);
    return { ok: true };
  }
  if (A === 'setStaffStatus') {
    const t = getUser(b.email);
    if (!t || t.Role === 'Owner' || !t.Hash) throw new Error('Not allowed');
    t.Status = b.status === 'Disabled' ? 'Disabled' : 'Active'; setUserRow(t);
    log('STAFF_' + t.Status, t.Email);
    return { ok: true };
  }
  if (A === 'removeStaff') {
    const t = getUser(b.email), r = findRow('Users', b.email);
    if (!t || t.Role === 'Owner' || !r) throw new Error('Not allowed');
    sh('Users').deleteRow(r); log('STAFF_REMOVED', b.email);
    return { ok: true };
  }
  throw new Error('Unknown action');
}
