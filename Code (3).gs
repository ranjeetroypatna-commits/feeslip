// Roy Infotech Paperless Fee System. Script Properties: ADMIN_PIN, UPI_ID
const S = ['ID','Name','Course','Mobile','MonthlyFee','StartMonth','Months','OldDues','Active'];
const P = ['Receipt','ID','Date','Month','Amount','Mode','UTR','Status'];

function setup() {
  [['Students', S], ['Payments', P]].forEach(([n, h]) => {
    const s = SpreadsheetApp.getActive().getSheetByName(n) || SpreadsheetApp.getActive().insertSheet(n);
    s.getRange(1, 1, s.getMaxRows(), h.length).setNumberFormat('@');
    s.getRange(1, 1, 1, h.length).setValues([h]);
  });
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return json_({ok: true}); }
// GitHub page isi ko call karta hai
function doPost(e) {
  const api = {getStudent, submitPayment, adminData, decide, cash, addStudents, editStudent, setActive};
  try {
    const q = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(api, q.fn)) throw new Error('Galat request');
    return json_({data: api[q.fn].apply(null, q.args)});
  } catch (err) { return json_({error: err.message}); }
}
const sh_ = n => SpreadsheetApp.getActive().getSheetByName(n);
const rows_ = (n, h) => sh_(n).getDataRange().getDisplayValues().slice(1)
  .map((r, i) => h.reduce((o, k, j) => (o[k] = r[j], o), {row: i + 2})).filter(o => o.ID);
const clean_ = v => String(v || '').trim().replace(/^[=+\-@]+/, '');
const today_ = f => Utilities.formatDate(new Date(), 'Asia/Kolkata', f);
function locked_(fn) {
  const l = LockService.getScriptLock(); l.waitLock(20000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); }
}

function account_(s, all) {
  const mine = all.filter(p => p.ID.toUpperCase() === s.ID.toUpperCase());
  const sum = (m, st) => mine.filter(p => p.Status === st && (!m || p.Month === m)).reduce((a, p) => a + Number(p.Amount), 0);
  const fee = Number(s.MonthlyFee), old = Number(s.OldDues || 0), now = today_('yyyy-MM');
  const [y, m] = s.StartMonth.split('-').map(Number);
  const months = [];
  if (old > 0) months.push({key: 'OLD', fee: old});
  for (let i = 0; i < Number(s.Months); i++)
    months.push({key: Utilities.formatDate(new Date(y, m - 1 + i, 15), 'Asia/Kolkata', 'yyyy-MM'), fee: fee});
  months.forEach(x => { x.left = Math.max(0, x.fee - sum(x.key, 'APPROVED')); x.pending = sum(x.key, 'PENDING'); });
  return {
    id: s.ID, name: s.Name, course: s.Course, fee: fee, months: months, paid: sum('', 'APPROVED'),
    due: months.filter(x => x.key === 'OLD' || x.key <= now).reduce((a, x) => a + x.left, 0),
    balance: months.reduce((a, x) => a + x.left, 0),
    history: mine.map(p => ({receipt: p.Receipt, date: p.Date, month: p.Month, amount: Number(p.Amount), mode: p.Mode, utr: p.UTR, status: p.Status})).reverse()
  };
}
function find_(id) {
  const s = rows_('Students', S).find(x => x.ID.toUpperCase() === String(id).trim().toUpperCase() && x.Active !== 'NO');
  if (!s) throw new Error('Yah ID / Admission no. nahi mila.');
  return s;
}
function getStudent(id) {
  return Object.assign(account_(find_(id), rows_('Payments', P)), {upi: PropertiesService.getScriptProperties().getProperty('UPI_ID')});
}
function add_(id, month, amount, mode, utr, status) {
  const a = account_(find_(id), rows_('Payments', P));
  const m = a.months.find(x => x.key === month);
  amount = Number(amount);
  if (!m || !(amount >= 1) || amount > m.left - m.pending) throw new Error('Month ya amount sahi nahi hai.');
  const no = 'RI-' + String(sh_('Payments').getLastRow()).padStart(5, '0');
  sh_('Payments').appendRow([no, a.id, today_('dd-MM-yyyy'), month, amount, mode, utr, status].map(String));
}
function submitPayment(id, month, amount, utr, mode) {
  const cashMode = mode === 'Cash';
  utr = cashMode ? '' : String(utr).trim();
  if (!cashMode && !/^\d{12}$/.test(utr)) throw new Error('12 digit UTR / Transaction ID likhein.');
  locked_(() => {
    if (utr && rows_('Payments', P).some(p => p.UTR === utr && p.Status !== 'REJECTED')) throw new Error('Yah UTR pehle use ho chuka hai.');
    add_(id, month, amount, cashMode ? 'Cash' : 'UPI', utr, 'PENDING');
  });
  return getStudent(id);
}

// Admin
function auth_(pin) {
  const c = CacheService.getScriptCache(), n = Number(c.get('bad') || 0);
  if (n >= 5) throw new Error('10 minute baad try karein.');
  if (!pin || pin !== PropertiesService.getScriptProperties().getProperty('ADMIN_PIN')) {
    c.put('bad', String(n + 1), 600); throw new Error('Galat PIN');
  }
}
function adminData(pin) {
  auth_(pin);
  const pays = rows_('Payments', P);
  return {
    pending: pays.filter(p => p.Status === 'PENDING'),
    students: rows_('Students', S).map(s => { const a = account_(s, pays); return {id: a.id, name: a.name, due: a.due, balance: a.balance, active: s.Active !== 'NO', v: S.slice(0, 8).map(k => s[k])}; })
  };
}
function decide(pin, receipt, ok) {
  auth_(pin);
  locked_(() => {
    const p = rows_('Payments', P).find(x => x.Receipt === receipt && x.Status === 'PENDING');
    if (p) sh_('Payments').getRange(p.row, 8).setValue(ok ? 'APPROVED' : 'REJECTED');
  });
  return adminData(pin);
}
function cash(pin, id, month, amount) {
  auth_(pin);
  locked_(() => add_(id, month, amount, 'Cash', '', 'APPROVED'));
  return adminData(pin);
}
// Har line: ID, Name, Course, Mobile, MonthlyFee, StartMonth, Months, OldDues
function addStudents(pin, text) {
  auth_(pin);
  locked_(() => {
    const seen = rows_('Students', S).map(s => s.ID.toUpperCase());
    const list = String(text).split('\n').filter(l => l.trim()).map((l, i) => {
      const v = l.split(/\t|,/).map(clean_);
      const id = v[0].toUpperCase();
      if (!id || !v[1] || !(v[4] > 0) || !/^\d{4}-(0[1-9]|1[0-2])$/.test(v[5]) || !(v[6] > 0 && v[6] <= 60) || seen.includes(id))
        throw new Error('Line ' + (i + 1) + ' galat hai ya ID pehle se hai.');
      seen.push(id);
      return [id, v[1], v[2] || '', v[3] || '', v[4], v[5], v[6], v[7] || '0'];
    });
    if (list.length) sh_('Students').getRange(sh_('Students').getLastRow() + 1, 1, list.length, 8).setValues(list);
  });
  return adminData(pin);
}
function row_(id) {
  const s = rows_('Students', S).find(x => x.ID.toUpperCase() === String(id).toUpperCase());
  if (!s) throw new Error('Student nahi mila');
  return s.row;
}
function editStudent(pin, v) {
  auth_(pin);
  v = v.map(clean_);
  if (!v[1] || !(v[4] > 0) || !/^\d{4}-(0[1-9]|1[0-2])$/.test(v[5]) || !(v[6] > 0 && v[6] <= 60)) throw new Error('Details sahi bharein.');
  locked_(() => sh_('Students').getRange(row_(v[0]), 2, 1, 7).setValues([v.slice(1, 8)]));
  return adminData(pin);
}
// Delete se data mitta nahi, sirf chhup jata hai
function setActive(pin, id, on) {
  auth_(pin);
  locked_(() => sh_('Students').getRange(row_(id), 9).setValue(on ? '' : 'NO'));
  return adminData(pin);
}
