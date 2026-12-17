/**
 * دخل و خرج VIP — ذخیره‌سازی در Google Sheets
 * 1) یک Google Sheet جدید بسازید.  2) Extensions > Apps Script  3) این کد را جای کد قبلی بگذارید.
 * 4) مقدار KEY را به یک رمز دلخواه (بلند و سخت) تغییر دهید.
 * 5) Deploy > New deployment > Web app  (Execute as: Me — Who has access: Anyone)
 */
const KEY = 'CHANGE_ME_TO_A_LONG_SECRET';
const CHUNK = 40000;

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function doGet(e) {
  if (!e || !e.parameter || e.parameter.key !== KEY) return out_({ ok: false, error: 'کلید اشتباه است' });
  const sh = sheet_('state');
  const n = sh.getLastRow();
  if (n === 0) return out_({ ok: true, state: null });
  const parts = sh.getRange(1, 1, n, 1).getValues().map(r => r[0]);
  try { return out_({ ok: true, state: JSON.parse(parts.join('')) }); }
  catch (err) { return out_({ ok: false, error: 'داده خراب است' }); }
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'درخواست نامعتبر' }); }
  if (b.key !== KEY) return out_({ ok: false, error: 'کلید اشتباه است' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const json = JSON.stringify(b.state);
    const parts = [];
    for (let i = 0; i < json.length; i += CHUNK) parts.push([json.substring(i, i + CHUNK)]);
    const sh = sheet_('state');
    sh.clearContents();
    sh.getRange(1, 1, parts.length, 1).setValues(parts);
    dailyBackup_(parts);
    writeTables_(b.state);
    return out_({ ok: true });
  } finally { lock.releaseLock(); }
}

// هر روز یک نسخه‌ی پشتیبان در برگه‌ی backups ذخیره می‌شود (۳۰ روز اخیر)
function dailyBackup_(parts) {
  const sh = sheet_('backups');
  const today = Utilities.formatDate(new Date(), 'Asia/Tehran', 'yyyy-MM-dd');
  const last = sh.getLastRow();
  if (last > 0 && sh.getRange(last, 1).getValue() === today) return;
  sh.appendRow([today].concat(parts.map(p => p[0])));
  if (sh.getLastRow() > 30) sh.deleteRow(1);
}

// جدول‌های خوانا برای دیدن داده‌ها در خود Sheet (فقط خواندنی؛ ویرایش داخل اپ انجام شود)
function writeTables_(s) {
  const cat = {}; (s.cats || []).forEach(c => cat[c.id] = c.n);
  const nm = c => String(c).indexOf('src:') === 0 ? String(c).slice(4) : (cat[c] || c);
  const tx = sheet_('تراکنش‌ها'); tx.clearContents();
  const rows = [['سال', 'ماه', 'روز', 'نوع', 'مبلغ (تومان)', 'دسته/منبع', 'توضیح']];
  (s.tx || []).forEach(t => rows.push([t.y, t.m, t.d, t.t === 'i' ? 'درآمد' : 'هزینه', t.a, nm(t.c), t.n || '']));
  tx.getRange(1, 1, rows.length, 7).setValues(rows);
  const cu = {}; (s.cu || []).forEach(c => cu[c.id] = c.n);
  const ld = sheet_('مشتریان'); ld.clearContents();
  const r2 = [['مشتری', 'سال', 'ماه', 'روز', 'نوع', 'مبلغ', 'تعداد جلسه']];
  (s.led || []).forEach(l => r2.push([cu[l.cu] || '', l.y, l.m, l.d, ({ s: 'جلسه', p: 'دریافتی', b: 'بدهی قبلی' })[l.k] || l.k, l.a, l.c || 0]));
  ld.getRange(1, 1, r2.length, 7).setValues(r2);
  const db = sheet_('بدهی‌ها'); db.clearContents();
  const r3 = [['عنوان', 'کل', 'قسط ماهانه', 'پرداخت‌شده', 'مانده']];
  (s.debts || []).forEach(d => r3.push([d.n, d.t, d.m, d.p, d.t - d.p]));
  db.getRange(1, 1, r3.length, 5).setValues(r3);
}
