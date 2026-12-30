// 💊 ঔষধের হিসাব — গুগল শিটে সেভ, দামের খোঁজ, তারিখ অনুযায়ী Drive ব্যাকআপ
// নিচের লেখাটা মুছে নিজের একটা কঠিন গোপন কোড বসান (অ্যাপেও একই কোড দেবেন)
var SECRET = 'এখানে-নিজের-গোপন-কোড-লিখুন';

var PL = ['নিজের', 'মায়ের', 'স্ত্রীর', 'লিমনের'];
function plabel_(L) { return L.pk < 4 ? PL[L.pk] : (String(L.pn || '').trim() || 'অন্য'); }
function tab_(n) { var ss = SpreadsheetApp.getActive(); return ss.getSheetByName(n) || ss.insertSheet(n); }
function doGet() { return ContentService.createTextOutput('ঔষধের হিসাব API চালু আছে। অ্যাপ থেকে ব্যবহার করুন।'); }

// ---------- সেভ ও লোড ----------
function readAll_() {
  var t = tab_('তালিকাসমূহ'), n = t.getLastRow() - 1, lists = [];
  if (n > 0) lists = t.getRange(2, 8, n, 1).getValues().map(function (r) { try { return JSON.parse(r[0]); } catch (e) { return null; } }).filter(Boolean);
  var st = {};
  try { st = JSON.parse(tab_('সেটিংস').getRange('B1').getValue() || '{}'); } catch (e) {}
  return { lists: lists, theme: st.theme || '', su: st.su || 0, dead: st.dead || {}, updatedAt: st.updatedAt || 0 };
}
function total_(L) {
  var s = 0; (L.rows || []).forEach(function (r) { s += (Number(r.qty) || 0) * (Number(r.price) || 0); });
  var t = Math.round(s), c = Math.round(t * (Number(L.com) || 0) / 100);
  return { t: t, c: c, b: t - c };
}
function saveAll(d) {
  var t = tab_('তালিকাসমূহ'), f = tab_('ঔষধসমূহ');
  var lists = (d.lists || []).slice().sort(function (a, b) { return a.date < b.date ? 1 : -1; });
  t.clear(); f.clear();
  t.getRange(1, 1, 1, 8).setValues([['তারিখ', 'কার জন্য', 'শিরোনাম', 'মোট টাকা', 'কমিশন %', 'মোট বিল', 'ঔষধ সংখ্যা', 'ডেটা (মুছবেন না)']]).setFontWeight('bold');
  f.getRange(1, 1, 1, 9).setValues([['তারিখ', 'কার জন্য', 'শিরোনাম', 'ঔষধ', 'দিন', 'প্রতিদিনের পরিমাণ', 'পরিমাণ (পিস)', 'মূল্য (প্রতি পিস)', 'টাকা']]).setFontWeight('bold');
  t.setFrozenRows(1); f.setFrozenRows(1);
  t.getRange('A2:A').setNumberFormat('@'); f.getRange('A2:A').setNumberFormat('@');
  var a = [], b = [];
  lists.forEach(function (L) {
    var x = total_(L), p = plabel_(L);
    a.push([L.date, p, L.title, x.t, L.com || 0, x.b, (L.rows || []).filter(function (r) { return r.name; }).length, JSON.stringify(L)]);
    (L.rows || []).forEach(function (r) {
      if (r.name) b.push([L.date, p, L.title, r.name, r.days, r.per, r.qty, r.price, (Number(r.qty) || 0) * (Number(r.price) || 0)]);
    });
  });
  if (a.length) t.getRange(2, 1, a.length, 8).setValues(a);
  if (b.length) f.getRange(2, 1, b.length, 9).setValues(b);
  var s = tab_('সেটিংস');
  s.getRange('A1').setValue('ডেটা (মুছবেন না)');
  s.getRange('B1').setValue(JSON.stringify({ theme: d.theme || '', su: d.su || 0, dead: d.dead || {}, updatedAt: d.updatedAt || Date.now() }));
  return true;
}

// ---------- Drive ব্যাকআপ (তারিখ-ঘণ্টা অনুযায়ী, সর্বশেষ ৬০টি) ----------
function folder_(n) { var it = DriveApp.getFoldersByName(n); return it.hasNext() ? it.next() : DriveApp.createFolder(n); }
function put_(f, name, txt) { var it = f.getFilesByName(name); if (it.hasNext()) it.next().setContent(txt); else f.createFile(name, txt, MimeType.PLAIN_TEXT); }
function backupNow() {
  var f = folder_('ঔষধের হিসাব ব্যাকআপ');
  var txt = JSON.stringify({ savedAt: new Date().toISOString(), data: readAll_() }, null, 1);
  put_(f, 'latest.json', txt);
  put_(f, 'backup-' + Utilities.formatDate(new Date(), 'Asia/Dhaka', 'yyyy-MM-dd-HH') + '.json', txt);
  var a = [], it = f.getFiles();
  while (it.hasNext()) { var x = it.next(); if (/^backup-/.test(x.getName())) a.push(x); }
  a.sort(function (p, q) { return p.getName() < q.getName() ? 1 : -1; });
  a.slice(60).forEach(function (x) { x.setTrashed(true); });
  return true;
}
function setupAutoBackup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'backupNow') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('backupNow').timeBased().everyDays(1).atHour(2).create();
}
function listBackups_() {
  var f = folder_('ঔষধের হিসাব ব্যাকআপ'), a = [], it = f.getFiles();
  while (it.hasNext()) { var x = it.next(); if (/^backup-/.test(x.getName())) a.push({ id: x.getId(), name: x.getName().replace('backup-', '').replace('.json', '') }); }
  a.sort(function (p, q) { return p.name < q.name ? 1 : -1; });
  return a.slice(0, 40);
}
function getBackup_(id) { return JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString()).data; }

// ---------- দাম খোঁজা ----------
function brandOf_(n) {
  var s = String(n).split('/')[0].replace(/\(.*?\)/g, '').split(/[-–]\s*\d|\d/)[0];
  return s.replace(/[-–]\s*(inj|tab|cap|syp|susp|drop|cream|gel)\.?\s*$/i, '').replace(/[-–\s.]+$/, '').trim();
}
function strengthKey_(n) {
  var m = /(\d+(?:\.\d+)?)\s*(mg|mcg|gm|g|ml|iu|%)/i.exec(String(n).split('/')[0]);
  return m ? m[1].replace('.', '') + '-' + m[2].toLowerCase() : '';
}
function slug_(s) { return String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, ''); }
function lev_(a, b) {
  var p = [], i, j; for (j = 0; j <= b.length; j++) p[j] = j;
  for (i = 1; i <= a.length; i++) { var c = [i]; for (j = 1; j <= b.length; j++) c[j] = Math.min(p[j] + 1, c[j - 1] + 1, p[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); p = c; }
  return p[b.length];
}
function priceFrom_(html) {
  var m = /Unit\s*Price\s*:?\s*(?:<[^>]*>|&[a-z#0-9]+;|\s|৳|Tk\.?|BDT)*([0-9][0-9,]*(?:\.[0-9]+)?)/i.exec(html);
  var v = m ? parseFloat(m[1].replace(/,/g, '')) : 0;
  return v > 0 ? v : 0;
}
// ক) আপনার গুগল শিটে ইমপোর্ট করা medicine.csv ("মূল্য-তালিকা" ট্যাব) থেকে, নাম একটু ভুল হলেও মিলিয়ে
function priceFuzzy_(q) {
  var s = SpreadsheetApp.getActive().getSheetByName('মূল্য-তালিকা');
  if (!s) return { ok: true, rows: [], note: '"মূল্য-তালিকা" ট্যাব নেই' };
  var lc = s.getLastColumn(), lr = s.getLastRow();
  var head = s.getRange(1, 1, 1, lc).getValues()[0].map(function (x) { return String(x).toLowerCase(); });
  function col() { for (var k = 0; k < arguments.length; k++) for (var i = 0; i < head.length; i++) if (arguments[k].test(head[i])) return i; return -1; }
  var cN = col(/brand\s*name/, /^name$/, /brand/), cS = col(/strength/), cF = col(/dosage|form/), cM = col(/manufactur|company/), cP = col(/package.*contain/, /price/), cZ = col(/package.*size/);
  if (cN < 0 || lr < 2) return { ok: true, rows: [], note: 'ব্র্যান্ড কলাম নেই' };
  var bq = slug_(brandOf_(q)).replace(/-/g, ''), sk = strengthKey_(q);
  if (bq.length < 2) return { ok: true, rows: [] };
  var names = s.getRange(2, cN + 1, lr - 1, 1).getValues(), str = cS >= 0 ? s.getRange(2, cS + 1, lr - 1, 1).getValues() : null, sc = [];
  for (var i = 0; i < names.length; i++) {
    var b = String(names[i][0]).toLowerCase().replace(/[^a-z0-9]+/g, ''); if (!b) continue;
    var v = 0;
    if (b === bq) v = 100; else if (b.indexOf(bq) === 0) v = 85 - Math.min(b.length - bq.length, 20);
    else if (bq.indexOf(b) === 0 && b.length >= 4) v = 70; else if (b.indexOf(bq) > 0) v = 60;
    else { var d = lev_(bq, b); if (d <= Math.max(1, Math.floor(bq.length * 0.3))) v = 55 - d * 8; }
    if (v <= 0) continue;
    if (sk && str && String(str[i][0]).toLowerCase().replace(/\s+/g, '-').replace('.', '').indexOf(sk) >= 0) v += 15;
    sc.push([v, i]);
  }
  sc.sort(function (a, b) { return b[0] - a[0]; });
  var rows = sc.slice(0, 8).map(function (z) {
    var v = s.getRange(z[1] + 2, 1, 1, lc).getValues()[0], txt = (cP >= 0 ? v[cP] : '') + ' ' + (cZ >= 0 ? v[cZ] : '');
    var m = /unit\s*price[^0-9]*([0-9]+(?:\.[0-9]+)?)/i.exec(txt) || /[৳]\s*([0-9]+(?:\.[0-9]+)?)/.exec(txt);
    return { name: String(v[cN]) + (cS >= 0 && v[cS] ? ' ' + v[cS] : ''), form: cF >= 0 ? String(v[cF]) : '', mfr: cM >= 0 ? String(v[cM]) : '', unit: m ? Number(m[1]) : 0 };
  });
  return { ok: true, rows: rows };
}
// খ) MedEx থেকে সরাসরি (গুগলের সার্ভার থেকে খুলতে দিলে)
function priceLive_(q) {
  try {
    var br = brandOf_(q); if (!br) return { ok: true, rows: [] };
    var opt = { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36' } };
    var html = UrlFetchApp.fetch('https://medex.com.bd/search?search=' + encodeURIComponent(br), opt).getContentText();
    var re = /\/brands\/(\d+)\/([a-z0-9\-]+)/gi, m, seen = {}, c = [], bs = slug_(br), sk = strengthKey_(q);
    while ((m = re.exec(html))) if (!seen[m[1]]) { seen[m[1]] = 1; c.push({ id: m[1], slug: m[2] }); }
    var pool = c.filter(function (x) { return x.slug.indexOf(bs) === 0; });
    if (!pool.length) pool = c.filter(function (x) { return x.slug.indexOf(bs) >= 0; });
    if (sk) pool.sort(function (a, b) { return (b.slug.indexOf('-' + sk + '-') >= 0 ? 1 : 0) - (a.slug.indexOf('-' + sk + '-') >= 0 ? 1 : 0); });
    pool = pool.slice(0, 6);
    if (!pool.length) return { ok: true, rows: [], note: 'MedEx-এ মিল পাওয়া যায়নি বা পাতা খুলতে দেয়নি' };
    var reqs = pool.map(function (x) { return { url: 'https://medex.com.bd/brands/' + x.id + '/' + x.slug, muteHttpExceptions: true, followRedirects: true, headers: opt.headers }; });
    var rows = UrlFetchApp.fetchAll(reqs).map(function (r, i) {
      var h = r.getContentText(), t = /<title>([^<]*)<\/title>/i.exec(h), p = t ? t[1].split('|').map(function (z) { return z.trim(); }) : [];
      return { name: p.length >= 3 ? p[0] + ' ' + p[1] : pool[i].slug, form: p[2] || '', mfr: p.length >= 5 ? p[4] : '', unit: priceFrom_(h), url: reqs[i].url };
    });
    return { ok: true, rows: rows };
  } catch (e) { return { ok: true, rows: [], note: 'MedEx থেকে আনা যায়নি' }; }
}

// ---------- অ্যাপের সাথে যোগাযোগ ----------
function doPost(e) {
  var b = {}, out;
  try { b = JSON.parse(e.postData.contents); } catch (x) {}
  try {
    if (SECRET.indexOf('এখানে') === 0) out = { ok: false, error: 'Code.gs-এ SECRET বদলানো হয়নি' };
    else if (b.key !== SECRET) out = { ok: false, error: 'গোপন কোড ভুল' };
    else if (b.action === 'get') { var d = readAll_(); out = { ok: true, data: d, updatedAt: d.updatedAt }; }
    else if (b.action === 'save') { saveAll(b.data); out = { ok: true }; }
    else if (b.action === 'backup') { backupNow(); out = { ok: true }; }
    else if (b.action === 'blist') out = { ok: true, list: listBackups_() };
    else if (b.action === 'bget') out = { ok: true, data: getBackup_(b.id) };
    else if (b.action === 'fuzzy') out = priceFuzzy_(String(b.q || ''));
    else if (b.action === 'live') out = priceLive_(String(b.q || ''));
    else out = { ok: false, error: 'অজানা কাজ' };
  } catch (err) { out = { ok: false, error: String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
