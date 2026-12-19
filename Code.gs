/**
 * Rheem Partner Portal – Google Apps Script back end (v3.3)  ·  RMEA Manufacturing LLC  ·  service.ae@rheem.com
 *
 * What it does
 *  - Checks distributor access codes (tab "Distributors" in the "Rheem Partner Portal" sheet)
 *  - Sends the spare parts list to logged-in distributors. v3.2 reads the live "Rheem Master Parts List (with Dubai stock)"
 *    sheet (tabs "Stock" + "Master Parts List") set in MASTER_ID below; costs, PO numbers and logistics notes are never sent.
 *    If MASTER_ID is empty or cannot be opened, the old "Parts" tab of the portal sheet is used instead.
 *  - v3.2: receives parts carts from the portal, emails them to ORDER_EMAIL (copy to the customer) and logs them
 *    in the "Orders" tab of the portal sheet
 *  - Saves report PDFs to:  My Drive / Rheem Health Check Reports / <Distributor> / <Report type> / YYYY-MM /
 *    and lists every report in the "Report log" sheet
 *
 * Setup (once)
 *  1. Paste this whole file into your Apps Script project (replace the old code). Keep your SECRET word below.
 *  2. Run the function "setup" once (select it at the top, press Run, allow access).
 *     It creates the "Rheem Partner Portal" sheet with Parts and Distributors tabs inside the reports folder.
 *  3. Deploy > Manage deployments > edit > Version: New version > Deploy  (the URL stays the same).
 *  v3.2 update: after pasting, run "setup" once more and allow the new "send email" permission, then deploy a new version.
 */

const SECRET = 'ww4_-gW7sT86H2YXT1jAB3eQiUQDhuji';   // legacy key for your own technicians (optional)
const ROOT_FOLDER_NAME = 'Rheem Health Check Reports';
const PORTAL_NAME = 'Rheem Partner Portal';
const LOG_NAME = 'Report log';
const TZ = 'Asia/Dubai';
const MASTER_ID = '1rl9qpd5ap5Qnwr5aFAY30xOQH8qbf5UnpVLyOQsbWYU';   // "Rheem Master Parts List (with Dubai stock)"
const ORDER_EMAIL = 'service.ae@rheem.com';   // parts carts are emailed here
const MAX_CART_LINES = 200;
const PARTS_HEADERS = ['Part No', 'Description', 'Category', 'Compatible Models', 'Price (USD)', 'Stock Dubai', 'Stock Saudi Arabia', 'Photo URL', 'Notes', 'Internal Cost (hidden)'];
const DIST_HEADERS = ['Access Code', 'Company', 'Short Code', 'Country', 'Contact', 'Active (Yes/No)', 'Notes'];

/* ------------------------------------------------------------------ */
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const action = d.action || 'upload';
    const dist = checkCode_(d.code, d.key);
    if (!dist) return json_({ ok: false, error: 'Invalid or inactive access code' });
    if (action === 'login') return json_({ ok: true, distributor: dist });
    if (action === 'parts') return json_(parts_());
    if (action === 'order') return json_(order_(d, dist));
    if (action === 'upload') return json_(upload_(d, dist));
    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}
function doGet() { return ContentService.createTextOutput('Rheem Partner Portal back end is running (v3.3 – parts from master sheet, model parts lists).'); }

/* ------------------------------------------------------------------ */
function setup() {
  const ss = portal_();
  Logger.log('Portal sheet: ' + ss.getUrl());
}
function root_() { return folder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME); }
function folder_(parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function clean_(s) { return String(s || '').replace(/[\\/:*?"<>|]+/g, '-').trim(); }

function portal_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('PORTAL_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (_) {} }
  const ss = SpreadsheetApp.create(PORTAL_NAME);
  DriveApp.getFileById(ss.getId()).moveTo(root_());
  const p = ss.getSheets()[0]; p.setName('Parts');
  p.appendRow(PARTS_HEADERS);
  [['RH-CAP-45', 'Run capacitor 45 uF 450V', 'Electrical', 'RSPL-24, RSPL-30', 18.5, 42, 15, '', '', 9.2],
   ['RH-CON-30A', 'Contactor 30A 2-pole 24V coil', 'Electrical', 'RSPL-36, RDMH-48', 24, 18, 6, '', '', 12.1],
   ['RH-FM-OD150', 'Outdoor fan motor 150W', 'Motors', 'RSPL-24', 96, 7, 0, '', 'Lead time 3 weeks KSA', 55],
   ['RH-TXV-3T', 'Thermostatic expansion valve 3 TR R410A', 'Refrigeration', 'RDMH-36', 64, 0, 4, '', '', 38],
   ['RH-ODIN-ELM', 'ODIN back-up heating element 2.5 kW', 'Water heating', 'ODIN-HP 200, 270', 42, 25, 12, '', '', 21]].forEach(r => p.appendRow(r));
  p.getRange(1, 1, 1, PARTS_HEADERS.length).setFontWeight('bold').setBackground('#093266').setFontColor('#ffffff');
  p.getRange(1, 10).setBackground('#7a0e1a');
  p.setFrozenRows(1);
  const dsh = ss.insertSheet('Distributors');
  dsh.appendRow(DIST_HEADERS);
  dsh.appendRow(['LEM-2026', 'Leminar Air Conditioning', 'LEM', 'UAE', '', 'Yes', 'Internal team']);
  dsh.appendRow(['DEMO-1234', 'Demo Distributor LLC', 'DEM', 'Saudi Arabia', '', 'Yes', 'Example – change or delete']);
  dsh.getRange(1, 1, 1, DIST_HEADERS.length).setFontWeight('bold').setBackground('#093266').setFontColor('#ffffff');
  dsh.setFrozenRows(1);
  props.setProperty('PORTAL_ID', ss.getId());
  return ss;
}

function checkCode_(code, key) {
  if (code) {
    const sh = portal_().getSheetByName('Distributors');
    const rows = sh.getDataRange().getValues().slice(1);
    for (const r of rows) {
      if (String(r[0]).trim() && String(r[0]).trim().toUpperCase() === String(code).trim().toUpperCase()) {
        if (!/^y/i.test(String(r[5]))) return null;
        return { company: String(r[1]), short: String(r[2] || '').toUpperCase().replace(/[^A-Z0-9]/g, ''), country: String(r[3]) };
      }
    }
    return null;
  }
  if (key && key === SECRET) return { company: '', short: '', country: '' };   // legacy own-team uploads
  return null;
}

function parts_() {
  if (MASTER_ID) { try { return masterParts_(); } catch (err) { Logger.log('Master sheet not read, using Parts tab: ' + err); } }
  return legacyParts_();
}

/* Live catalogue from the master sheet. Only customer-safe columns are sent. */
function masterParts_() {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const st = ss.getSheetByName('Stock');
  if (!st) throw new Error('No "Stock" tab');
  const vals = st.getDataRange().getValues();
  const head = vals.shift().map(h => String(h).toLowerCase().replace(/\s+/g, ' ').trim());
  const col = (...names) => { for (const n of names) { const i = head.findIndex(h => h.indexOf(n) === 0); if (i >= 0) return i; } return -1; };
  const c = { no: col('item code', 'part no'), desc: col('part description', 'description'), cat: col('category'), fam: col('model families', 'model family'),
    price: col('dist price', 'price'), rec: col('recommended'), dxb: col('qty in stock (dubai)', 'qty in stock', 'stock dubai'), ksa: col('qty in stock (saudi', 'stock saudi'),
    onorder: col('qty on order'), alt: col('ordered as', 'alt'), photo: col('photo'), notes: col('customer notes', 'public notes') };
  if (c.no < 0) throw new Error('No "Item Code" column in Stock tab');
  // model numbers per item code, from the Master Parts List tab
  const models = {}, fams = {}, qtys = {};   // qtys[model][itemCode] = qty per unit
  const ml = ss.getSheetByName('Master Parts List');
  if (ml) {
    const mv = ml.getDataRange().getValues(); const mh = mv.shift().map(h => String(h).toLowerCase().trim());
    const iM = mh.indexOf('model'), iF = mh.indexOf('model family'), iC = mh.findIndex(h => h.indexOf('item code') === 0), iQ = mh.findIndex(h => h.indexOf('qty') === 0);
    if (iM >= 0 && iC >= 0) mv.forEach(r => {
      const k = String(r[iC]).trim(); if (!k) return;
      const m = String(r[iM] || '').trim(); if (m) { (models[k] = models[k] || {})[m] = 1; const q = iQ >= 0 ? Number(r[iQ]) : NaN; if (q > 0) (qtys[m] = qtys[m] || {})[k] = Math.max(q, (qtys[m] || {})[k] || 0); }
      const f = iF >= 0 ? String(r[iF] || '').trim() : ''; if (f) (fams[k] = fams[k] || {})[f] = 1;
    });
  }
  const num = v => (v === '' || v == null || isNaN(Number(v))) ? null : Number(v);
  const txt = i => i >= 0 ? (r => String(r[i] == null ? '' : r[i]).trim()) : (() => '');
  const get = {}; Object.keys(c).forEach(k => { get[k] = txt(c[k]); });
  const parts = vals.filter(r => String(r[c.no]).trim()).map(r => {
    const no = String(r[c.no]).trim();
    const fam = Object.keys(fams[no] || {}).sort().join(', ') || get.fam(r);
    return [no, get.desc(r), get.cat(r), Object.keys(models[no] || {}).sort().join(', '), fam,
      c.price >= 0 ? num(r[c.price]) : null, c.dxb >= 0 ? num(r[c.dxb]) : null, c.ksa >= 0 ? num(r[c.ksa]) : null,
      c.onorder >= 0 ? num(r[c.onorder]) : null, get.alt(r), get.photo(r), get.notes(r), /^y/i.test(get.rec(r)) ? 1 : 0];
  });
  const updated = DriveApp.getFileById(MASTER_ID).getLastUpdated().toISOString();
  // bom: qty per unit for each model, as "partIndex:qty,..." (compact)
  const idx = {}; parts.forEach((p, i) => { idx[p[0]] = i; });
  const bom = {}; Object.keys(qtys).forEach(m => { bom[m] = Object.keys(qtys[m]).filter(k => idx[k] != null).map(k => idx[k] + ':' + qtys[m][k]).join(','); });
  return { ok: true, updated, currency: 'USD', fields: ['no', 'desc', 'cat', 'models', 'fam', 'price', 'dxb', 'ksa', 'onorder', 'alt', 'photo', 'notes', 'rec'], parts, bom };
}

function legacyParts_() {
  const ss = portal_(); const sh = ss.getSheetByName('Parts');
  const vals = sh.getDataRange().getValues();
  const head = vals.shift().map(h => String(h).toLowerCase());
  const col = name => head.findIndex(h => h.indexOf(name) === 0);
  const c = { no: col('part no'), desc: col('description'), cat: col('category'), models: col('compatible'), price: col('price'), dxb: col('stock dubai'), ksa: col('stock saudi'), photo: col('photo'), notes: col('notes') };
  const parts = vals.filter(r => String(r[c.no]).trim()).map(r => [
    String(r[c.no]).trim(), String(r[c.desc] || ''), String(r[c.cat] || ''), String(c.models >= 0 ? r[c.models] || '' : ''),
    r[c.price] === '' ? null : Number(r[c.price]), r[c.dxb] === '' ? null : Number(r[c.dxb]), r[c.ksa] === '' ? null : Number(r[c.ksa]),
    String(c.photo >= 0 ? r[c.photo] || '' : ''), String(c.notes >= 0 ? r[c.notes] || '' : '')]);
  const updated = DriveApp.getFileById(ss.getId()).getLastUpdated().toISOString();
  return { ok: true, updated, currency: 'USD', fields: ['no', 'desc', 'cat', 'models', 'price', 'dxb', 'ksa', 'photo', 'notes'], parts };
}

function upload_(d, dist) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!d.pdf || !d.name) return { ok: false, error: 'Missing file' };
    let f = root_();
    if (dist.company) f = folder_(f, clean_(dist.company));
    if (d.folder) f = folder_(f, clean_(d.folder));
    f = folder_(f, d.month || Utilities.formatDate(new Date(), TZ, 'yyyy-MM'));
    const name = clean_(d.name);
    const old = f.getFilesByName(name); while (old.hasNext()) old.next().setTrashed(true);
    const file = f.createFile(Utilities.newBlob(Utilities.base64Decode(d.pdf), 'application/pdf', name));
    log_(d.meta || {}, file, dist);
    return { ok: true, url: file.getUrl(), id: file.getId() };
  } finally { try { lock.releaseLock(); } catch (_) {} }
}

function log_(m, file, dist) {
  const props = PropertiesService.getScriptProperties();
  let ss = null; const id = props.getProperty('LOG_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (_) { ss = null; } }
  const H = ['Uploaded', 'Report no.', 'Inspection date', 'Customer', 'Customer type', 'Mobile', 'Property', 'Community', 'City, Country',
    'Units', 'Overall condition', 'Attention items', 'Faulty items', 'Technician', 'Company', 'GPS', 'PDF', 'Report type', 'Distributor'];
  if (!ss) {
    ss = SpreadsheetApp.create(LOG_NAME); DriveApp.getFileById(ss.getId()).moveTo(root_()); props.setProperty('LOG_ID', ss.getId());
    const sh0 = ss.getSheets()[0]; sh0.appendRow(H); sh0.setFrozenRows(1);
  }
  const sh = ss.getSheets()[0];
  if (sh.getLastColumn() < H.length) sh.getRange(1, 1, 1, H.length).setValues([H]);
  sh.getRange(1, 1, 1, H.length).setFontWeight('bold').setBackground('#093266').setFontColor('#ffffff');
  const row = [new Date(), m.report_no || '', m.date || '', m.customer || '', m.role || '', m.mobile || '', m.property || '', m.community || '', m.emirate || '',
    m.units || '', m.overall || '', m.att || 0, m.bad || 0, m.tech || '', m.company || '', m.gps || '', file.getUrl(), m.type || 'General Inspection', dist.company || ''];
  const last = sh.getLastRow();
  if (m.report_no && last > 1) {
    const nos = sh.getRange(2, 2, last - 1, 1).getValues();
    for (let i = 0; i < nos.length; i++) if (String(nos[i][0]) === String(m.report_no)) { sh.getRange(i + 2, 1, 1, row.length).setValues([row]); return; }
  }
  sh.appendRow(row);
}

/* ------------------------------------------------------------------ */
/* Parts cart from the portal: email to ORDER_EMAIL (copy to customer) + log in "Orders" tab */
function order_(d, dist) {
  const c = d.customer || {};
  const email = String(c.email || '').trim();
  if (!String(c.name || '').trim()) return { ok: false, error: 'Please enter your name' };
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { ok: false, error: 'Please enter a valid email address' };
  const lines = (Array.isArray(d.items) ? d.items : []).map(i => ({ no: String(i.no || '').trim(), qty: Math.floor(Number(i.qty)) }))
    .filter(i => i.no && i.qty > 0 && i.qty < 100000);
  if (!lines.length) return { ok: false, error: 'The cart is empty' };
  if (lines.length > MAX_CART_LINES) return { ok: false, error: 'Too many lines – please split the request' };
  // descriptions, prices and stock come from the catalogue, not from the phone
  const cat = {}; try { parts_().parts.forEach(p => { cat[p[0]] = p; }); } catch (_) { }
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const now = new Date();
    const ref = 'PR-' + Utilities.formatDate(now, TZ, 'yyMMdd-HHmm') + '-' + Math.random().toString(36).slice(2, 5).toUpperCase();
    const esc = v => String(v == null ? '' : v).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));
    let total = 0, unpriced = 0;
    const rows = lines.map((l, i) => {
      const p = cat[l.no] || [];
      const price = typeof p[5] === 'number' ? p[5] : null;
      if (price == null) unpriced++; else total += price * l.qty;
      const stock = typeof p[6] === 'number' ? (p[6] > 0 ? 'In stock (' + p[6] + ')' : (p[8] > 0 ? 'On order' : 'Out of stock')) : (p[8] > 0 ? 'On order' : '-');
      return { i: i + 1, no: l.no, desc: p[1] || '(not in catalogue)', qty: l.qty, price, line: price == null ? null : price * l.qty, stock };
    });
    const money = v => v == null ? 'On request' : 'USD ' + v.toFixed(2);
    const who = [['Name', c.name], ['Company', c.company || dist.company], ['Email', email], ['Phone', c.phone], ['Project / job ref.', c.ref], ['Deliver to', c.deliver], ['Notes', c.notes], ['Portal account', dist.company]]
      .filter(r => String(r[1] || '').trim());
    const html = '<div style="font-family:Arial,Helvetica,sans-serif;color:#111821;font-size:14px">'
      + '<div style="background:#1B365D;color:#fff;padding:14px 18px;border-bottom:4px solid #E4002B"><b style="font-size:18px">Rheem spare parts request</b><br>' + esc(ref) + ' · ' + esc(Utilities.formatDate(now, TZ, 'd MMM yyyy, HH:mm')) + ' (Dubai)</div>'
      + '<table style="margin:14px 0;border-collapse:collapse">' + who.map(r => '<tr><td style="padding:3px 14px 3px 0;color:#515254">' + esc(r[0]) + '</td><td style="padding:3px 0"><b>' + esc(r[1]) + '</b></td></tr>').join('') + '</table>'
      + '<table style="border-collapse:collapse;width:100%;font-size:13px"><tr style="background:#EEF0F3">'
      + ['#', 'Part no.', 'Description', 'Qty', 'Unit price', 'Line total', 'Stock'].map(h => '<th style="text-align:left;padding:7px;border-bottom:2px solid #1B365D">' + h + '</th>').join('') + '</tr>'
      + rows.map(r => '<tr>' + [r.i, '<b>' + esc(r.no) + '</b>', esc(r.desc), r.qty, money(r.price), money(r.line), esc(r.stock)].map(v => '<td style="padding:7px;border-bottom:1px solid #DDE1E7;vertical-align:top">' + v + '</td>').join('') + '</tr>').join('')
      + '</table><p style="margin:12px 0 0"><b>Total (priced items): USD ' + total.toFixed(2) + '</b>' + (unpriced ? ' · ' + unpriced + ' item(s) price on request' : '') + '</p>'
      + '<p style="color:#515254;font-size:12px">Prices in USD, excluding VAT and delivery. Stock is indicative; Rheem will confirm availability, price and delivery. This is a request, not a confirmed order.</p></div>';
    const plain = 'Rheem spare parts request ' + ref + '\n\n' + who.map(r => r[0] + ': ' + r[1]).join('\n') + '\n\n'
      + rows.map(r => r.i + '. ' + r.no + ' – ' + r.desc + ' – qty ' + r.qty + ' – ' + money(r.price)).join('\n') + '\n\nTotal (priced items): USD ' + total.toFixed(2);
    MailApp.sendEmail({ to: ORDER_EMAIL, cc: email, replyTo: email, name: 'Rheem Partner Portal',
      subject: 'Spare parts request ' + ref + ' – ' + (c.company || dist.company || c.name), body: plain, htmlBody: html });
    const ss = portal_();
    let sh = ss.getSheetByName('Orders');
    const H = ['Received', 'Reference', 'Portal account', 'Name', 'Company', 'Email', 'Phone', 'Project / job ref.', 'Deliver to', 'Notes', 'Lines', 'Total USD (priced)', 'Items', 'Status'];
    if (!sh) { sh = ss.insertSheet('Orders'); sh.appendRow(H); sh.getRange(1, 1, 1, H.length).setFontWeight('bold').setBackground('#093266').setFontColor('#ffffff'); sh.setFrozenRows(1); }
    sh.appendRow([now, ref, dist.company || '', c.name || '', c.company || '', email, c.phone || '', c.ref || '', c.deliver || '', c.notes || '', rows.length, Math.round(total * 100) / 100,
      rows.map(r => r.no + ' x' + r.qty).join(', '), 'New']);
    return { ok: true, ref, total, unpriced };
  } finally { try { lock.releaseLock(); } catch (_) { } }
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
