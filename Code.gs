/**
 * Rheem Partner Portal – Google Apps Script back end (v3.1)  ·  RMEA Manufacturing LLC  ·  service.ae@rheem.com
 *
 * What it does
 *  - Checks distributor access codes (tab "Distributors" in the "Rheem Partner Portal" sheet)
 *  - Sends the spare parts list (tab "Parts") to logged-in distributors – the "Internal Cost" column is never sent
 *  - Saves report PDFs to:  My Drive / Rheem Health Check Reports / <Distributor> / <Report type> / YYYY-MM /
 *    and lists every report in the "Report log" sheet
 *
 * Setup (once)
 *  1. Paste this whole file into your Apps Script project (replace the old code). Keep your SECRET word below.
 *  2. Run the function "setup" once (select it at the top, press Run, allow access).
 *     It creates the "Rheem Partner Portal" sheet with Parts and Distributors tabs inside the reports folder.
 *  3. Deploy > Manage deployments > edit > Version: New version > Deploy  (the URL stays the same).
 */

const SECRET = 'ww4_-gW7sT86H2YXT1jAB3eQiUQDhuji';   // legacy key for your own technicians (optional)
const ROOT_FOLDER_NAME = 'Rheem Health Check Reports';
const PORTAL_NAME = 'Rheem Partner Portal';
const LOG_NAME = 'Report log';
const TZ = 'Asia/Dubai';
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
    if (action === 'upload') return json_(upload_(d, dist));
    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}
function doGet() { return ContentService.createTextOutput('Rheem Partner Portal back end is running.'); }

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

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
