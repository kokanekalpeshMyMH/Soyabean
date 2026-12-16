/**
 * Free guide lead form (Google Apps Script web app)
 * Files: Code.gs, Index (form), Thanks (thank-you page), Privacy (privacy policy), Stop (unsubscribe page).
 * Fill in CONFIG, then Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone.
 *
 * Leads are saved in two tabs of the Google Sheet this script is attached to:
 *   "Guide only"        – people who only want the free guides
 *   "Consultant OK"     – people who ticked the optional box to be contacted by the named consultant
 *
 * Opting out: the person opens the "unsubscribe here" link in the privacy policy
 * (your form link + ?page=stop) and enters their number; their rows are deleted from BOTH tabs.
 * If someone asks you directly to delete their details, use the Sheet menu Leads → "Delete a number".
 */
const CONFIG = {
  BRAND: 'MUMBAI HOME BUYER GUIDES',          // top line of every page, e.g. '@yourhandle'
  GUIDE_TITLE: 'Metro Line 9 Buyer Guide',
  PDF_URL: 'PASTE_GOOGLE_DRIVE_PDF_LINK_HERE',   // Drive → Share → Anyone with the link → Viewer
  // Leave both empty until you work with a registered consultant.
  // When filled, the form shows the optional "share with consultant" box.
  BROKER_NAME: '',
  BROKER_RERA: ''
};

const TAB_GUIDE = 'Guide only';
const TAB_CONSULT = 'Consultant OK';
const HEADERS = ['Submitted at', 'Name', 'WhatsApp', '18+ confirmed', 'Consent: guide',
                 'Consultant', 'Guide', 'Buying in 6 months?', 'Looking for', 'Preferred area', 'Ref'];
const ANSWERS = {
  'Buying in 6 months?': ['Yes', 'Not now'],
  'Looking for': ['1 BHK', '2 BHK', '3 BHK', 'Just learning'],
  'Preferred area': ['Mira-Bhayandar', 'Vasai-Virar', 'Mumbai Suburbs', 'Other']
};

// ---------------- pages ----------------
function doGet(e) {
  const p = (e && e.parameter) || {};
  const page = p.page === 'stop' ? 'Stop' : p.page === 'thanks' ? 'Thanks' : p.page === 'privacy' ? 'Privacy' : 'Index';
  const t = HtmlService.createTemplateFromFile(page);
  t.cfg = CONFIG;
  t.baseUrl = ScriptApp.getService().getUrl();
  t.stopUrl = t.baseUrl + '?page=stop';
  t.privacyUrl = t.baseUrl + '?page=privacy';
  t.ref = /^[0-9a-f-]{36}$/i.test(String(p.ref || '')) ? String(p.ref) : '';
  return t.evaluate()
    .setTitle({Stop: 'Unsubscribe', Thanks: 'Thank you', Privacy: 'Privacy Policy'}[page] || CONFIG.GUIDE_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------------- form submit ----------------
/** Called from the form. Validates everything again on the server before saving. */
function submitLead(d) {
  d = d || {};
  const name = String(d.name || '').trim().replace(/\s+/g, ' ');
  const phone = cleanPhone(d.phone);
  const hasBroker = !!CONFIG.BROKER_NAME;

  if (name.length < 2 || name.length > 60) throw new Error('Please enter your name.');
  if (!/^[6-9]\d{9}$/.test(phone)) throw new Error('Please enter a valid 10-digit mobile number.');
  if (d.adult !== true || d.consent !== true) throw new Error('Please tick the box to continue.');
  const share = hasBroker && d.share === true;

  const ref = Utilities.getUuid();
  withLock(function () {
    tab(share ? TAB_CONSULT : TAB_GUIDE).appendRow([
      new Date(), safe(name), "'" + phone, 'Yes', 'Yes',
      share ? CONFIG.BROKER_NAME + ' (' + CONFIG.BROKER_RERA + ')' : '',
      CONFIG.GUIDE_TITLE, '', '', '', ref
    ]);
  });
  return { ok: true, pdf: CONFIG.PDF_URL, ref: ref };
}

/** Optional thank-you questions. Only updates the row that matches the private ref. */
function markIntent(ref, question, answer) {
  ref = String(ref || '');
  if (!/^[0-9a-f-]{36}$/i.test(ref)) throw new Error('Invalid request.');
  if (!ANSWERS[question] || ANSWERS[question].indexOf(answer) === -1) throw new Error('Invalid answer.');
  return withLock(function () {
    const refCol = HEADERS.indexOf('Ref') + 1, ansCol = HEADERS.indexOf(question) + 1;
    const tabs = [TAB_GUIDE, TAB_CONSULT];
    for (let k = 0; k < tabs.length; k++) {
      const sh = tab(tabs[k]); const last = sh.getLastRow();
      if (last < 2) continue;
      const start = Math.max(2, last - 499);               // recent rows only
      const refs = sh.getRange(start, refCol, last - start + 1, 1).getValues();
      for (let i = refs.length - 1; i >= 0; i--) {
        if (refs[i][0] === ref) { sh.getRange(start + i, ansCol).setValue(answer); return { ok: true }; }
      }
    }
    return { ok: false };
  });
}

// ---------------- opt-out (unsubscribe) ----------------
/** Called from the unsubscribe page. Always answers the same, so it never reveals who is on the list. */
function unsubscribe(phoneInput) {
  const phone = cleanPhone(phoneInput);
  if (!/^[6-9]\d{9}$/.test(phone)) throw new Error('Please enter a valid 10-digit mobile number.');
  deleteByPhone(phone);
  return { ok: true };
}

/** Deletes every row with this number from both tabs. Returns how many rows were removed. */
function deleteByPhone(phone) {
  phone = cleanPhone(phone);
  return withLock(function () {
    const col = HEADERS.indexOf('WhatsApp');
    let removed = 0;
    [TAB_GUIDE, TAB_CONSULT].forEach(function (name) {
      const sh = tab(name); const last = sh.getLastRow();
      if (last < 2) return;
      const vals = sh.getRange(2, col + 1, last - 1, 1).getValues();
      for (let i = vals.length - 1; i >= 0; i--) {             // bottom-up so row numbers stay valid
        if (cleanPhone(vals[i][0]) === phone) { sh.deleteRow(i + 2); removed++; }
      }
    });
    return removed;
  });
}

/** Adds a "Leads" menu to the Sheet, for deletion requests that reach you directly. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Leads')
    .addItem('Delete a number', 'menuDeleteNumber')
    .addToUi();
}

function menuDeleteNumber() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Delete a number', 'Paste the WhatsApp number to delete:', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const phone = cleanPhone(res.getResponseText());
  if (!/^[6-9]\d{9}$/.test(phone)) { ui.alert('That does not look like a 10-digit Indian mobile number.'); return; }
  const n = deleteByPhone(phone);
  ui.alert(n ? 'Deleted ' + n + ' row(s) for ' + phone + ' from both tabs.' : 'No rows found for ' + phone + '.');
}

// ---------------- helpers ----------------
function tab(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Keeps the last 10 digits, so +91 98…, 098… and 98… all match. */
function cleanPhone(v) {
  const d = String(v == null ? '' : v).replace(/\D/g, '');
  return d.length > 10 ? d.slice(-10) : d;
}

/** Stops spreadsheet formula injection (values starting with = + - @). */
function safe(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
