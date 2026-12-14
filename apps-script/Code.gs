/**
 * Pueblo Eats — website submission endpoint (v3: flyer photos; writes to the published tab by gid)
 *
 * Lets vendors post a food sale straight from the Pueblo Eats site.
 * Each submission is added as a new row in the SAME "Form Responses"
 * tab the Google Form already fills, so the calendar picks it up exactly
 * like a Form entry. The Google Form keeps working alongside it.
 *
 * Columns are matched by HEADER NAME, not position, so it's safe if
 * columns get reordered or extra columns get added to the sheet.
 *
 * SETUP (one time, signed in as kewaeats@gmail.com):
 *  1. Open the responses spreadsheet → Extensions → Apps Script.
 *  2. Paste this whole file into Code.gs and Save.
 *  3. Deploy → New deployment → type "Web app".
 *       Execute as: Me    Who has access: Anyone
 *  4. Approve the permissions, copy the Web app URL (ends in /exec)
 *     and paste it into SUBMIT_URL near the top of the site's script.
 *  To change later: Deploy → Manage deployments → Edit → New version
 *  (keeps the same URL).
 *
 *  FLYER PHOTOS (v3): a vendor can attach a photo of their flyer. It's
 *  saved to a Drive folder "Pueblo Eats Flyers" in this account, shared
 *  as view-only with anyone who has the link, and its link goes in a
 *  "Flyer photo" column (added to the sheet automatically the first time).
 *  v3 needs Drive permission, so Google will ask you to authorize again
 *  when you deploy the new version.
 */

// The tab the Google Form writes to. Leave as-is unless the tab is renamed;
// if it can't be found, the script looks for the tab that has a
// "Vendor/Business Name" header instead.
const RESPONSES_SHEET_NAME = 'Form Responses 1';
const RESPONSES_SHEET_GID = 1572425320; // the tab the website reads (published CSV gid)

// Where a heads-up goes for each website submission (blank = none).
const NOTIFY_EMAIL = 'kewaeats@gmail.com';

// Drive folder for flyer photos (created automatically if missing).
const FLYER_FOLDER_NAME = 'Pueblo Eats Flyers';
const FLYER_HEADER = 'Flyer photo';
const MAX_PHOTO_BYTES = 6 * 1024 * 1024;

// Website field → every header wording it may appear under in the sheet.
const FIELD_HEADERS = {
  timestamp:   ['Timestamp'],
  email:       ['Email Address', 'Email'],
  vendor:      ['Vendor/Business Name'],
  basedIn:     ['Where are you based?'],
  findYou:     ['Where can buyers find you?'],
  address:     ['Add home address if selling from home.', 'Location details (optional)'],
  date:        ['When is your food sale?'],
  saleUpdate:  ['Sales Update: (only if applicable)', 'Sales Update'],
  time:        ['What time is your food sale?'],
  preorder:    ['Can buyers place pre-orders?'],
  menu:        ['What are you going to sell?', 'What is your menu?'],
  categories:  ['Help buyers find specific kinds of foods. Check all that apply to your food sale.', 'Categories (check all that apply)'],
  fulfillment: ['Pickup only, delivery only, or both?'],
  payment:     ['How can people pay? (mark all that apply)', 'How can people pay?'],
  contact:     ['Contact info and preferences', 'How can people contact you to order?'],
  postContact: ['Can we post your contact info on the site?'],
  notes:       ['Any additional details you want to share with potential buyers?', 'Any additional detail you want to share with potential buyers?'],
  flyer:       [FLYER_HEADER],
  source:      ['Submitted via']   // optional column; only filled if you add it
};

// Menu is required only when there's no flyer photo (checked below).
const REQUIRED = ['vendor', 'findYou', 'date', 'time', 'fulfillment', 'payment', 'contact', 'postContact'];

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // Spam trap: real people never see or fill the "website" field.
    if (data.website) return json({ ok: true });

    const missing = REQUIRED.filter(k => !String(data[k] || '').trim());
    if (missing.length) return json({ ok: false, error: 'Missing: ' + missing.join(', ') });

    const dateObj = parseDate(data.date);
    if (!dateObj) return json({ ok: false, error: 'Bad date' });
    if (!String(data.menu || '').trim() && !data.photo) {
      return json({ ok: false, error: 'Missing: menu or flyer photo' });
    }

    let flyerUrl = '';
    if (data.photo) {
      try {
        flyerUrl = saveFlyer(data.photo, data.vendor, data.date);
      } catch (photoErr) {
        return json({ ok: false, error: 'Photo: ' + photoErr });
      }
    }

    const values = {
      timestamp:   new Date(),
      email:       clean(data.email, 200),
      vendor:      clean(data.vendor, 120),
      basedIn:     clean(data.basedIn, 80),
      findYou:     clean(data.findYou, 120),
      address:     clean(data.address, 200),
      date:        dateObj,
      saleUpdate:  clean(data.saleUpdate, 300),
      time:        clean(data.time, 120),
      preorder:    clean(data.preorder, 300),
      menu:        clean(data.menu, 3000),
      categories:  clean(data.categories, 400),
      fulfillment: clean(data.fulfillment, 40),
      payment:     clean(data.payment, 200),
      contact:     clean(data.contact, 300),
      postContact: clean(data.postContact, 10),
      notes:       clean(data.notes, 1000),
      flyer:       flyerUrl,
      source:      'Website'
    };

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const sheet = findSheet();
      if (flyerUrl) ensureHeader(sheet, FLYER_HEADER);
      const lastCol = sheet.getLastColumn();
      const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
      const row = new Array(lastCol).fill('');
      Object.keys(FIELD_HEADERS).forEach(field => {
        const idx = FIELD_HEADERS[field].map(h => headers.indexOf(h)).find(i => i >= 0);
        if (idx !== undefined) row[idx] = values[field];
      });
      sheet.appendRow(row);
    } finally {
      lock.releaseLock();
    }

    if (data.sendCopy && values.email) sendCopy(values);
    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(NOTIFY_EMAIL, 'New website food sale: ' + values.vendor,
        summary(values));
    }
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  }
}

// Saves a base64 JPEG/PNG to the flyers folder and returns its view link.
function saveFlyer(base64, vendor, date) {
  const bytes = Utilities.base64Decode(String(base64));
  if (bytes.length > MAX_PHOTO_BYTES) throw new Error('too large');
  const isJpeg = (bytes[0] & 0xff) === 0xff && (bytes[1] & 0xff) === 0xd8;
  const isPng = (bytes[0] & 0xff) === 0x89 && bytes[1] === 0x50;
  if (!isJpeg && !isPng) throw new Error('not an image');
  const safeName = String(vendor || 'vendor').replace(/[^\w\s-]/g, '').trim().slice(0, 60) || 'vendor';
  const name = String(date || '').slice(0, 10) + ' ' + safeName + (isPng ? '.png' : '.jpg');
  const blob = Utilities.newBlob(bytes, isPng ? 'image/png' : 'image/jpeg', name);
  const file = getFlyerFolder().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/file/d/' + file.getId() + '/view';
}

function getFlyerFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FLYER_FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* deleted; make a new one */ }
  }
  const it = DriveApp.getFoldersByName(FLYER_FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FLYER_FOLDER_NAME);
  props.setProperty('FLYER_FOLDER_ID', folder.getId());
  return folder;
}

// Adds a header to the end of row 1 if the sheet doesn't have it yet.
function ensureHeader(sheet, header) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  if (headers.indexOf(header) < 0) sheet.getRange(1, lastCol + 1).setValue(header);
}

// Lets you open the /exec URL in a browser to check it's alive.
function doGet() {
  return json({ ok: true, service: 'Pueblo Eats submissions' });
}

function findSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const byGid = ss.getSheets().find(sh => sh.getSheetId() === RESPONSES_SHEET_GID);
  if (byGid) return byGid;
  const named = ss.getSheetByName(RESPONSES_SHEET_NAME);
  if (named) return named;
  const found = ss.getSheets().find(sh => {
    const n = sh.getLastColumn();
    if (!n) return false;
    return sh.getRange(1, 1, 1, n).getValues()[0].map(String).indexOf('Vendor/Business Name') >= 0;
  });
  if (!found) throw new Error('Could not find the form responses tab');
  return found;
}

// Accepts YYYY-MM-DD (from the site's date picker) or M/D/YYYY.
function parseDate(raw) {
  const s = String(raw || '').trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(+m[3], +m[1] - 1, +m[2]);
  return null;
}

// Trims, caps length, and stops a leading = + - @ from being read as a formula.
function clean(v, max) {
  let s = String(v == null ? '' : v).replace(/\r\n?/g, '\n').trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function summary(v) {
  return [
    'Vendor: ' + v.vendor,
    'Date: ' + Utilities.formatDate(v.date, Session.getScriptTimeZone(), 'EEE M/d/yyyy'),
    'Time: ' + v.time,
    'Where: ' + v.findYou + (v.address ? ' — ' + v.address : ''),
    v.saleUpdate ? 'Update: ' + v.saleUpdate : '',
    '', 'Menu:', v.menu || '(see flyer)', '',
    v.flyer ? 'Flyer: ' + v.flyer : '',
    'Pickup/delivery: ' + v.fulfillment,
    'Payment: ' + v.payment,
    'Contact: ' + v.contact + ' (post on site: ' + v.postContact + ')',
    v.notes ? 'Notes: ' + v.notes : ''
  ].filter(l => l !== null).join('\n');
}

function sendCopy(v) {
  MailApp.sendEmail(v.email, 'Your Pueblo Eats food sale post',
    'Thanks for posting on Pueblo Eats! Here is what you sent:\n\n' + summary(v) +
    '\n\nNeed to change something, or sold out early? Post again on the site with the same ' +
    'name and date and fill in "Sales update" — the newest post for that day replaces the old one.\n\n' +
    'https://willpach.github.io/PuebloEats/');
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
