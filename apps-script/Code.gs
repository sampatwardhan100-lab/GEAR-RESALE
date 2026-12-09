/**
 * Mahesh Tinaikar Estate Sale — Google Sheet backend for the catalogue website.
 *
 * Paste this into the spreadsheet: Extensions → Apps Script → replace Code.gs → Save.
 * Then Deploy → New deployment → Web app
 *     Execute as: Me      Who has access: Anyone
 * Copy the Web app URL (ends in /exec) into SHEET_API_URL at the top of the HTML file.
 *
 * Tabs used:
 *   Website Listings  — one row per item. The website reads columns A–J only.
 *                        K–O (sold price, buyer, private notes, last updated) never leave the sheet.
 *   Inquiries Log     — every WhatsApp / Email inquiry button press on the website.
 *   Change Log        — every change, made on the website (Team mode) or typed in the sheet.
 *   Site Settings     — contact details shown on the site + the private admin passcode.
 */

var TAB_LISTINGS = 'Website Listings';
var TAB_INQUIRIES = 'Inquiries Log';
var TAB_CHANGES = 'Change Log';
var TAB_SETTINGS = 'Site Settings';

// Column positions in "Website Listings" (1-based)
var COL = {
  ref: 1, category: 2, name: 3, desc: 4, retail: 5, resale: 6, unit: 7, status: 8,
  show: 9, photos: 10, soldPrice: 11, buyer: 12, notes: 13, updated: 14, updatedBy: 15
};
var PUBLIC_FIELDS = ['ref', 'category', 'name', 'desc', 'retail', 'resale', 'unit', 'status', 'show', 'photos'];
var TZ = 'Asia/Kolkata';

// ---------------------------------------------------------------------------
// Website → Sheet (read)
// ---------------------------------------------------------------------------
function doGet(e) {
  return json_(buildPublicPayload_());
}

function buildPublicPayload_() {
  var sh = sheet_(TAB_LISTINGS);
  var last = sh.getLastRow();
  var items = [];
  if (last >= 2) {
    var rows = sh.getRange(2, 1, last - 1, COL.photos).getDisplayValues();
    rows.forEach(function (r) {
      var ref = normRef_(r[COL.ref - 1]);
      if (!ref || !String(r[COL.name - 1]).trim()) return;
      if (String(r[COL.show - 1]).trim().toLowerCase() === 'no') return;
      items.push({
        ref: ref,
        category: r[COL.category - 1],
        name: r[COL.name - 1],
        desc: r[COL.desc - 1],
        retail: r[COL.retail - 1],
        resale: r[COL.resale - 1],
        unit: r[COL.unit - 1],
        status: normStatus_(r[COL.status - 1]),
        photos: parsePhotos_(r[COL.photos - 1])
      });
    });
  }
  var s = readSettings_();
  return {
    ok: true,
    updated: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'),
    settings: {
      contactName: s['Contact Name'] || '',
      whatsapp: String(s['WhatsApp Number'] || '').replace(/[^0-9]/g, ''),
      email: s['Inquiry Email'] || '',
      notice: s['Site Notice'] || ''
    },
    items: items
  };
}

// ---------------------------------------------------------------------------
// Website → Sheet (write): inquiries and Team-mode edits
// ---------------------------------------------------------------------------
function doPost(e) {
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return json_({ ok: false, error: 'Bad request' }); }

  var action = String(body.action || '');
  if (action === 'inquiry') return json_(logInquiry_(body));

  // Everything below needs the admin passcode from Site Settings.
  if (!checkPass_(body.passcode)) return json_({ ok: false, error: 'Wrong passcode' });
  if (action === 'login') return json_({ ok: true });

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (action === 'update') return json_(updateItem_(body.ref, body.changes || {}, false));
    if (action === 'add') return json_(updateItem_(body.ref, body.changes || {}, true));
    if (action === 'hide') return json_(updateItem_(body.ref, { show: 'No' }, false));
    return json_({ ok: false, error: 'Unknown action' });
  } finally {
    lock.releaseLock();
  }
}

function logInquiry_(b) {
  var clip = function (v, n) { return String(v == null ? '' : v).slice(0, n || 500); };
  var refs = (b.refs || []).map(function (r) { return '#' + clip(r, 12); }).join(', ');
  sheet_(TAB_INQUIRIES).appendRow([
    stamp_(),
    clip(b.channel, 20) === 'email' ? 'Email' : 'WhatsApp',
    (b.refs || []).length > 1 ? 'Multi-item (' + b.refs.length + ')' : 'Single item',
    refs,
    clip((b.items || []).join('\n'), 2000),
    clip((b.prices || []).join('\n'), 1000),
    clip(b.device, 60),
    'New', '', ''
  ]);
  return { ok: true };
}

function updateItem_(ref, changes, isNew) {
  ref = normRef_(ref);
  if (!ref) return { ok: false, error: 'Missing ref' };
  var sh = sheet_(TAB_LISTINGS);
  var row = findRow_(sh, ref);
  if (row && isNew) return { ok: false, error: 'Ref #' + ref + ' already exists' };
  if (!row && !isNew) return { ok: false, error: 'Ref #' + ref + ' not found' };
  if (!row) {
    row = sh.getLastRow() + 1;
    sh.getRange(row, COL.ref).setNumberFormat('@').setValue(ref);
    sh.getRange(row, COL.show).setValue('Yes');
    sh.getRange(row, COL.status).setValue('Available');
    logChange_(ref, changes.name || '', 'Item', '', 'Added', 'Website (Team mode)');
  }
  var itemName = sh.getRange(row, COL.name).getDisplayValue() || changes.name || '';
  Object.keys(changes).forEach(function (field) {
    if (PUBLIC_FIELDS.indexOf(field) === -1 || field === 'ref') return;
    var val = changes[field];
    if (field === 'photos' && typeof val !== 'string') val = serializePhotos_(val);
    if (field === 'status') val = normStatus_(val);
    var cell = sh.getRange(row, COL[field]);
    var old = cell.getDisplayValue();
    if (String(old) === String(val)) return;
    cell.setValue(val);
    logChange_(ref, itemName, headerFor_(field), old, val, 'Website (Team mode)');
  });
  sh.getRange(row, COL.updated).setValue(stamp_());
  sh.getRange(row, COL.updatedBy).setValue('Website (Team mode)');
  return { ok: true, ref: ref };
}

// ---------------------------------------------------------------------------
// Edits typed directly in the sheet → Change Log + Last Updated stamp
// (simple trigger, runs automatically — no setup needed)
// ---------------------------------------------------------------------------
function onEdit(e) {
  try {
    var sh = e.range.getSheet();
    if (sh.getName() !== TAB_LISTINGS || e.range.getRow() < 2) return;
    var col = e.range.getColumn();
    if (col >= COL.updated) return;
    var rowsCount = e.range.getNumRows(), colsCount = e.range.getNumColumns();
    for (var i = 0; i < rowsCount; i++) {
      var r = e.range.getRow() + i;
      var ref = normRef_(sh.getRange(r, COL.ref).getDisplayValue());
      var name = sh.getRange(r, COL.name).getDisplayValue();
      if (rowsCount === 1 && colsCount === 1) {
        logChange_(ref, name, sh.getRange(1, col).getDisplayValue(),
          e.oldValue == null ? '' : e.oldValue, e.value == null ? '' : e.value, 'Sheet edit');
      } else {
        logChange_(ref, name, 'Multiple cells', '', '(pasted / bulk edit)', 'Sheet edit');
      }
      sh.getRange(r, COL.updated).setValue(stamp_());
      sh.getRange(r, COL.updatedBy).setValue('Sheet edit');
    }
  } catch (err) { /* never block the editor */ }
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
function sheet_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Missing tab: ' + name);
  return sh;
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function stamp_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function normRef_(v) {
  var s = String(v == null ? '' : v).trim().replace(/^#/, '').replace(/^Ref\s*/i, '');
  if (/^\d$/.test(s)) s = '0' + s;          // 9 → 09
  return s;
}
function normStatus_(v) {
  var s = String(v || '').trim().toLowerCase();
  if (s === 'sold') return 'Sold';
  if (s === 'booked' || s === 'reserved' || s === 'on hold') return 'Booked';
  return 'Available';
}
function findRow_(sh, ref) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var refs = sh.getRange(2, COL.ref, last - 1, 1).getDisplayValues();
  for (var i = 0; i < refs.length; i++) if (normRef_(refs[i][0]) === ref) return i + 2;
  return 0;
}
function headerFor_(field) { return sheet_(TAB_LISTINGS).getRange(1, COL[field]).getDisplayValue(); }

function readSettings_() {
  var out = {};
  var sh = SpreadsheetApp.getActive().getSheetByName(TAB_SETTINGS);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(function (r) {
    if (r[0]) out[String(r[0]).trim()] = String(r[1]).trim();
  });
  return out;
}
function checkPass_(p) {
  var real = readSettings_()['Admin Passcode'];
  return !!real && String(p || '').trim() === real;
}
function logChange_(ref, item, field, oldV, newV, source) {
  sheet_(TAB_CHANGES).appendRow([stamp_(), ref ? '#' + ref : '', item, field,
    String(oldV).slice(0, 1000), String(newV).slice(0, 1000), source]);
}

// Photos cell format, one photo per line:
//   DriveFileID | Label | rot:90 | exif:6 | crop:css
// rot = extra clockwise turn (0/90/180/270). exif/crop are set automatically — leave as is.
function parsePhotos_(cell) {
  return String(cell || '').split(/\r?\n/).map(function (line) {
    var parts = line.split('|').map(function (p) { return p.trim(); });
    if (!parts[0]) return null;
    var photo = { id: parts[0], label: parts[1] || 'Photo' };
    parts.slice(2).forEach(function (p) {
      var i = p.indexOf(':');
      if (i < 0) return;
      var k = p.slice(0, i).trim().toLowerCase(), v = p.slice(i + 1).trim();
      if (k === 'rot') photo.rot = ((parseInt(v, 10) || 0) % 360 + 360) % 360;
      if (k === 'exif') photo.exif = parseInt(v, 10) || 0;
      if (k === 'crop') photo.cropStyle = v;
    });
    return photo;
  }).filter(Boolean);
}
function serializePhotos_(list) {
  return (list || []).map(function (p) {
    var s = p.id + ' | ' + (p.label || 'Photo');
    if (p.rot) s += ' | rot:' + p.rot;
    if (p.exif) s += ' | exif:' + p.exif;
    if (p.cropStyle) s += ' | crop:' + p.cropStyle;
    return s;
  }).join('\n');
}

// Run once from the editor (select testSetup → Run) to check everything is wired up.
function testSetup() {
  var p = buildPublicPayload_();
  Logger.log('Items on site: ' + p.items.length);
  Logger.log('Settings: ' + JSON.stringify(p.settings));
  Logger.log('First item: ' + JSON.stringify(p.items[0]));
}
