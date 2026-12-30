/**
 * Tack Sales: storage for the app.
 *
 * Runs inside the Google account that owns the photos and the data.
 * On first use it creates two things in that account's Google Drive:
 *   - "Tack Sales Data"   a private spreadsheet (Inventory + Sold Items tabs)
 *   - "Tack Sales Photos" a folder holding one photo folder per item
 *
 * Setup: script.google.com → New project → paste this → Save →
 * Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
 *
 * Only requests that include the secret key are answered.
 */
const SECRET = 'PASTE-YOUR-KEY-FROM-THE-APP-HERE';

const VERSION = 3; // the app compares this to know when the script needs updating
const INVENTORY = ['id', 'added', 'client', 'brand', 'type', 'listPrice', 'agreedPrice', 'shippingQuote', 'folderId', 'folderUrl'];
const SOLD = ['id', 'soldDate', 'client', 'brand', 'type', 'listPrice', 'salePrice', 'shipping', 'paidDate', 'added'];
const NUMERIC = ['listPrice', 'agreedPrice', 'shippingQuote', 'salePrice', 'shipping'];

function doGet() {
  return json_({ ok: true, app: 'tack-sales' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    if (!SECRET || SECRET.indexOf('PASTE-') === 0 || req.key !== SECRET) return json_({ error: 'unauthorized' });
    // Photos don't touch the spreadsheet, so they don't need to wait their turn.
    if (req.action === 'photo') return json_(addPhoto_(req));
    const actions = { list: list_, create: create_, edit: edit_, quote: quote_, sold: sold_, editSold: editSold_, returned: returned_, paid: paid_, settings: settings_ };
    if (!Object.prototype.hasOwnProperty.call(actions, req.action)) return json_({ error: 'Unknown action' });
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const warning = actions[req.action](req) || '';
      SpreadsheetApp.flush();
      const out = list_data_();
      if (warning) out.warning = warning;
      return json_(out);
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ error: String((err && err.message) || err) });
  }
}

/* ---------- actions ---------- */
function list_() {}

function list_data_() {
  const p = props_();
  return {
    inventory: rows_('Inventory', INVENTORY),
    sold: rows_('Sold Items', SOLD),
    settings: {
      feePct: p.getProperty('feePct') === null ? 2.99 : Number(p.getProperty('feePct')),
      feeFixed: p.getProperty('feeFixed') === null ? 0 : Number(p.getProperty('feeFixed'))
    },
    sheetUrl: book_().getUrl(),
    version: VERSION
  };
}

function create_(req) {
  const id = text_(req.id, 'ID');
  if (find_('Inventory', INVENTORY, id) || find_('Sold Items', SOLD, id)) return; // a retry of something already saved
  const item = {
    id: id, added: date_(req.added), client: text_(req.client, 'Client'), brand: text_(req.brand, 'Brand name'),
    type: text_(req.type, 'Type of tack'), listPrice: money_(req.listPrice, 'List price'), agreedPrice: '', shippingQuote: ''
  };
  const folder = root_().createFolder(folderName_(item.brand, item.type, ''));
  let warning = '';
  try {
    folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    warning = "The photo folder couldn't be shared automatically. Open it in Google Drive and set it to \"Anyone with the link\" before sending it to a buyer.";
  }
  item.folderId = folder.getId();
  item.folderUrl = folder.getUrl();
  append_('Inventory', INVENTORY, item);
  return warning;
}

function edit_(req) {
  const row = need_('Inventory', INVENTORY, req.id);
  const item = row.item;
  const brand = text_(req.brand, 'Brand name'), type = text_(req.type, 'Type of tack');
  const renamed = brand !== item.brand || type !== item.type;
  item.client = text_(req.client, 'Client');
  item.brand = brand;
  item.type = type;
  item.listPrice = money_(req.listPrice, 'List price');
  if (req.added) item.added = date_(req.added);
  write_('Inventory', INVENTORY, row.row, item);
  if (renamed) {
    try { DriveApp.getFolderById(item.folderId).setName(folderName_(brand, type, item.folderId)); }
    catch (err) { return "Saved, but the photo folder couldn't be renamed."; }
  }
}

function quote_(req) {
  const row = need_('Inventory', INVENTORY, req.id);
  row.item.agreedPrice = money_(req.agreedPrice, 'Agreed price');
  row.item.shippingQuote = money_(req.shippingQuote, 'Shipping quote');
  write_('Inventory', INVENTORY, row.row, row.item);
}

function sold_(req) {
  const already = find_('Sold Items', SOLD, req.id);
  const row = find_('Inventory', INVENTORY, req.id);
  if (!row) {
    if (already) return; // a retry of something already saved
    throw new Error('That item is no longer in the inventory. Refresh the page.');
  }
  // Record the sale first, so a problem later can never lose it.
  if (!already) {
    append_('Sold Items', SOLD, {
      id: row.item.id, soldDate: date_(req.soldDate), client: row.item.client, brand: row.item.brand, type: row.item.type,
      listPrice: row.item.listPrice, salePrice: money_(req.salePrice, 'Item price'), shipping: money_(req.shipping, 'Shipping'), paidDate: '', added: row.item.added
    });
  }
  return remove_(row);
}

function returned_(req) {
  const row = find_('Inventory', INVENTORY, req.id);
  if (!row) return;
  return remove_(row);
}

function editSold_(req) {
  const row = need_('Sold Items', SOLD, req.id);
  row.item.client = text_(req.client, 'Client');
  row.item.brand = text_(req.brand, 'Brand name');
  row.item.type = text_(req.type, 'Type of tack');
  row.item.salePrice = money_(req.salePrice, 'Item price');
  row.item.shipping = money_(req.shipping, 'Shipping');
  row.item.soldDate = date_(req.soldDate);
  if (req.added !== undefined) row.item.added = req.added ? date_(req.added) : '';
  write_('Sold Items', SOLD, row.row, row.item);
}

function paid_(req) {
  const row = need_('Sold Items', SOLD, req.id);
  row.item.paidDate = req.paidDate ? date_(req.paidDate) : '';
  write_('Sold Items', SOLD, row.row, row.item);
}

function settings_(req) {
  const pct = Number(req.feePct), fixed = Number(req.feeFixed);
  if (!(pct >= 0 && pct < 50) || !(fixed >= 0 && fixed < 100)) throw new Error('Check the PayPal fee numbers.');
  props_().setProperties({ feePct: String(pct), feeFixed: String(fixed) });
}

function addPhoto_(req) {
  const row = need_('Inventory', INVENTORY, req.id);
  const folder = DriveApp.getFolderById(row.item.folderId);
  const name = text_(req.name, 'Photo name');
  if (folder.getFilesByName(name).hasNext()) return { ok: true }; // a retry of something already saved
  if (!/^image\//.test(String(req.mime))) throw new Error('Only photos can be uploaded.');
  folder.createFile(Utilities.newBlob(Utilities.base64Decode(req.data), req.mime, name));
  return { ok: true };
}

/* Takes an item off the inventory list and moves its photo folder to the Drive trash. */
function remove_(row) {
  let warning = '';
  try {
    DriveApp.getFolderById(row.item.folderId).setTrashed(true);
  } catch (err) {
    warning = "The photo folder couldn't be deleted. You can delete it in Google Drive: " + row.item.brand + '_' + row.item.type;
  }
  sheet_('Inventory', INVENTORY).deleteRow(row.row);
  return warning;
}

/* ---------- Drive ---------- */
function root_() {
  const id = props_().getProperty('folderId');
  if (id) {
    try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) { /* deleted: make a new one */ }
  }
  const folder = DriveApp.createFolder('Tack Sales Photos');
  props_().setProperty('folderId', folder.getId());
  return folder;
}

/* (Brand Name)_(Type of Tack), then _2, _3… if that folder name is already in use. */
function folderName_(brand, type, ownId) {
  const base = brand + '_' + type, root = root_();
  for (let n = 1; ; n++) {
    const name = n === 1 ? base : base + '_' + n;
    const found = root.getFoldersByName(name);
    let taken = false;
    while (found.hasNext()) { const f = found.next(); if (!f.isTrashed() && f.getId() !== ownId) taken = true; }
    if (!taken) return name;
  }
}

/* ---------- spreadsheet ---------- */
let bookCache_ = null;
function book_() {
  if (bookCache_) return bookCache_;
  const id = props_().getProperty('sheetId');
  // If this fails, stop: quietly starting an empty spreadsheet would look like lost data.
  if (id) return (bookCache_ = SpreadsheetApp.openById(id));
  bookCache_ = SpreadsheetApp.create('Tack Sales Data');
  props_().setProperty('sheetId', bookCache_.getId());
  return bookCache_;
}

function sheet_(name, cols) {
  const b = book_();
  let s = b.getSheetByName(name);
  if (!s) {
    s = b.insertSheet(name);
    s.getRange(1, 1, 1, cols.length).setValues([cols]);
    s.setFrozenRows(1);
  } else if (s.getLastColumn() < cols.length) {
    s.getRange(1, 1, 1, cols.length).setValues([cols]); // a newer script added a column
  }
  return s;
}

function rows_(name, cols) {
  const s = sheet_(name, cols), last = s.getLastRow();
  if (last < 2) return [];
  const tz = book_().getSpreadsheetTimeZone();
  return s.getRange(2, 1, last - 1, cols.length).getValues().map(function (r) {
    const o = {};
    cols.forEach(function (c, i) {
      let v = r[i];
      if (Object.prototype.toString.call(v) === '[object Date]') v = Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      if (NUMERIC.indexOf(c) >= 0) o[c] = v === '' ? '' : Number(v) || 0;
      else o[c] = String(v);
    });
    return o;
  });
}

function find_(name, cols, id) {
  const all = rows_(name, cols);
  for (let i = 0; i < all.length; i++) if (all[i].id && all[i].id === String(id)) return { row: i + 2, item: all[i] };
  return null;
}

function need_(name, cols, id) {
  const r = find_(name, cols, id);
  if (!r) throw new Error('That item is no longer on the list. Refresh the page.');
  return r;
}

/* The leading ' makes Sheets keep text as text, never as a formula or a date. */
function cells_(cols, o) {
  return cols.map(function (c) {
    const v = o[c];
    if (v === '' || v === undefined || v === null) return '';
    return NUMERIC.indexOf(c) >= 0 ? v : "'" + v;
  });
}
function append_(name, cols, o) { const s = sheet_(name, cols); write_(name, cols, s.getLastRow() + 1, o); }
function write_(name, cols, row, o) {
  const s = sheet_(name, cols);
  if (row > s.getMaxRows()) s.insertRowAfter(s.getMaxRows());
  s.getRange(row, 1, 1, cols.length).setValues([cells_(cols, o)]);
}

/* ---------- helpers ---------- */
function props_() { return PropertiesService.getScriptProperties(); }
function text_(v, label) {
  const s = String(v === undefined || v === null ? '' : v).trim().slice(0, 200);
  if (!s) throw new Error(label + ' is missing.');
  return s;
}
function money_(v, label) {
  const n = Number(v);
  if (v === '' || v === null || v === undefined || !isFinite(n) || n < 0) throw new Error(label + ' needs to be a number.');
  return Math.round(n * 100) / 100;
}
function date_(v) {
  if (!/^\d{4}-\d\d-\d\d$/.test(String(v))) throw new Error('The date is missing.');
  return String(v);
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
