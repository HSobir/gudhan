/**
 * Stock Log: Google Sheet backup for the offline phone app.
 *
 * Setup:
 *  1. Create a new Google Sheet, then Extensions > Apps Script.
 *  2. Paste this file in, then Save.
 *  3. Deploy > New deployment > Web app.
 *       Execute as: Me    Who has access: Anyone
 *  4. Copy the /exec URL into the app's Settings > Apps Script web app URL.
 *  5. Change SYNC_KEY below to your own secret phrase and type the same
 *     phrase into the app's Settings > Sync key. (Re-deploy after editing:
 *     Deploy > Manage deployments > Edit > Version: New version.)
 *
 * Sheets created automatically: Items, Movements, Balances, Monthly.
 * Items and Movements are the data. Balances and Monthly are rebuilt on
 * every sync, so don't type in them.
 */

// Anyone who has the URL could otherwise read or change your stock data.
const SYNC_KEY = 'change-me-to-a-secret-phrase';

const ITEM_COLS = ['id', 'inventoryId', 'name', 'unit', 'minLevel', 'archived', 'deleted', 'createdAt', 'updatedAt'];
const MOVE_COLS = ['id', 'itemId', 'type', 'qty', 'date', 'source', 'expiry', 'note', 'deleted', 'createdAt', 'updatedAt'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ ok: false, error: 'Sheet busy, try again' });
  try {
    const p = JSON.parse(e.parameter.payload || '{}');
    if (SYNC_KEY === 'change-me-to-a-secret-phrase') return json_({ ok: false, error: 'Set SYNC_KEY in Code.gs first' });
    if (p.key !== SYNC_KEY) return json_({ ok: false, error: 'Wrong sync key' });
    if (p.action === 'push') {
      upsert_('Items', ITEM_COLS, p.items || []);
      upsert_('Movements', MOVE_COLS, p.moves || []);
      rebuildSummaries_();
      return json_({ ok: true, items: (p.items || []).length, moves: (p.moves || []).length });
    }
    if (p.action === 'pull') {
      return json_({ ok: true, items: readAll_('Items', ITEM_COLS), moves: readAll_('Movements', MOVE_COLS) });
    }
    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, app: 'Stock Log', time: new Date().toISOString() });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name, cols) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (cols && sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
    // Keep dates/ids as plain text so they round-trip exactly.
    sh.getRange('A:Z').setNumberFormat('@');
  }
  return sh;
}

/** Insert or replace rows by id. Last write (newer updatedAt) wins. */
function upsert_(name, cols, records) {
  if (!records.length) return;
  const sh = sheet_(name, cols);
  const last = sh.getLastRow();
  const data = last > 1 ? sh.getRange(2, 1, last - 1, cols.length).getValues() : [];
  const index = {};
  data.forEach((r, i) => index[r[0]] = i);
  const updAt = cols.indexOf('updatedAt');
  const toAppend = [];
  records.forEach(rec => {
    const row = cols.map(c => rec[c] === undefined || rec[c] === null ? '' : String(rec[c]));
    if (!rec.id) return;
    if (rec.id in index) {
      const i = index[rec.id];
      if (i >= 0) { if (String(data[i][updAt]) <= row[updAt]) data[i] = row; }
      else { const a = toAppend[-i - 1]; if (a[updAt] <= row[updAt]) toAppend[-i - 1] = row; }
    } else {
      toAppend.push(row);
      index[rec.id] = -toAppend.length; // negative = position in toAppend
    }
  });
  if (data.length) sh.getRange(2, 1, data.length, cols.length).setValues(data);
  if (toAppend.length) sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, cols.length).setValues(toAppend);
}

function readAll_(name, cols) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, cols.length).getValues().map(r => {
    const o = {};
    cols.forEach((c, i) => o[c] = r[i] instanceof Date ? Utilities.formatDate(r[i], 'UTC', 'yyyy-MM-dd') : String(r[i]));
    return o;
  });
}

const isTrue_ = v => v === true || String(v).toUpperCase() === 'TRUE';
const delta_ = m => m.type === 'OUT' ? -Number(m.qty) : Number(m.qty); // ADJUST is stored signed

/** Rebuild the read-only Balances and Monthly sheets from the data. */
function rebuildSummaries_() {
  const items = readAll_('Items', ITEM_COLS).filter(i => !isTrue_(i.deleted));
  const moves = readAll_('Movements', MOVE_COLS).filter(m => !isTrue_(m.deleted));
  items.sort((a, b) => a.name.localeCompare(b.name));

  // Balances
  const bal = {};
  moves.forEach(m => bal[m.itemId] = (bal[m.itemId] || 0) + delta_(m));
  const b = sheet_('Balances');
  b.clear();
  const bRows = [['Item', 'Unit', 'Balance', 'Minimum', 'Status']].concat(items.filter(i => !isTrue_(i.archived)).map(i => {
    const v = bal[i.id] || 0, min = Number(i.minLevel) || 0;
    return [i.name, i.unit, v, min, min > 0 && v < min ? 'LOW' : 'OK'];
  }));
  b.getRange(1, 1, bRows.length, 5).setValues(bRows);
  b.getRange(1, 1, 1, 5).setFontWeight('bold');
  b.getRange(1, 7).setValue('Updated ' + new Date().toLocaleString());

  // Monthly: one block per month, newest first
  const months = [...new Set(moves.map(m => String(m.date).slice(0, 7)))].sort().reverse();
  const out = [['Month', 'Item', 'Unit', 'Opening', 'In', 'Out', 'Adjust', 'Closing']];
  months.forEach(ym => {
    items.forEach(i => {
      let open = 0, inn = 0, o = 0, adj = 0;
      moves.forEach(m => {
        if (m.itemId !== i.id) return;
        const mm = String(m.date).slice(0, 7);
        if (mm > ym) return;
        if (mm < ym) { open += delta_(m); return; }
        if (m.type === 'IN') inn += Number(m.qty); else if (m.type === 'OUT') o += Number(m.qty); else adj += Number(m.qty);
      });
      if (open || inn || o || adj) out.push([ym, i.name, i.unit, open, inn, o, adj, open + inn - o + adj]);
    });
  });
  const mo = sheet_('Monthly');
  mo.clear();
  mo.getRange('A:A').setNumberFormat('@'); // stop "2026-12" turning into a date
  mo.getRange(1, 1, out.length, 8).setValues(out);
  mo.getRange(1, 1, 1, 8).setFontWeight('bold');
}
