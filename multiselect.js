/*
 * Google-Sheets-style multi-select for Excel (web + desktop).
 * Watches chosen columns (found by header text) and, when a user picks one value from the
 * cell's dropdown, ADDS it to what was already in the cell; picking a value already present REMOVES it.
 * Keeps its own copy of the watched columns, so it works even when Excel does not report the old value.
 * No data leaves the workbook. Runs in a shared runtime so it keeps listening with the pane closed.
 */
const VERSION = '2.0';
const CONFIG = [
  { sheet: 'Client Master', headerRow: 3, firstRow: 4, lastRow: 5003, headers: ['States Operating In', 'List of Services', 'Vertical'] },
  { sheet: 'Leads Tracker', headerRow: 3, firstRow: 4, lastRow: 5003, headers: ['State'] },
  { sheet: 'Proposal Tracker', headerRow: 3, firstRow: 4, lastRow: 5003, headers: ['List of Services'] },
  { sheet: 'Project Codes Master', headerRow: 4, firstRow: 20, lastRow: 3003, headers: ['List of Services'] },
  { sheet: 'Audit Project Tracker', headerRow: 3, firstRow: 4, lastRow: 5003, headers: ['Team Lead(s)', 'Team Member Allocated'] },
  { sheet: 'Tax Project Tracker', headerRow: 3, firstRow: 4, lastRow: 5003, headers: ['Team Member Allocated'] },
  { sheet: 'Accounting Payroll Project Trac', headerRow: 3, firstRow: 4, lastRow: 5003, headers: ['Team Member Allocated'] },
];
// Columns that must wrap so every picked value stays visible (multi-select columns + these).
const WRAP_ALSO = ['States Operating In', 'List of Services'];
const SEP = ', ';
const pending = new Map();   // key -> value we wrote ourselves (skip that echo event)
const watched = {};          // worksheetId -> { name, firstRow, lastRow, cols: Set, cache: {col: [values]} }

function setStatus(text, ok) {
  const el = document.getElementById('status');
  if (el) { el.textContent = text; el.className = ok ? 'ok' : 'warn'; }
}
function log(text) {
  const el = document.getElementById('log');
  if (!el) return;
  const li = document.createElement('li');
  li.textContent = new Date().toLocaleTimeString() + '  ' + text;
  el.prepend(li);
  while (el.children.length > 8) el.removeChild(el.lastChild);
}

function colToIndex(letters) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}
function indexToCol(i) {
  let s = ''; i += 1;
  while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
  return s;
}
function parseAddress(address) {           // "K238", "'Client Master'!K238", or a range "K238:K240"
  const a = address.includes('!') ? address.split('!').pop() : address;
  const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(a);
  return m ? { col: colToIndex(m[1]), row: parseInt(m[2], 10), cell: a.replace(/\$/g, '') } : null;
}
function splitItems(text) {
  return String(text || '').split(/[,/]/).map(s => s.trim()).filter(Boolean);
}

/* pure merge rule, exported for tests */
function merge(before, picked) {
  picked = String(picked ?? '').trim();
  before = String(before ?? '').trim();
  if (!picked || picked.includes(',') || picked.includes('/')) return null;   // cleared, or list typed by hand
  if (!before || before.toLowerCase() === picked.toLowerCase()) return null;  // first value, or same value again
  const items = splitItems(before);
  const i = items.findIndex(x => x.toLowerCase() === picked.toLowerCase());
  if (i >= 0) items.splice(i, 1); else items.push(picked);
  return items.join(SEP);
}

async function refreshCache(ctx, ws, w) {
  for (const col of w.cols) {
    const L = indexToCol(col);
    const rng = ws.getRange(`${L}${w.firstRow}:${L}${w.lastRow}`);
    rng.load('values');
    await ctx.sync();
    w.cache[col] = rng.values.map(r => r[0]);
  }
}

async function onChanged(event) {
  try {
    const w = watched[event.worksheetId];
    if (!w) return;
    const pos = parseAddress(event.address);
    if (!pos) {                                   // multi-cell change (paste, fill): just resync our copy
      await Excel.run(async (ctx) => refreshCache(ctx, ctx.workbook.worksheets.getItem(event.worksheetId), w));
      return;
    }
    if (pos.row < w.firstRow || pos.row > w.lastRow || !w.cols.has(pos.col)) return;
    const idx = pos.row - w.firstRow;
    if (event.source === 'Remote') {             // someone else's edit: their add-in merges it; just keep our copy current
      const d = event.details;
      if (d && 'valueAfter' in d) w.cache[pos.col][idx] = String(d.valueAfter ?? '');
      return;
    }
    const key = event.worksheetId + '|' + pos.cell;

    let after;
    if (event.details && 'valueAfter' in event.details) after = event.details.valueAfter;
    else {
      await Excel.run(async (ctx) => {
        const r = ctx.workbook.worksheets.getItem(event.worksheetId).getRange(pos.cell);
        r.load('values'); await ctx.sync(); after = r.values[0][0];
      });
    }
    after = String(after ?? '');

    if (pending.has(key)) {                       // our own write coming back
      if (pending.get(key) === after) { pending.delete(key); w.cache[pos.col][idx] = after; return; }
      pending.delete(key);
    }

    const cached = w.cache[pos.col][idx];
    const before = (event.details && event.details.valueBefore !== undefined && event.details.valueBefore !== '')
      ? event.details.valueBefore : cached;

    const result = merge(before, after);
    if (result === null) {
      w.cache[pos.col][idx] = after;
      log(`${pos.cell}: "${after}" kept`);
      return;
    }
    pending.set(key, result);
    w.cache[pos.col][idx] = result;
    await Excel.run(async (ctx) => {
      const r = ctx.workbook.worksheets.getItem(event.worksheetId).getRange(pos.cell);
      r.values = [[result]];
      await ctx.sync();
      try { r.format.wrapText = true; r.format.autofitRows(); await ctx.sync(); } catch (e) { /* protected sheet: leave as is */ }
    });
    log(`${pos.cell}: "${before}" + "${after}" → "${result}"`);
  } catch (err) {
    setStatus('Error: ' + err.message, false);
    log('Error: ' + err.message);
  }
}

async function ensureWrap(ctx, ws, cfg, cols) {     // only touches the file when wrapping is missing
  for (const col of cols) {
    const L = indexToCol(col);
    const rng = ws.getRange(`${L}${cfg.firstRow}:${L}${cfg.lastRow}`);
    rng.format.load('wrapText');
    await ctx.sync();
    if (rng.format.wrapText === true) continue;
    try {
      rng.format.wrapText = true;
      rng.format.autofitRows();
      await ctx.sync();
      log(`${cfg.sheet} ${L}: wrapping switched on`);
    } catch (err) { log(`${cfg.sheet} ${L}: could not wrap (${err.message})`); }
  }
}

async function autoOpenWithFile() {                // tag this workbook so the add-in opens with it next time
  const st = Office.context.document.settings;
  if (st.get('Office.AutoShowTaskpaneWithDocument') === true) return;
  st.set('Office.AutoShowTaskpaneWithDocument', true);
  await new Promise(res => st.saveAsync(res));
  log('This workbook will now open the add-in automatically');
}

async function autoCloseWithFile() {               // untag a workbook that was set to open the panel
  const st = Office.context.document.settings;
  if (st.get('Office.AutoShowTaskpaneWithDocument') !== true) return;
  st.remove('Office.AutoShowTaskpaneWithDocument');
  await new Promise(res => st.saveAsync(res));
}

async function register() {
  await Excel.run(async (ctx) => {
    const found = [];
    for (const cfg of CONFIG) {
      const ws = ctx.workbook.worksheets.getItemOrNullObject(cfg.sheet);
      ws.load('id');
      await ctx.sync();
      if (ws.isNullObject) continue;
      const hdr = ws.getRange(`A${cfg.headerRow}:BZ${cfg.headerRow}`);
      hdr.load('values');
      await ctx.sync();
      const cols = new Set(); const names = []; const wrapCols = new Set();
      hdr.values[0].forEach((v, idx) => {
        const h = String(v).trim();
        if (cfg.headers.includes(h)) { cols.add(idx); wrapCols.add(idx); names.push(`${h} (${indexToCol(idx)})`); }
        else if (WRAP_ALSO.includes(h)) wrapCols.add(idx);
      });
      if (!cols.size) continue;
      await ensureWrap(ctx, ws, cfg, wrapCols);
      const w = { name: cfg.sheet, firstRow: cfg.firstRow, lastRow: cfg.lastRow, cols, cache: {} };
      await refreshCache(ctx, ws, w);
      watched[ws.id] = w;
      ws.onChanged.add(onChanged);
      found.push(`${cfg.sheet}: ${names.join(', ')}`);
    }
    await ctx.sync();
    const colsEl = document.getElementById('cols');
    if (found.length) {
      setStatus(`Multi-select is ON (v${VERSION}).`, true);
      try { await autoOpenWithFile(); } catch (e) { log('Auto-open not saved: ' + e.message); }
      if (colsEl) colsEl.textContent = 'Active on: ' + found.join(' | ');
    } else {
      // no multi-select columns here: do not show the panel, now or on the next open
      try { await autoCloseWithFile(); } catch (e) { log('Auto-open not cleared: ' + e.message); }
      if (Office.addin && Office.addin.hide) await Office.addin.hide();
    }
  });
}

if (typeof module !== 'undefined') module.exports = { merge };

if (typeof Office !== 'undefined') {
  Office.onReady(async (info) => {
    if (info.host !== Office.HostType.Excel) return;
    try {
      if (Office.addin && Office.addin.setStartupBehavior) {
        await Office.addin.setStartupBehavior(Office.StartupBehavior.load);   // auto-load on next open
      }
      await register();
    } catch (err) {
      setStatus('Could not start: ' + err.message, false);
    }
  });
}
