/*
 * Hemsworth Submit buttons (ribbon: Home → Submit plan / Submit approvals / Submit timesheet).
 * Same rules as the cloud scripts (cloud_tracker.ts, cloud_timesheet.ts), run in the browser with the
 * user's own login: read everything once, work out the save, write once. Takes a few seconds.
 * Sheets may be protected (no password): they are opened for the write and locked again.
 * v2.8: every save is read back before "✓" is shown; hours typed as text are accepted; project numbers are
 * saved as text so the client name resolves; a click in the wrong file does nothing; row limits match the sheets.
 */
const HW_VERSION = '2.13';
const HW_GO = 'Submit now';
const HW_ROWS = 5003; // Billable and Non-Billable carry formulas down to this row
let hwBusy = false;

// a number, also when it was typed as text ("8", "7,5", " 8 "); '' stays ''; anything else is NaN
function hwNum(v) {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).trim().replace(',', '.');
  if (s === '') return '';
  return /^-?\d+(\.\d+)?$/.test(s) ? Number(s) : NaN;
}
// the project cell may hold "270001 - Client name" (dropdown) or just the number; keep the number
function hwProj(v) { return String(v == null ? '' : v).split(' - ')[0].trim(); }
// write a project number as text: the Projects list holds text, and XLOOKUP needs the same type
function hwSetText(ws, addr, value) {
  const r = ws.getRange(addr);
  r.numberFormat = [['@']];
  r.values = [[String(value)]];
}

function hwNowIST() { return (Date.now() + 330 * 60000) / 86400000 + 25569; }
function hwFmt(n) {
  const t = new Date(Math.round((n - 25569) * 86400000));
  const m = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return `${t.getUTCDate()}-${m[t.getUTCMonth()]}-${t.getUTCFullYear()}`;
}
function hwDone(v) {
  if (v === true) return true;
  const s = String(v).trim().toLowerCase();
  return s === 'true' || s === 'done' || s === 'yes' || s === '✓' || s === 'completed';
}
function hwLoad(rg) { rg.load('values'); return rg; }
// the cloud dropdown cell: if someone also picked "Submit now", put it back so the cloud does not save twice
function hwResetGate(cell, idle) {
  if (String(cell.values[0][0]).trim().indexOf(HW_GO) === 0) cell.values = [[idle]];
}

// message next to the tab title, with the time so a new click is always visible
function hwSay(ws, addr, text, good) {
  const c = ws.getRange(addr);
  c.values = [[`${text}  (${new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })})`]];
  c.format.font.color = good ? '#2E7D32' : '#C00000';
  c.format.font.bold = true;
  c.format.font.size = 13;
}

// where the message goes: just above the table the user is working in
async function hwSpot(ctx, ws, name) {
  if (name === 'Capacity Planner') return 'D8';
  if (name === 'Need Clarification') return 'C6';
  if (name === 'Timesheet') return 'P10';
  const meta = ws.getRange('A1');
  meta.load('values');
  await ctx.sync();
  return String(meta.values[0][0]).split('|')[4] ? 'G22' : 'D43';
}

/* sheets may be protected (no password): open them for the write and close them again */
async function hwOpen(ctx, sheets) {
  sheets.forEach(s => s.protection.load('protected,options'));
  await ctx.sync();
  const locked = sheets.filter(s => s.protection.protected);
  const opts = locked.map(s => s.protection.options);
  locked.forEach(s => s.protection.unprotect());
  return () => locked.forEach((s, i) => s.protection.protect(opts[i]));
}

/* ---------------- Capacity Planner → Plan Data (newest on top) ---------------- */
async function hwPlan(ctx) {
  const wb = ctx.workbook;
  const ws = wb.worksheets.getItem('Capacity Planner');
  const pd = wb.worksheets.getItem('Plan Data');
  // Accounting: B member, C date, D project, J hours, K activity, M remarks, O check
  // Tax / Audit (C9 = "From"): B member, C from, D to, E project, J total hours, K activity, M remarks, O check
  const form = hwLoad(ws.getRange('B10:Q22'));
  const hdr = hwLoad(ws.getRange('C9'));
  const close = await hwOpen(ctx, [ws, pd]);
  const span = String(hdr.values[0][0]).trim() === 'From';
  const say = (t, good) => {
    hwSay(ws, 'D8', t, good);
    ws.getRange('F1').values = [['']];
    ws.getRange('B23').values = [['']];
    close();
  };

  const data = []; const rem = []; let bad = 0; let over = 0;
  form.values.forEach(r => {
    if (String(r[0]) === '' && String(r[1]) === '' && String(r[2]) === '' && String(r[8]) === '' && (!span || String(r[3]) === '')) return;
    const c = String(r[13]);
    if (c.indexOf('✓') !== 0 && c.indexOf('ℹ') !== 0) { bad++; return; }
    if (c.indexOf('ℹ') === 0) over++;
    if (span) data.push([Number(hwProj(r[3])), String(r[0]), String(r[9]), Number(r[1]), Number(r[2]), Number(r[8])]);
    else data.push([Number(hwProj(r[2])), String(r[0]), String(r[9]), Number(r[1]), Number(r[1]), Number(r[8])]);
    rem.push([String(r[11])]);
  });
  if (bad > 0) { say(`⚠ ${bad} row(s) have a ⚠ in Check. Fix them, then submit again. Nothing was saved.`, false); return; }
  if (data.length === 0) { say(span ? '⚠ Nothing to save. Fill Team member, From, To, Project Number and Total hours.' : '⚠ Nothing to save. Fill Team member, Date, Project Number and Hours.', false); return; }

  // add under the last saved row: nothing is moved, and only the new rows get formulas
  const used = pd.getRange('C4:C200003').getUsedRangeOrNullObject(true);
  used.load('rowIndex,rowCount');
  await ctx.sync();
  const start = used.isNullObject ? 4 : used.rowIndex + used.rowCount + 1;
  const end = start + data.length - 1;
  const stamp = hwNowIST();
  // formulas come from the lowest row that has them; any saved row without them gets them too
  const marks = pd.getRange(`B4:B${Math.max(4, start - 1)}`);
  marks.load('formulas');
  const inputs = pd.getRange(`C4:C${Math.max(4, start - 1)}`);
  inputs.load('values');
  await ctx.sync();
  let from = 0; const bare = [];
  marks.formulas.forEach((f, i) => {
    if (String(f[0]).charAt(0) === '=') from = i + 4;
    else if (String(inputs.values[i][0]) !== '') bare.push(i + 4);
  });
  if (!from) { say('⚠ Plan Data has no formula row. Nothing was saved.', false); return; }
  const head = pd.getRange(`B${from}:T${from}`);
  head.load('formulas');
  await ctx.sync();
  const fill = (first, last) => head.formulas[0].forEach((f, i) => {
    if (String(f).charAt(0) !== '=') return;
    const L = String.fromCharCode(66 + i);
    pd.getRange(`${L}${first}:${L}${last}`).copyFrom(pd.getRange(`${L}${from}`), 'Formulas');
  });
  pd.getRange(`B${start}:T${end}`).copyFrom(pd.getRange(`B${from}:T${from}`), 'Formats');
  fill(start, end);
  bare.forEach(r => fill(r, r));
  pd.getRange(`C${start}:H${end}`).values = data;
  pd.getRange(`O${start}:O${end}`).values = rem;
  pd.getRange(`Q${start}:Q${end}`).values = data.map(() => [stamp]);
  await ctx.sync();
  const backP = hwLoad(pd.getRange(`C${start}:H${end}`));
  await ctx.sync();
  const same = backP.values.every((r, i) => r.every((x, j) => String(x) === String(data[i][j])));
  if (!same) { say('⚠ The save could not be confirmed. Your rows are still on this page. Check Plan Data, then ask the admin.', false); return; }
  [span ? 'B10:E22' : 'B10:D22', 'J10:N22', 'H25:I25'].forEach(a => ws.getRange(a).clear('Contents'));
  say(`✓ Submitted ${data.length} row(s)${over > 0 ? `, ${over} over 8 h` : ''}`, true);
}

/* ---------------- Approvals + Need Clarification → Approval Data (newest on top) ---------------- */
async function hwApprovals(ctx) {
  const wb = ctx.workbook;
  const ap = wb.worksheets.getItem('Approvals');
  const nc = wb.worksheets.getItem('Need Clarification');
  const ad = wb.worksheets.getItem('Approval Data');
  // marker in A1: kind|first row|decision column|remark column|set-every-line cell|submit cell|message cell
  const g1 = hwLoad(ap.getRange('A1'));
  const g2 = hwLoad(nc.getRange('A1'));
  const active = wb.worksheets.getActiveWorksheet();
  active.load('name');
  const sheets = wb.worksheets;
  sheets.load('items/name');
  await ctx.sync();
  const useAp = active.name !== 'Need Clarification';
  const useNc = active.name !== 'Approvals';
  const trackerName = sheets.items.map(x => x.name).filter(n => /Project Trac/.test(n))[0];
  const tracker = trackerName ? hwLoad(sheets.getItem(trackerName).getRange('A3:H5003')) : null;
  const ma = String(g1.values[0][0]).split('|');
  const mn = String(g2.values[0][0]).split('|');
  const isTax = ma[4] !== '';
  const a0 = Number(ma[1]);
  const n0 = Number(mn[1]);
  const lastCol = isTax ? 'M' : ma[3];

  // AA..AJ: member, hours, key, type, service, project, client, date, activity, note; AQ: key noted with the decision
  const block = (ws, first, decCol, remCol) => ({
    ws, first, decCol, remCol,
    raw: hwLoad(ws.getRange(`AA${first}:AJ${first + 499}`)),
    dec: hwLoad(ws.getRange(`${decCol}${first}:${decCol}${first + 499}`)),
    rem: hwLoad(ws.getRange(`${remCol}${first}:${remCol}${first + 499}`)),
    noted: hwLoad(ws.getRange(`AQ${first}:AQ${first + 499}`)),
  });
  const A = block(ap, a0, ma[2], ma[3]);
  const N = block(nc, n0, mn[2], mn[3]);
  const bulkR = isTax ? hwLoad(ap.getRange(ma[4].split(':')[0])) : null;
  const close = await hwOpen(ctx, [ap, nc, ad]);
  const say = async (t, good) => {
    try {
      [[ap, useAp], [nc, useNc]].forEach(([sh, used]) => {
        if (!used) return;
        hwSay(sh, sh === nc ? 'C6' : (isTax ? 'G22' : 'D43'), t, good);
        try { sh.getRange('B3').values = [['']]; } catch (e) { /* optional */ }
      });
      await ctx.sync();
    } catch (e) { /* the message is a courtesy: the save itself is already verified */ }
    try { close(); await ctx.sync(); } catch (e) { /* sheets stay open rather than fail the save */ }
  };
  // client and service by project number; old numbers like 270001-3000 are read as 270001
  const byProject = {};
  if (tracker) {
    const head = tracker.values[0].map(x => String(x).trim());
    const p = head.indexOf('Project Number'); const c = head.indexOf('Client Name'); const sv = head.indexOf('Service Name');
    tracker.values.slice(1).forEach(r => { if (String(r[p]) !== '') byProject[String(r[p])] = [String(r[c]), String(r[sv])]; });
  }
  const names = (project, client, service) => {
    const hit = byProject[String(project).split('-')[0]];
    const clean = v => (String(v) === '0' ? '' : String(v));
    if (hit) return [hit[0], hit[1]];
    return [clean(client) || (/^HWI/.test(String(project)) ? 'Internal' : ''), clean(service) || (/^HWI/.test(String(project)) ? 'Internal' : '')];
  };

  // AQ holds the entry each decision was typed for (a formula fills it). If the list moved since, that decision now sits
  // beside a different line: save nothing, clear those decisions, and ask for them again.
  const moved = b => {
    const out = [];
    for (let i = 0; i < 500; i++) {
      const nk = String(b.noted.values[i][0]);
      if (nk !== '' && nk !== String(b.raw.values[i][2])) out.push(i);
    }
    return out;
  };
  const mA = useAp ? moved(A) : []; const mN = useNc ? moved(N) : [];
  if (mA.length + mN.length > 0) {
    const wipe = (b, rows) => rows.forEach(i => {
      b.ws.getRange(`${b.decCol}${b.first + i}`).values = [['']];
      b.ws.getRange(`${b.remCol}${b.first + i}`).values = [['']];
    });
    try { wipe(A, mA); wipe(N, mN); await ctx.sync(); } catch (e) { /* the message below still stops the save */ }
    await say(`⚠ NOT SAVED: the list changed after ${mA.length + mN.length} decision(s) were picked, so they were cleared. Check those lines and pick again`, false);
    return;
  }

  // Approval Data row: date, member, type, project, client, service, activity, hours, decision, remarks, stamp, key, history
  const data = []; let noRemark = 0; let stray = 0;
  const read = (b, bulk, history) => {
    const at = {};
    b.raw.values.forEach((r, i) => { if (String(r[2]) !== '') at[String(r[2])] = i; });
    for (let i = 0; i < 500; i++) {
      let d = String(b.dec.values[i][0]).trim();
      const m = String(b.rem.values[i][0]).trim();
      const nk = String(b.noted.values[i][0]);
      const j = nk !== '' && at[nk] !== undefined ? at[nk] : i;
      const r = b.raw.values[j];
      const has = String(r[2]) !== '' && (nk === '' || at[nk] !== undefined);
      if (d === '' && m === '') {
        if (bulk !== '' && has) d = bulk; else continue;
      }
      if (d === '' && bulk !== '') d = bulk;
      if (!has || d === '') { stray++; continue; }
      if (d !== 'Approved' && m === '') { noRemark++; continue; }
      const [client, service] = names(r[5], r[6], r[4]);
      data.push([Number(r[7]), String(r[0]), String(r[3]), String(r[5]), client, service, String(r[8]) === '0' ? '' : String(r[8]), Number(r[1]), d, m, 0, String(r[2]), history]);
    }
  };
  if (useAp) read(A, bulkR ? String(bulkR.values[0][0]).trim() : '', 'First');
  if (useNc) read(N, '', 'After clarification');
  if (noRemark > 0) { await say(`⚠ NOT SAVED: type a remark on the ${noRemark} red row(s)`, false); return; }
  if (stray > 0) { await say(`⚠ NOT SAVED: ${stray} remark(s) have no Decision`, false); return; }
  if (data.length === 0) { await say('⚠ NOT SAVED: pick a Decision first', false); return; }

  const stamp = hwNowIST();
  data.forEach(r => { r[10] = stamp; });
  const end = 3 + data.length;
  ad.getRange(`4:${end}`).insert('Down');
  ad.getRange(`B4:N${end}`).copyFrom(ad.getRange(`B${end + 1}:N${end + 1}`), 'Formats');
  ad.getRange(`B4:N${end}`).values = data;
  ad.getRange(`B4:B${end}`).numberFormat = data.map(() => ['dd-mmm-yyyy']);
  ad.getRange(`L4:L${end}`).numberFormat = data.map(() => ['dd-mmm-yyyy hh:mm']);
  await ctx.sync();
  const backA = hwLoad(ad.getRange(`B4:N${end}`));
  await ctx.sync();
  const sameA = backA.values.every((r, i) => String(r[0]) === String(data[i][0]) && String(r[1]) === String(data[i][1]) && String(r[8]) === String(data[i][8]) && String(r[11]) === String(data[i][11]));
  if (!sameA) { await say('⚠ NOT CONFIRMED: the decisions are still on this page. Check Approval Data, then ask the admin', false); return; }
  // the decisions are saved and read back: now clear the page, step by step, so one failure cannot hide the others
  const left = [];
  const step = async (label, fn) => { try { fn(); await ctx.sync(); } catch (e) { left.push(`${label} (${e.message})`); } };
  if (useAp) {
    await step('clear decisions', () => ap.getRange(`${ma[2]}${a0}:${lastCol}${a0 + 499}`).clear('Contents'));
    // the date box and "set every line" cell: nice to reset, never worth failing for (Excel refuses to clear the merged date box)
    for (const x of (isTax ? ['L22:M22', 'H1', 'J1'] : ['H1'])) {
      try { ap.getRange(x.split(':')[0]).values = [['']]; await ctx.sync(); } catch (e) {
        try { ap.getRange(x).clear('Contents'); await ctx.sync(); } catch (e2) { /* leave it */ }
      }
    }
  }
  if (useNc) {
    await step('clear clarification decisions', () => nc.getRange(`${mn[2]}${n0}:${mn[3]}${n0 + 499}`).clear('Contents'));
  }
  const okN = data.filter(r => r[8] === 'Approved').length;
  if (left.length > 0) { await say(`✓ Saved ${okN} approved, ${data.length - okN} need clarification. Clear the Decision cells yourself (${left.join('; ')}).`, false); return; }
  await say(`✓ Submitted: ${okN} approved, ${data.length - okN} need clarification`, true);
}

/* ---------------- member Timesheet → Billable / Non-Billable / Submit log ---------------- */
function hwLayout(bcol) { // bcol = values of B10:B200
  for (let i = 0; i < bcol.length; i++) {
    if (String(bcol[i][0]).indexOf('Other work') === 0) { const t = 10 + i; return { last: t - 2, o1: t + 2, o2: t + 9 }; }
  }
  return { last: 19, o1: 0, o2: 0 }; // simple screen: rows 10-19 only, no "Other work" block
}
function hwClearEntry(ts, L) {
  (L.o1 ? [`G10:G${L.last}`, `I10:I${L.last}`, `B${L.o1}:B${L.o2}`, `D${L.o1}:D${L.o2}`, `G${L.o1}:G${L.o2}`, `I${L.o1}:I${L.o2}`, `K10:M${L.last}`] : ['G10:G19', 'I10:I19', 'K10:M19'])
    .forEach(a => ts.getRange(a).clear(Excel.ClearApplyTo.contents));
  if (!L.o1) { ts.getRange('B10:B19').clear(Excel.ClearApplyTo.contents); ts.getRange('D10:D19').clear(Excel.ClearApplyTo.contents); return; }
  // untick Done (FALSE keeps the checkboxes)
  ts.getRange(`H10:H${L.last}`).values = Array.from({ length: L.last - 9 }, () => [false]);
  ts.getRange(`H${L.o1}:H${L.o2}`).values = Array.from({ length: L.o2 - L.o1 + 1 }, () => [false]);
}
async function hwTimesheet(ctx) {
  // the timesheet tabs are protected (no password): open them for the save, then lock them again
  const names = ['Timesheet', 'Submit', 'Billable', 'Non-Billable'];
  const tabs = names.map(n => ctx.workbook.worksheets.getItemOrNullObject(n));
  await ctx.sync();
  const missing = names.filter((n, i) => tabs[i].isNullObject);
  if (missing.length > 0) { // a tab was renamed or deleted: say so on the Timesheet instead of failing silently
    const ts = tabs[0];
    if (!ts.isNullObject) {
      const c4 = hwLoad(ts.getRange('C4'));
      const lock = await hwOpen(ctx, [ts]);
      await ctx.sync();
      ts.getRange('P9:P10').values = [[c4.values[0][0]], [`The ${missing.join(', ')} tab is missing. Ask the admin. Nothing was saved.`]];
      lock();
    }
    return;
  }
  const close = await hwOpen(ctx, tabs);
  try { await hwTimesheetSave(ctx); } finally { close(); await ctx.sync(); }
}
async function hwTimesheetSave(ctx) {
  const wb = ctx.workbook;
  const ts = wb.worksheets.getItem('Timesheet');
  const sub = wb.worksheets.getItem('Submit');
  const bws = wb.worksheets.getItem('Billable');
  const nws = wb.worksheets.getItem('Non-Billable');
  const gate = hwLoad(ts.getRange('M4'));
  const c4 = hwLoad(ts.getRange('C4'));
  const bcol = hwLoad(ts.getRange('B10:B200'));
  const bvR = hwLoad(bws.getRange(`C4:N${HW_ROWS}`));
  const nvR = hwLoad(nws.getRange(`C4:I${HW_ROWS}`));
  const logR = hwLoad(sub.getRange('B15:G1014'));
  // E6 shows P10 while C4 still holds the date in P9
  const say = msg => { ts.getRange('P9:P10').values = [[c4.values[0][0]], [msg]]; };
  await ctx.sync();
  hwResetGate(gate, 'Submit timesheet ▾');
  say('Saving…');

  const dv = c4.values[0][0];
  if (typeof dv !== 'number' || dv < 46357) { say('Pick a date first.'); return; }
  const d = Math.floor(dv);
  const today = Math.floor(hwNowIST());
  if (d > today) { say('You cannot submit a future date. Nothing was saved.'); return; }
  const bv = bvR.values; const nv = nvR.values;
  // a date goes to the Team Lead once; it opens again only if a line on it is marked Need clarification
  let have = 0; let clar = 0;
  bv.forEach(r => { if (r[0] === d) { have++; if (String(r[8]) === 'Need clarification') clar++; } });
  nv.forEach(r => { if (r[0] === d) { have++; if (String(r[4]) === 'Need clarification') clar++; } });
  const L = hwLayout(bcol.values);
  if (have > 0 && clar === 0) {
    if (L.last > 0) hwClearEntry(ts, L);
    say(`✓ ${hwFmt(d).slice(0, -5).replace('-', ' ')} is already submitted to your Team Lead. Nothing was changed.`);
    return;
  }
  if (L.last === 0) { say('The Timesheet layout has changed (Other work title not found). Nothing was saved.'); return; }
  const b1 = hwLoad(ts.getRange(`B10:I${L.last}`));
  const b2 = L.o1 ? hwLoad(ts.getRange(`B${L.o1}:I${L.o2}`)) : null;
  const nr = hwLoad(ts.getRange(`K10:M${L.last}`));
  await ctx.sync();

  const blocks = [{ first: 10, rows: b1.values }].concat(b2 ? [{ first: L.o1, rows: b2.values }] : []);
  const bill = {}; const nb = {}; let problem = '';
  blocks.forEach(b => {
    b.rows.forEach((r, i) => {
      const row = b.first + i;
      const proj = hwProj(r[0]); const act = String(r[2]).trim();
      const h = hwNum(r[5]); const done = hwDone(r[6]); const rem = String(r[7]).trim();
      if (h === '') {
        if (done) problem = problem || `Row ${row}: put the hours you worked on it to mark it Done.`;
        else if (rem !== '') problem = problem || `Row ${row}: remarks but no hours.`;
        else if ((!L.o1 || b.first === L.o1) && (proj !== '' || act !== '')) problem = problem || `Row ${row}: put the hours, or clear the line.`;
        return;
      }
      if (proj === '' || act === '') { problem = problem || `Row ${row}: pick the project and the activity.`; return; }
      if (typeof h !== 'number' || isNaN(h) || h < 0 || h > 24) { problem = problem || `Row ${row}: hours must be a number from 0 to 24.`; return; }
      const k = `${proj}|${act}`; const o = bill[k];
      if (o) { o.h += h; o.done = o.done || done; o.rem = [o.rem, rem].filter(x => x !== '').join('; '); }
      else bill[k] = { proj, act, h, done, rem };
    });
  });
  nr.values.forEach((r, i) => {
    const code = String(r[0]).trim(); const h = hwNum(r[1]); const rem = String(r[2]).trim();
    if (code === '' && h === '' && rem === '') return;
    if (code === '' || typeof h !== 'number' || isNaN(h) || h < 0 || h > 24) { problem = problem || `Non-billable row ${i + 10}: pick a code and put hours (0 removes a saved line).`; return; }
    const o = nb[code];
    if (o) { o.h += h; o.rem = [o.rem, rem].filter(x => x !== '').join('; '); }
    else nb[code] = { code, h, rem };
  });
  if (problem !== '') { say(`${problem} Nothing was saved.`); return; }
  const bKeys = Object.keys(bill); const nKeys = Object.keys(nb);
  if (bKeys.length === 0 && nKeys.length === 0) { say('Put your hours against the work you did first. Nothing was saved.'); return; }

  const bOld = {}; const nOld = {}; const bFree = []; const nFree = [];
  bv.forEach((r, i) => {
    if (r[0] === d) bOld[`${r[1]}|${r[5]}`] = { row: i + 4, h: Number(r[6]) || 0, st: String(r[8]), rem: String(r[7]), done: hwDone(r[10]) };
    else if (String(r[0]) === '') bFree.push(i + 4);
  });
  nv.forEach((r, i) => {
    if (r[0] === d) nOld[String(r[1])] = { row: i + 4, h: Number(r[2]) || 0, st: String(r[4]), rem: String(r[3]) };
    else if (String(r[0]) === '') nFree.push(i + 4);
  });
  bKeys.forEach(k => { const o = bOld[k]; if (o && o.st === 'Approved' && o.h !== bill[k].h) problem = problem || `${k.replace('|', ' ')} is already approved for ${hwFmt(d)}, so its hours cannot change.`; });
  nKeys.forEach(k => { const o = nOld[k]; if (o && o.st === 'Approved' && o.h !== nb[k].h) problem = problem || `${k} is already approved for ${hwFmt(d)}, so its hours cannot change.`; });
  if (problem !== '') { say(`${problem} Nothing was saved.`); return; }
  let bs = 0; let ns = 0;
  Object.keys(bOld).forEach(k => { bs += bill[k] ? 0 : bOld[k].h; });
  bKeys.forEach(k => { bs += bill[k].h; });
  Object.keys(nOld).forEach(k => { ns += nb[k] ? 0 : nOld[k].h; });
  nKeys.forEach(k => { ns += nb[k].h; });
  const billH = Math.round(bs * 100) / 100; const nbH = Math.round(ns * 100) / 100;
  const total = Math.round((billH + nbH) * 100) / 100;
  if (total < 8) { say(`${hwFmt(d)} would have ${total} hours. A day needs at least 8. Nothing was saved.`); return; }
  if (total > 24) { say(`${hwFmt(d)} would have ${total} hours. Check your hours. Nothing was saved.`); return; }
  const bNew = bKeys.filter(k => !bOld[k] && bill[k].h > 0).length;
  const nNew = nKeys.filter(k => !nOld[k] && nb[k].h > 0).length;
  if (bFree.length < bNew || nFree.length < nNew) { say('The Billable or Non-Billable tab is full. Ask the admin. Nothing was saved.'); return; }
  let free = -1; const prev = [];
  logR.values.forEach((r, i) => {
    if (r[0] === d && r[5] === 'Submitted') prev.push(i + 15);
    if (free < 0 && String(r[0]) === '') free = i + 15;
  });
  if (free < 0) { say('The submission log is full. Ask the admin. Nothing was saved.'); return; }

  const now = hwNowIST(); let doneN = 0; const wrote = [];
  bKeys.forEach(k => {
    const t = bill[k]; const o = bOld[k];
    if (o) {
      const r = o.row;
      if (t.h === 0) {
        bws.getRange(`C${r}:D${r}`).values = [['', '']];
        bws.getRange(`H${r}:J${r}`).values = [['', '', '']];
        bws.getRange(`M${r}:N${r}`).values = [[false, '']];
        return;
      }
      bws.getRange(`I${r}:J${r}`).values = [[t.h, t.rem !== '' ? t.rem : o.rem]];
      bws.getRange(`M${r}:N${r}`).values = [[t.done || o.done, now]];
    } else if (t.h > 0) {
      const r = bFree.shift();
      bws.getRange(`C${r}`).values = [[d]];
      hwSetText(bws, `D${r}`, t.proj);
      bws.getRange(`H${r}:J${r}`).values = [[t.act, t.h, t.rem]];
      bws.getRange(`M${r}:N${r}`).values = [[t.done, now]];
      wrote.push({ ws: 'b', r, key: [d, t.proj, t.act, t.h] });
    }
    if (t.done) doneN++;
  });
  nKeys.forEach(k => {
    const t = nb[k]; const o = nOld[k];
    if (o) {
      const r = o.row;
      if (t.h === 0) {
        nws.getRange(`C${r}:F${r}`).values = [['', '', '', '']];
        nws.getRange(`I${r}`).values = [['']];
        return;
      }
      nws.getRange(`E${r}:F${r}`).values = [[t.h, t.rem !== '' ? t.rem : o.rem]];
      nws.getRange(`I${r}`).values = [[now]];
    } else if (t.h > 0) {
      const r = nFree.shift();
      nws.getRange(`C${r}:F${r}`).values = [[d, t.code, t.h, t.rem]];
      nws.getRange(`I${r}`).values = [[now]];
      wrote.push({ ws: 'n', r, key: [d, t.code, t.h] });
    }
  });
  prev.forEach(r => { sub.getRange(`G${r}`).values = [['Reopened']]; });
  sub.getRange(`B${free}:G${free}`).values = [[d, billH, nbH, total, now, 'Submitted']];
  await ctx.sync();
  // read back what was written: never show "✓" for a save that did not land
  const backLog = hwLoad(sub.getRange(`B${free}:G${free}`));
  const back = wrote.map(w => ({ w, rg: hwLoad(w.ws === 'b' ? bws.getRange(`C${w.r}:J${w.r}`) : nws.getRange(`C${w.r}:F${w.r}`)) }));
  await ctx.sync();
  const lg = backLog.values[0];
  let ok = lg[0] === d && lg[5] === 'Submitted' && Math.abs(Number(lg[3]) - total) < 0.001;
  back.forEach(({ w, rg }) => {
    const v = rg.values[0];
    const got = w.ws === 'b' ? [v[0], String(v[1]), v[5], v[6]] : [v[0], String(v[1]), v[2]];
    const want = w.key.map((x, i) => (i === 1 ? String(x) : x));
    if (got.some((x, i) => typeof want[i] === 'number' ? Math.abs(Number(x) - want[i]) > 0.001 : String(x) !== String(want[i]))) ok = false;
  });
  if (!ok) { say('⚠ The save could not be confirmed. Your entries are still on this page. Check the Billable tab, then ask the admin. '); return; }
  hwClearEntry(ts, L);
  say(`✓ ${total}h saved for ${hwFmt(d).slice(0, -5).replace('-', ' ')} and sent to your Team Lead${doneN > 0 ? ` · ${doneN} marked Done` : ''}`);
}

/* ---------------- ribbon wiring ---------------- */
function hwCommand(fn, sheetName) {
  return async (event) => {
    if (hwBusy) { event.completed(); return; }
    hwBusy = true;
    try {
      await Excel.run(async ctx => {
        const ws = ctx.workbook.worksheets.getItemOrNullObject(sheetName);
        await ctx.sync();
        if (ws.isNullObject) return; // button pressed in a workbook without that tab
        // the right file only: a member file also has a hidden 'Approvals' tab, a tracker has no 'Submit' tab
        const need = { 'Capacity Planner': ['Plan Data'], Approvals: ['Approval Data', 'Need Clarification'], Timesheet: ['Billable', 'Non-Billable'] }[sheetName] || [];
        const have = need.map(n => ctx.workbook.worksheets.getItemOrNullObject(n));
        await ctx.sync();
        if (have.some(x => x.isNullObject)) return;
        let target = ws; let where = sheetName;
        if (sheetName === 'Approvals') {
          const act = ctx.workbook.worksheets.getActiveWorksheet();
          act.load('name');
          await ctx.sync();
          if (act.name === 'Need Clarification') { target = act; where = act.name; }
        }
        if (sheetName !== 'Timesheet') {
          const spot = await hwSpot(ctx, target, where);
          const lock = await hwOpen(ctx, [target]);
          hwSay(target, spot, 'Saving…', true);
          lock();
          await ctx.sync();
        }
        await fn(ctx);
        await ctx.sync();
      });
    } catch (e) {
      try {
        await Excel.run(async ctx => {
          let target = ctx.workbook.worksheets.getItem(sheetName); let where = sheetName;
          const act = ctx.workbook.worksheets.getActiveWorksheet();
          act.load('name');
          await ctx.sync();
          if (sheetName === 'Approvals' && act.name === 'Need Clarification') { target = act; where = act.name; }
          const cell = await hwSpot(ctx, target, where);
          const lock = await hwOpen(ctx, [target]);
          target.getRange(cell).values = [['⚠ Could not save: ' + e.message]];
          lock();
          await ctx.sync();
        });
      } catch (e2) { /* nothing more to do */ }
    } finally {
      hwBusy = false;
      event.completed();
    }
  };
}

if (typeof module !== 'undefined') module.exports = { hwLayout, hwFmt, hwDone, hwNum, hwPlan, hwApprovals, hwTimesheet, hwCommand };

if (typeof Office !== 'undefined') {
  Office.onReady(() => {
    if (!Office.actions) return;
    Office.actions.associate('submitPlan', hwCommand(hwPlan, 'Capacity Planner'));
    Office.actions.associate('submitApprovals', hwCommand(hwApprovals, 'Approvals'));
    Office.actions.associate('submitTimesheet', hwCommand(hwTimesheet, 'Timesheet'));
  });
}
