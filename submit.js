/*
 * Hemsworth Submit buttons (ribbon: Home → Submit plan / Submit approvals / Submit timesheet).
 * Same rules as the cloud scripts (cloud_tracker.ts, cloud_timesheet.ts), run in the browser with the
 * user's own login: read everything once, work out the save, write once. Takes a few seconds.
 * Sheets may be protected (no password): they are opened for the write and locked again.
 * v2.8: every save is read back before "✓" is shown; hours typed as text are accepted; project numbers are
 * saved as text so the client name resolves; a click in the wrong file does nothing; row limits match the sheets.
 * v2.17: Submit on a day that is already submitted keeps the typed lines (it used to clear them); every line above
 * "Details of the projects" is read, also when rows were added; after a back-dated save the Back date box is emptied.
 * v2.15: clearing the typed rows after a save works when a cell is merged over several columns (found in real Excel).
 * v2.14: columns are found by their header text (Priority, Duration, Project Number - Client Name can be added or
 * moved without touching this code); new rows go on TOP of Plan Data / Approval Data (blank rows are closed up, rows
 * are inserted under the first row, nothing is overwritten); durations are hh:mm; status messages are cleared when
 * the file opens or the page is edited; timesheets without projects (HR, Finance, IT) save into Non-Billable by activity.
 */
const HW_VERSION = '2.17';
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


/* ---------------- v2.14 helpers: headers, durations, room at the top of a table ---------------- */
const hwNorm = s => String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase();
function hwCol(i) { let s = ''; let n = i + 1; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function hwIdx(letters) { let n = 0; for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }
// index of the first header equal to one of `names`, else the first header containing `contains`; -1 when there is none
function hwFind(heads, names, contains) {
  const h = heads.map(hwNorm);
  for (const n of names) { const i = h.indexOf(n); if (i >= 0) return i; }
  if (contains) for (let i = 0; i < h.length; i++) if (h[i].indexOf(contains) >= 0) return i;
  return -1;
}
// a duration as hours: "1:30" / "01:30", a time value (0.0625 = 1:30), or plain hours (1.5, 8). '' stays ''; anything else NaN
function hwDur(v) {
  if (typeof v === 'number') {
    if (v < 0) return NaN;
    if (v < 1) return Math.round(v * 1440) / 60;
    return v <= 24 ? v : NaN;
  }
  const s = String(v == null ? '' : v).trim();
  if (s === '') return '';
  const m = /^(\d{1,2}):([0-5]\d)(:[0-5]\d)?$/.exec(s);
  if (m) return (Number(m[1]) * 60 + Number(m[2])) / 60;
  return hwNum(s);
}
function hwPlanMap(heads) {
  return {
    member: hwFind(heads, ['team member']),
    from: hwFind(heads, ['date', 'from']),
    to: hwFind(heads, ['to']),
    project: hwFind(heads, ['project number'], 'project'),
    hours: hwFind(heads, ['hours', 'total hours']),
    duration: hwFind(heads, ['duration', 'duration (hh:mm)'], 'duration'),
    activity: hwFind(heads, ['activity']),
    remarks: hwFind(heads, ['remarks']),
    check: hwFind(heads, ['check']),
    priority: hwFind(heads, ['priority']),
  };
}
function hwPdMap(heads) {
  return {
    sno: hwFind(heads, ['s. no.', 's.no.', 's. no']),
    project: hwFind(heads, ['project number']),
    member: hwFind(heads, ['team member']),
    activity: hwFind(heads, ['activity']),
    start: hwFind(heads, ['planned start date']),
    end: hwFind(heads, ['planned end date']),
    hours: hwFind(heads, ['total hours']),
    duration: hwFind(heads, ['duration'], 'duration'),
    remarks: hwFind(heads, ['remarks']),
    booked: hwFind(heads, ['booked on']),
    priority: hwFind(heads, ['priority']),
  };
}
const hwMsgText = v => /^(✓|⚠|ℹ|Saving…)/.test(String(v == null ? '' : v).trim());

/* Room for n new rows at the TOP of a table (newest first) without touching what is saved.
 * If the first n rows are empty they are used as they are. Otherwise n rows are inserted UNDER the first row (so
 * formulas that point at the table keep covering it), the first row is copied below them, and the copy is read back
 * before anything is placed on top. Returns '' when there is room, or the reason it could not be made. */
async function hwTop(ctx, ws, first, n, lastCol, keys) {
  const kIdx = keys.map(hwIdx);
  const lo = Math.min(...kIdx); const hi = Math.max(...kIdx);
  const probe = hwLoad(ws.getRange(`${hwCol(lo)}${first}:${hwCol(hi)}${first + n - 1}`));
  const old = hwLoad(ws.getRange(`${hwCol(lo)}${first}:${hwCol(hi)}${first}`));
  await ctx.sync();
  if (!probe.values.some(r => kIdx.some(k => String(r[k - lo]) !== ''))) return '';
  ws.getRange(`${first + 1}:${first + n}`).insert('Down');
  await ctx.sync();
  ws.getRange(`A${first + n}:${lastCol}${first + n}`).copyFrom(ws.getRange(`A${first}:${lastCol}${first}`), 'All');
  await ctx.sync();
  const copy = hwLoad(ws.getRange(`${hwCol(lo)}${first + n}:${hwCol(hi)}${first + n}`));
  await ctx.sync();
  if (!kIdx.every(k => String(copy.values[0][k - lo]) === String(old.values[0][k - lo]))) {
    ws.getRange(`${first + 1}:${first + n}`).delete('Up');
    await ctx.sync();
    return 'the saved rows could not be moved safely, so nothing was changed';
  }
  return '';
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
  const FIRST = 10; const LAST = 22; const PD_LAST = 5003;
  // every column is found by its header text, so Priority / Duration / Project - Client can be added or moved
  const hdr = hwLoad(ws.getRange('B9:Z9'));
  const form = hwLoad(ws.getRange(`B${FIRST}:Z${LAST}`));
  const pdh = hwLoad(pd.getRange('A3:AF3'));
  const close = await hwOpen(ctx, [ws, pd]);
  const say = (t, good) => {
    hwSay(ws, 'D8', t, good);
    ws.getRange('F1').values = [['']];
    ws.getRange('B23').values = [['']];
    close();
  };
  const H = hwPlanMap(hdr.values[0]);
  const P = hwPdMap(pdh.values[0]);
  // a heading that cannot be found falls back to where the column has always been, so older layouts keep working
  const spanOld = String(hdr.values[0][1]).trim() === 'From';
  const legacyH = { member: 0, from: 1, to: spanOld ? 2 : -1, project: spanOld ? 3 : 2, hours: 8, activity: 9, remarks: 11, check: 13 };
  Object.keys(legacyH).forEach(k => { if (H[k] < 0 && !(k === 'hours' && H.duration >= 0)) H[k] = legacyH[k]; });
  const legacyP = { sno: 1, project: 2, member: 3, activity: 4, start: 5, end: 6, hours: 7, remarks: 14, booked: 16 };
  Object.keys(legacyP).forEach(k => { if (P[k] < 0) P[k] = legacyP[k]; });
  if (H.member < 0 || H.from < 0 || H.project < 0 || (H.hours < 0 && H.duration < 0)) { say('⚠ The planner headings were not found (Team member, Date, Project Number, Hours). Nothing was saved.', false); return; }
  if (P.project < 0 || P.member < 0 || P.start < 0 || P.hours < 0) { say('⚠ Plan Data headings were not found. Nothing was saved.', false); return; }
  const span = H.to >= 0;
  if (H.priority >= 0 && P.priority < 0) { say('⚠ Plan Data has no Priority column. Nothing was saved.', false); return; }

  const rows = []; let bad = 0; let over = 0; let noPriority = 0; let noHours = 0;
  form.values.forEach(r => {
    const get = k => (H[k] >= 0 ? r[H[k]] : '');
    const blank = ['member', 'from', 'to', 'project', 'hours', 'duration', 'priority'].every(k => String(get(k)) === '');
    if (blank) return;
    const c = String(get('check'));
    if (c.indexOf('✓') !== 0 && c.indexOf('ℹ') !== 0) { bad++; return; }
    if (c.indexOf('ℹ') === 0) over++;
    const hrs = H.duration >= 0 && String(get('duration')) !== '' ? hwDur(get('duration')) : hwNum(get('hours'));
    if (typeof hrs !== 'number' || isNaN(hrs) || hrs <= 0) { noHours++; return; }
    const pr = String(get('priority')).trim();
    // v2.16: Priority is optional
    const pj = hwProj(get('project'));
    rows.push({
      project: /^\d+$/.test(pj) ? Number(pj) : pj, member: String(get('member')), activity: String(get('activity')),
      start: Number(get('from')), end: Number(span ? get('to') : get('from')), hours: hrs, remarks: String(get('remarks')), priority: pr,
    });
  });
  if (bad > 0) { say(`⚠ ${bad} row(s) have a ⚠ in Check. Fix them, then submit again. Nothing was saved.`, false); return; }
  if (noHours > 0) { say(`⚠ ${noHours} row(s) have no ${H.duration >= 0 ? 'Duration' : 'Hours'}. Nothing was saved.`, false); return; }
  if (rows.length === 0) { say(span ? '⚠ Nothing to save. Fill Team member, From, To, Project Number and Hours.' : '⚠ Nothing to save. Fill Team member, Date, Project Number and Hours.', false); return; }
  const N = rows.length;

  // what is in Plan Data now: which rows are used, and a row of formulas to copy
  const pc = k => hwCol(P[k]);
  const projCol = hwLoad(pd.getRange(`${pc('project')}4:${pc('project')}${PD_LAST}`));
  const memCol = hwLoad(pd.getRange(`${pc('member')}4:${pc('member')}${PD_LAST}`));
  const fmCol = pd.getRange(`B4:B${PD_LAST}`); fmCol.load('formulas');
  await ctx.sync();
  const used = projCol.values.map((r, i) => String(r[0]) !== '' || String(memCol.values[i][0]) !== '');
  let lastUsed = -1; used.forEach((u, i) => { if (u) lastUsed = i; });
  let tr = -1;
  for (let i = 0; i < fmCol.formulas.length; i++) { if (String(fmCol.formulas[i][0]).charAt(0) === '=' && (used[i] || tr < 0)) { tr = i; if (used[i]) break; } }
  if (tr < 0) { say('⚠ Plan Data has no formula row. Nothing was saved.', false); return; }
  let width = 0; pdh.values[0].forEach((h, i) => { if (String(h) !== '') width = i + 1; });
  const LC = hwCol(width - 1);
  const templ = pd.getRange(`A${tr + 4}:${LC}${tr + 4}`); templ.load('formulasR1C1');
  await ctx.sync();
  const formulas = templ.formulasR1C1[0].slice();

  // blank rows between saved rows are closed up (deleting an empty row loses nothing)
  if (lastUsed >= 0) {
    const runs = []; let i = 0;
    while (i <= lastUsed) { if (!used[i]) { let j = i; while (j + 1 <= lastUsed && !used[j + 1]) j++; runs.push([i + 4, j + 4]); i = j + 1; } else i++; }
    runs.reverse().forEach(([a, b]) => pd.getRange(`${a}:${b}`).delete('Up'));
    if (runs.length) await ctx.sync();
  }
  const saved = lastUsed < 0 ? 0 : used.filter(Boolean).length;
  const keys = ['project', 'member', 'start'].filter(k => P[k] >= 0).map(k => hwCol(P[k]));
  const room = saved === 0 ? '' : await hwTop(ctx, pd, 4, N, LC, keys);
  if (room) { say(`⚠ ${room}. Your rows are still on this page.`, false); return; }

  // the new rows are written as values; formula columns get the formulas of a saved row
  const end = 3 + N;
  const inputs = new Set(['project', 'member', 'activity', 'start', 'end', 'hours', 'duration', 'remarks', 'booked', 'priority'].filter(k => P[k] >= 0).map(k => P[k]));
  formulas.forEach((f, j) => {
    if (String(f).charAt(0) !== '=' || inputs.has(j)) return;
    pd.getRange(`${hwCol(j)}4:${hwCol(j)}${end}`).formulasR1C1 = rows.map(() => [f]);
  });
  const stamp = hwNowIST();
  const put = (k, fn) => { if (P[k] >= 0) pd.getRange(`${pc(k)}4:${pc(k)}${end}`).values = rows.map(r => [fn(r)]); };
  put('project', r => r.project); put('member', r => r.member); put('activity', r => r.activity);
  put('start', r => r.start); put('end', r => r.end); put('hours', r => r.hours);
  put('duration', r => r.hours / 24); put('remarks', r => r.remarks); put('booked', () => stamp); put('priority', r => r.priority);
  await ctx.sync();
  // read back: never show "✓" for a save that did not land
  const checks = [['project', 'project'], ['member', 'member'], ['activity', 'activity'], ['start', 'start'], ['end', 'end'], ['hours', 'hours'], ['priority', 'priority']]
    .filter(([k]) => P[k] >= 0).map(([k, f]) => [f, hwLoad(pd.getRange(`${pc(k)}4:${pc(k)}${end}`))]);
  await ctx.sync();
  const same = checks.every(([f, rg]) => rg.values.every((v, i) => (typeof rows[i][f] === 'number' ? Math.abs(Number(v[0]) - rows[i][f]) < 0.001 : String(v[0]) === String(rows[i][f]))));
  if (!same) { say('⚠ The save could not be confirmed. Your rows are still on this page. Check Plan Data, then ask the admin.', false); return; }
  // clear what was typed (only the input columns), then the message
  // v2.15: a cell merged across several columns (Project D:F, Remarks M:N) cannot be cleared one column at a time
  // (real Excel: "internal error"), so a column is cleared together with the blank-headed columns on its right
  const hv = hdr.values[0];
  ['member', 'from', 'to', 'project', 'hours', 'duration', 'activity', 'remarks', 'priority'].forEach(k => {
    if (H[k] < 0) return;
    let e = H[k];
    while (e + 1 < hv.length && String(hv[e + 1]).trim() === '') e++;
    // trailing blank headings at the end of the header row are not part of this column
    if (e + 1 >= hv.length) e = H[k];
    ws.getRange(`${hwCol(1 + H[k])}${FIRST}:${hwCol(1 + e)}${LAST}`).clear('Contents');
  });
  say(`✓ Submitted ${N} row(s)${over > 0 ? `, ${over} over 8 h` : ''}`, true);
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
  const room = await hwTop(ctx, ad, 4, data.length, 'N', ['B', 'C', 'E', 'M']);
  if (room) { await say(`⚠ NOT SAVED: ${room}`, false); return; }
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
  // simple screen: the entry lines end 3 rows above "Details of the projects" (rows 10-19 unless lines were added or deleted)
  const t = bcol.findIndex(r => String(r[0]).indexOf('Details of the projects') === 0);
  return { last: t >= 3 ? 10 + t - 3 : 19, o1: 0, o2: 0 };
}
function hwClearEntry(ts, L) {
  (L.o1 ? [`G10:G${L.last}`, `I10:I${L.last}`, `B${L.o1}:B${L.o2}`, `D${L.o1}:D${L.o2}`, `G${L.o1}:G${L.o2}`, `I${L.o1}:I${L.o2}`, `K10:M${L.last}`] : [`G10:G${L.last}`, `I10:I${L.last}`, `K10:M${L.last}`])
    .forEach(a => ts.getRange(a).clear(Excel.ClearApplyTo.contents));
  if (!L.o1) { ts.getRange(`B10:B${L.last}`).clear(Excel.ClearApplyTo.contents); ts.getRange(`D10:D${L.last}`).clear(Excel.ClearApplyTo.contents); return; }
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
  const c4 = ts.getRange('C4');
  c4.load('values,formulas');
  const back4 = hwLoad(ts.getRange('D4')); // "Back date (optional)": only where the date in C4 is a formula that reads it
  const bcol = hwLoad(ts.getRange('B10:B200'));
  const hdr = hwLoad(ts.getRange('B9:M9'));
  const bvR = hwLoad(bws.getRange(`C4:N${HW_ROWS}`));
  const nvR = hwLoad(nws.getRange(`C4:I${HW_ROWS}`));
  const logR = hwLoad(sub.getRange('B15:G1014'));
  // E6 shows P10 while C4 still holds the date in P9
  const say = msg => { ts.getRange('P9:P10').values = [[c4.values[0][0]], [msg]]; };
  await ctx.sync();
  const HD = hdr.values[0].map(hwNorm);
  const dur = i => /duration/.test(HD[i] || '');
  const indirect = HD.slice(0, 8).findIndex(x => x.indexOf('project') === 0) < 0 && HD.slice(0, 8).indexOf('activity') >= 0;
  const clearEntry = L => {
    if (!indirect) { hwClearEntry(ts, L); return; }
    HD.slice(0, 8).forEach((h, i) => {
      if (/^(activity|duration|hours|enter hours|remarks)/.test(h)) ts.getRange(`${hwCol(1 + i)}10:${hwCol(1 + i)}19`).clear(Excel.ClearApplyTo.contents);
    });
  };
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
  const autoDate = /^=.*\bD\$?4\b/.test(String(c4.formulas[0][0]).replace(/\$/g, ''));
  if (have > 0 && clar === 0) {
    // never clear what was typed: the date is usually still on an earlier day, and the lines belong to another one
    const e1 = hwLoad(ts.getRange(`B10:I${L.last || 19}`));
    const e2 = L.o1 ? hwLoad(ts.getRange(`B${L.o1}:I${L.o2}`)) : null;
    const e3 = hwLoad(ts.getRange(`K10:M${L.last || 19}`));
    await ctx.sync();
    const cols = indirect ? HD.slice(0, 8).map((h, i) => (/^(activity|duration|hours|enter hours|remarks)/.test(h) ? i : -1)).filter(i => i >= 0) : [0, 2, 5, 7];
    const filled = v => String(v == null ? '' : v).trim() !== '';
    const typed = e1.values.concat(e2 ? e2.values : []).some(r => cols.some(i => filled(r[i]))) || (!indirect && e3.values.some(r => r.some(filled)));
    const day = hwFmt(d).slice(0, -5).replace('-', ' ');
    if (typed) say(`⚠ ${day} is already submitted. Your lines are kept: ${autoDate ? 'put the right day in Back date' : 'change the date'}, then Submit.`);
    else say(`✓ ${day} is already submitted to your Team Lead. Nothing was changed.`);
    return;
  }
  if (L.last === 0) { say('The Timesheet layout has changed (Other work title not found). Nothing was saved.'); return; }
  const b1 = hwLoad(ts.getRange(`B10:I${L.last}`));
  const b2 = L.o1 ? hwLoad(ts.getRange(`B${L.o1}:I${L.o2}`)) : null;
  const nr = hwLoad(ts.getRange(`K10:M${L.last}`));
  await ctx.sync();

  const blocks = [{ first: 10, rows: b1.values }].concat(b2 ? [{ first: L.o1, rows: b2.values }] : []);
  const bill = {}; const nb = {}; let problem = '';
  if (indirect) {
    // no projects (HR, Finance, IT): each line is an activity with a duration; saved in Non-Billable by activity
    const ia = HD.slice(0, 8).indexOf('activity');
    const ih = HD.slice(0, 8).findIndex(x => /^(duration|hours|enter hours)/.test(x));
    const ir = HD.slice(0, 8).indexOf('remarks');
    if (ih < 0) problem = 'The Duration column was not found.';
    b1.values.forEach((r, i) => {
      if (ih < 0) return;
      const row = 10 + i; const act = String(r[ia]).trim();
      const h = dur(ih) ? hwDur(r[ih]) : hwNum(r[ih]); const rem = ir >= 0 ? String(r[ir]).trim() : '';
      if (h === '') {
        if (rem !== '') problem = problem || `Row ${row}: remarks but no duration.`;
        else if (act !== '') problem = problem || `Row ${row}: put the duration, or clear the line.`;
        return;
      }
      if (act === '') { problem = problem || `Row ${row}: write or pick the activity.`; return; }
      if (typeof h !== 'number' || isNaN(h) || h < 0 || h > 24) { problem = problem || `Row ${row}: duration must be like 0:30 or 1:15, at most 24 hours.`; return; }
      const o = nb[act];
      if (o) { o.h += h; o.rem = [o.rem, rem].filter(x => x !== '').join('; '); } else nb[act] = { code: act, h, rem };
    });
  } else blocks.forEach(b => {
    b.rows.forEach((r, i) => {
      const row = b.first + i;
      const proj = hwProj(r[0]); const act = String(r[2]).trim();
      const h = dur(5) ? hwDur(r[5]) : hwNum(r[5]); const done = hwDone(r[6]); const rem = String(r[7]).trim();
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
  if (!indirect) nr.values.forEach((r, i) => {
    const code = String(r[0]).trim(); const h = dur(10) ? hwDur(r[1]) : hwNum(r[1]); const rem = String(r[2]).trim();
    if (code === '' && h === '' && rem === '') return;
    if (code === '' || typeof h !== 'number' || isNaN(h) || h < 0 || h > 24) { problem = problem || `Non-billable row ${i + 10}: pick a code and put hours (0 removes a saved line).`; return; }
    const o = nb[code];
    if (o) { o.h += h; o.rem = [o.rem, rem].filter(x => x !== '').join('; '); }
    else nb[code] = { code, h, rem };
  });
  if (problem !== '') { say(`${problem} Nothing was saved.`); return; }
  const bKeys = Object.keys(bill); const nKeys = Object.keys(nb);
  if (bKeys.length === 0 && nKeys.length === 0) { say(indirect ? 'Write what you did and its duration first. Nothing was saved.' : 'Put your hours against the work you did first. Nothing was saved.'); return; }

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
  clearEntry(L);
  const wasBack = autoDate && back4.values[0][0] !== '';
  if (wasBack) ts.getRange('D4:D5').clear(Excel.ClearApplyTo.contents); // back to today
  const done = msg => { ts.getRange('P9:P10').values = [[wasBack ? today : c4.values[0][0]], [msg]]; };
  done(`✓ ${total}h saved for ${hwFmt(d).slice(0, -5).replace('-', ' ')} and sent to your Team Lead${doneN > 0 ? ` · ${doneN} marked Done` : ''}`);
}

/* ---------------- old messages must not look like new ones ---------------- */
let hwQuietUntil = 0;
const HW_WATCHED = [['Capacity Planner', 'Plan Data'], ['Need Clarification', 'Approval Data'], ['Approvals', 'Approval Data']];
// when the file opens: a "✓ Submitted" left from an earlier day is cleared
async function hwClearStale() {
  try {
    await Excel.run(async ctx => {
      const wb = ctx.workbook;
      const todo = [];
      for (const [name, need] of HW_WATCHED) {
        const ws = wb.worksheets.getItemOrNullObject(name);
        const dep = wb.worksheets.getItemOrNullObject(need);
        await ctx.sync();
        if (ws.isNullObject || dep.isNullObject) continue;
        const spot = await hwSpot(ctx, ws, name);
        todo.push({ ws, spot, c: hwLoad(ws.getRange(spot)) });
      }
      await ctx.sync();
      const stale = todo.filter(t => hwMsgText(t.c.values[0][0]));
      if (stale.length === 0) return;
      const close = await hwOpen(ctx, stale.map(t => t.ws));
      stale.forEach(t => t.ws.getRange(t.spot).clear('Contents'));
      await ctx.sync();
      close();
      await ctx.sync();
    });
  } catch (e) { /* a courtesy: never block the workbook */ }
}
// while the page is being edited the last message no longer describes it: clear it
let hwWatched = false;
async function hwWatch() {
  if (hwWatched) return;
  hwWatched = true;
  try {
    await Excel.run(async ctx => {
      const wb = ctx.workbook;
      for (const [name, need] of HW_WATCHED) {
        const ws = wb.worksheets.getItemOrNullObject(name);
        const dep = wb.worksheets.getItemOrNullObject(need);
        await ctx.sync();
        if (ws.isNullObject || dep.isNullObject) continue;
        ws.onChanged.add(async ev => {
          if (hwBusy || Date.now() < hwQuietUntil) return;
          try {
            await Excel.run(async c2 => {
              const w = c2.workbook.worksheets.getItem(name);
              const spot = await hwSpot(c2, w, name);
              if (String(ev.address || '').split('!').pop() === spot) return; // the message itself
              const cell = hwLoad(w.getRange(spot));
              await c2.sync();
              if (!hwMsgText(cell.values[0][0])) return;
              const close = await hwOpen(c2, [w]);
              w.getRange(spot).clear('Contents');
              await c2.sync();
              close();
              await c2.sync();
            });
          } catch (e) { /* nothing to do */ }
        });
      }
      await ctx.sync();
    });
  } catch (e) { hwWatched = false; }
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
      hwQuietUntil = Date.now() + 6000; // edits made by this save must not clear its own message
      event.completed();
    }
  };
}

if (typeof module !== 'undefined') module.exports = { hwLayout, hwFmt, hwDone, hwNum, hwDur, hwFind, hwPlanMap, hwPdMap, hwCol, hwIdx, hwTop, hwPlan, hwApprovals, hwTimesheet, hwCommand, hwMsgText };

if (typeof Office !== 'undefined') {
  Office.onReady(() => {
    if (!Office.actions) return;
    Office.actions.associate('submitPlan', hwCommand(hwPlan, 'Capacity Planner'));
    Office.actions.associate('submitApprovals', hwCommand(hwApprovals, 'Approvals'));
    Office.actions.associate('submitTimesheet', hwCommand(hwTimesheet, 'Timesheet'));
    hwClearStale();
    hwWatch();
  });
}
