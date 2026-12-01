// Clinic Template Tool: Excel add-in front end. Analysis lives in engine.js (TE).
// Clinic Eligibility files use Sohar's own core.js / rules.js (SoharCore / SoharRules, byte-identical copies).
'use strict';
const APP_VERSION = '1.6.0';   // bump with every ?v= in taskpane.html
const SC = SoharCore, SR = SoharRules;
const $ = s => document.querySelector(s);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pct = (x, d = 0) => x == null || isNaN(x) ? '—' : (x * 100).toFixed(d) + '%';
const num = x => x == null || isNaN(x) ? '—' : Math.round(x).toLocaleString();
const days = x => x == null ? '—' : x + (x === 1 ? ' day' : ' days');

const SHEETS = { appt: 'Appointment List', ref: 'Ref', st: 'Slot Types', prov: 'Providers', hist: 'TA 3NA History', eskst: 'PT ESK Status', pcr: 'Payer Credential Rules', ex: 'Template Exceptions', co: 'Call-out Tracker', wl: 'Waitlist', rg: 'Clinic Regions' };
const OUT_PREFIX = 'TA ', PT_PREFIX = 'PT ';   // TA tabs are counts only; PT tabs list patients by LASFIR code
const VIEWS = [['overview', 'Overview'], ['templates', 'Templates'], ['access', 'Access'], ['cadence', 'Cadence'], ['funnel', 'Funnel'], ['recall', 'Recall'], ['visits', 'Visits'], ['impact', 'Provider impact'], ['trends', 'Trends'], ['exceptions', 'Time off & closures'], ['pto', 'PTO impact'], ['callouts', 'Call-outs & waitlist'], ['builder', 'Template builder'], ['contract', 'Contract check'], ['demand', 'Access demand'], ['tmsday', 'TMS access'], ['eligibility', 'Eligibility'], ['benefits', 'Benefits'], ['payers', 'Payers'], ['setup', 'Setup']];
const VIEW_LABEL = Object.fromEntries(VIEWS);
// top tabs; a group with more than one visible view gets a sub-tab row
const NAV = [['schedule', 'Schedule', ['overview', 'templates', 'impact', 'trends', 'visits']], ['planning', 'Planning', ['exceptions', 'pto', 'callouts', 'builder', 'contract']], ['patients', 'Patients', ['cadence', 'funnel', 'recall', 'tmsday']], ['coverage', 'Access', ['demand', 'access', 'eligibility', 'benefits', 'payers']], ['setup', 'Setup', ['setup']]];
const SE_VIEWS = ['eligibility', 'benefits', 'payers'];   // need a Clinic Eligibility file; every other view but Setup needs the appointment list
const SE_WORK_TABLE = 'tblClinicWork';   // the Clinic Work table Sohar's clinicPack makes; the admin's Power Automate flow reads it
const AUTO_SHOW = 'Office.AutoShowTaskpaneWithDocument';
const S = { view: 'overview', data: null, R: null, f: { from: '', to: '', loc: '', prov: '', sl: '' }, opts: { lateHours: 24, target: 14, asOf: '', releaseHours: 24, convDays: 90, lapsedDays: 60, overdueMult: 1.5, tmsCount: 30, maintDays: 180, matchDays: 10, dayStart: '08:00', dayEnd: '18:00' }, heatMetric: 'fill', trendType: '', impactWhy: '', recallState: 'call', pto: { prov: '', from: '', to: '', start: '', end: '', others: true, preserveAdmin: true, weekdaysOnly: true, searchDays: 45, adminTypes: 'admin', maxFill: 50 }, Rall: null, PT: null, store: null, mode: 'pane', full: false,
  SE: null, E: null, sub: {}, sePill: '', seQ: '', seBen: '', users: [], name: '', picking: false, askWho: false, boot: null, theme: '', themeSwap: false };

// ---------- who's using the tool ----------
// People add their name to the workbook (document setting ctUsers: [{ name, added }]); no sheet is added. This computer keeps, per
// workbook, who picked today and who has used it here before (localStorage "ctWho:<workbook key>"). The first open each day asks
// "Enter your name" from that list, with nobody picked. The pane decides; full screen gets the pane's pick with each load.
// askWho is set only when running inside Excel (and the headless harness), so Node tests that draw views see them straight away.
const USERS_KEY = 'ctUsers', WBID_KEY = 'ctWbId';
const userKey = n => String(n == null ? '' : n).trim().toLowerCase();
const cleanName = s => String(s == null ? '' : s).replace(/\s+/g, ' ').slice(0, 30).trim();
function userList(v){
  const seen = new Set(), out = [];
  for (const x of Array.isArray(v) ? v : []){
    const name = cleanName(x && typeof x === 'object' ? x.name : x), k = userKey(name); if (!name || seen.has(k)) continue;
    seen.add(k); out.push({ name, added: String((x && x.added) || '') });
  }
  return out;
}
const withUser = (list, name, at) => { const L = userList(list), n = cleanName(name); return !n || L.some(u => userKey(u.name) === userKey(n)) ? L : L.concat([{ name: n, added: at || new Date().toISOString().slice(0, 10) }]); };
// the people who have used this computer on this workbook first (most recent first), then everyone else A-Z
function pickOrder(users, here){
  const H = (here || []).map(userKey), rank = u => { const i = H.indexOf(userKey(u.name)); return i < 0 ? Infinity : i; };
  return (users || []).map(u => Object.assign({}, u, { here: rank(u) !== Infinity })).sort((a, b) => rank(a) - rank(b) || a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
}
function wbKeyOf(s){
  let h = 0x811c9dc5; const t = String(s || '').trim().toLowerCase().replace(/[?#].*$/, '');
  for (let i = 0; i < t.length; i++){ h ^= t.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
  return t ? 'w' + h.toString(36) : '';
}
// what this computer remembers for one workbook: { day: '2026-11-07', name: 'Sam', used: ['Sam', 'Ana'] }. The pick lasts the day.
function whoRec(json){ try { const o = JSON.parse(json || '{}') || {}; return { day: String(o.day || ''), name: String(o.name || ''), used: Array.isArray(o.used) ? o.used.map(String).filter(Boolean) : [] }; } catch { return { day: '', name: '', used: [] }; } }
const whoToday = (rec, day) => rec && rec.day === day ? rec.name : '';
const whoPick = (rec, name, day) => ({ day, name, used: [name].concat(((rec && rec.used) || []).filter(n => userKey(n) !== userKey(name))).slice(0, 20) });
const dayIso = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
const LS = { get(k){ try { return localStorage.getItem(k) || ''; } catch { return ''; } }, set(k, v){ try { localStorage.setItem(k, v); } catch { /* this session only */ } } };

// ---------- light / dark ----------
// Kept per computer (localStorage ctTheme); with none saved it follows Windows (the CSS does too, so nothing flashes). Full
// screen opens with the pane's (?theme= on its URL, because the dialog may not share the pane's storage) and each side tells
// the other when it changes ({ ev: 'theme' }). Sets data-theme on <html>.
const THEME_KEY = 'ctTheme';
const okTheme = t => t === 'dark' || t === 'light';
function startTheme(){
  let t = '';
  try { t = new URLSearchParams(location.search).get('theme') || ''; } catch { /* no URL here */ }
  if (!okTheme(t)) t = LS.get(THEME_KEY);
  if (!okTheme(t)) { try { t = window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light'; } catch { t = 'light'; } }
  return t;
}
function applyTheme(t, save){
  if (!okTheme(t)) return;
  S.themeSwap = S.themeSwap || (!!S.theme && S.theme !== t); S.theme = t;
  try { document.documentElement.dataset.theme = t; } catch { /* no page (tests) */ }
  if (save) LS.set(THEME_KEY, t);
}
function workbookKey(){
  let url = ''; try { url = Office.context.document.url || ''; } catch { /* no document */ }
  if (url) return wbKeyOf(url);
  let id = S.store && S.store.getDoc(WBID_KEY);
  if (!id && S.store){ id = `id${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`; Promise.resolve(S.store.setDoc(WBID_KEY, id)).catch(() => {}); }
  return wbKeyOf(id);
}
const whoKey = () => { if (!S.wb) S.wb = workbookKey(); return S.wb ? `ctWho:${S.wb}` : ''; };
const whoRead = () => whoRec(whoKey() ? LS.get(whoKey()) : '');
// today's pick on this computer, if they're still on the workbook's list
function loadWho(){
  if (S.mode === 'dialog') return;
  const n = whoToday(whoRead(), dayIso()), u = n && S.users.find(x => userKey(x.name) === userKey(n));
  S.name = u ? u.name : '';
}
function setWho(name){
  S.name = name || ''; S.picking = false;
  if (S.mode === 'dialog'){ if (S.store && S.store.send) S.store.send({ ev: 'who', name: S.name }); return; }
  if (whoKey() && name) LS.set(whoKey(), JSON.stringify(whoPick(whoRead(), name, dayIso())));
  if (toChild) toChild({ ev: 'who', name: S.name });
}
const mustPick = () => S.askWho && (!S.name || S.picking);

// ---------- small UI helpers ----------
function toast(kind, html, ms = 5000){ const d = document.createElement('div'); d.className = 'msg ' + kind; d.innerHTML = html; $('#toast').appendChild(d); setTimeout(() => d.remove(), ms); }
function busy(on, msg){ $('#busy').hidden = !on; if (msg) $('#busyMsg').textContent = msg; }
// a control's data-act/k/m/v/p as a selector, so it can be found again after #app is re-drawn
function actSel(el){ const d = el && el.dataset; return d && d.act ? ['act', 'k', 'm', 'v', 'p'].filter(k => d[k] != null).map(k => `[data-${k}="${String(d[k]).replace(/["\\]/g, '\\$&')}"]`).join('') : ''; }
// the dialog takes keyboard focus (its first field, else first button, or `first`) and closing it puts focus back on the
// control that opened it, found again by actSel (a Save re-draws #app); otherwise focus falls to the top of the page
let modalFrom = '';
const FOCUSABLE = 'textarea, input, select, button';
function openModal(html, first){
  if ($('#modal').hidden) modalFrom = actSel(document.activeElement);
  $('#sheet').innerHTML = html; $('#modal').hidden = false;
  const el = (first && $('#sheet').querySelector(first)) || $('#sheet').querySelector(FOCUSABLE); if (el) el.focus();
}
function closeModal(){
  $('#modal').hidden = true; $('#sheet').innerHTML = ''; const r = askRes; askRes = null;
  const sel = modalFrom; modalFrom = ''; const el = sel && $('#app').querySelector(sel); if (el) el.focus();
  if (r) r(false);
}
// Office add-ins block window.confirm, so yes/no questions use the in-pane modal. Closing it any other way = Cancel.
let askRes = null;
function ask(html, ok = 'Continue'){
  return new Promise(res => {
    // focus starts on Cancel: these confirm a replace, so Enter alone should not do it
    openModal(`<h2>Please confirm</h2><div>${html}</div><div class="row" style="margin-top:12px"><button class="btn primary" data-act="askYes">${esc(ok)}</button><button class="btn" data-act="askNo">Cancel</button></div>`, '[data-act="askNo"]');
    askRes = res;
  });
}
$('#modal').addEventListener('click', e => { if (e.target.id === 'modal') closeModal(); });
// Tab and Shift+Tab stay inside an open dialog (aria-modal alone does not keep them there)
document.addEventListener('keydown', e => {
  if ($('#modal').hidden) return;
  if (e.key === 'Escape') return closeModal();
  if (e.key !== 'Tab') return;
  const f = Array.from($('#sheet').querySelectorAll(FOCUSABLE)).filter(x => !x.disabled); if (!f.length) return;
  const i = f.indexOf(document.activeElement), j = e.shiftKey ? (i <= 0 ? f.length - 1 : i - 1) : (i < 0 || i === f.length - 1 ? 0 : i + 1);
  e.preventDefault(); f[j].focus();
});

// ---------- workbook access ----------
function OfficeStore(){
  const CHUNK = 2500;
  async function readBig(ctx, ws, rows, cols, chunk = CHUNK){
    const out = [];
    for (let r = 0; r < rows; r += chunk){ const g = ws.getRangeByIndexes(r, 0, Math.min(chunk, rows - r), cols); g.load('values'); await ctx.sync(); out.push(...g.values); }
    return out;
  }
  async function sheetFor(ctx, name){ const ws = ctx.workbook.worksheets.getItemOrNullObject(name); await ctx.sync(); if (!ws.isNullObject) return { ws, fresh: false }; return { ws: ctx.workbook.worksheets.add(name), fresh: true }; }
  // Clinic Work: the sheet keeps the last write per Kind + Key, the admin applies the newest When. When the sheet already has
  // that Kind + Key at or after this change's When (another PC's clock runs ahead, or this write waited behind a slow one),
  // restamp the change just after it (max(now, that When + 1 ms)) so both sides pick the same winner.
  function lastWins(cur, ch){
    const id = r => `${String(r.Kind ?? '').trim().toLowerCase()}|${String(r.Key ?? '').trim().toLowerCase()}`, mine = id(ch);
    const prev = Math.max(-Infinity, ...SR.tableObjects(cur).filter(r => id(r) === mine).map(r => Date.parse(String(r.When ?? '').trim())).filter(n => !isNaN(n)));
    const at = Date.parse(String(ch.When ?? '').trim());
    return prev < (isNaN(at) ? Date.now() : at) ? ch : Object.assign({}, ch, { When: new Date(Math.max(Date.now(), prev + 1)).toISOString() });
  }
  // text: '@' on the range in the same batch, before the values, so Excel keeps '0090001' and '=> new card' as typed
  async function writeRows(ctx, ws, aoa, r0 = 0, text = false){
    const w = Math.max(1, ...aoa.map(r => r.length)); const rows = aoa.map(r => { const x = r.slice(); while (x.length < w) x.push(''); return x.map(v => v == null ? '' : text ? String(v) : v); });
    for (let i = 0; i < rows.length; i += 1000){ const part = rows.slice(i, i + 1000); const g = ws.getRangeByIndexes(r0 + i, 0, part.length, w); if (text) g.numberFormat = part.map(r => r.map(() => '@')); g.values = part; await ctx.sync(); }
    return w;
  }
  // fmt.table (Clinic Work): Power Automate's "List rows present in a table" sees only rows inside the table, so after the
  // in-place write the table grows to header + every row (never shrinks; header in row 1, as Sohar writes it). That also pulls in
  // rows an older write left below it. resize needs ExcelApi 1.13; else rows.add, which inserts and pushes what is below down, so
  // those copies are cleared after. Whatever fails, the rows already written stay on the sheet; the result says if the table has them.
  async function fitTable(ctx, ws, name, aoa, w){
    const t = ws.tables.getItemOrNullObject(name); await ctx.sync();
    if (t.isNullObject) return { table: 'missing' };
    const bounds = async () => { const r = t.getRange(); r.load('rowIndex,columnIndex,rowCount,columnCount'); await ctx.sync(); return r; };
    const b = await bounds();
    if (b.rowIndex !== 0 || b.columnIndex !== 0) return { table: 'short' };
    if (b.rowCount >= aoa.length && b.columnCount >= w) return { table: 'ok' };
    try { t.resize(ws.getRangeByIndexes(0, 0, Math.max(b.rowCount, aoa.length), Math.max(b.columnCount, w))); await ctx.sync(); return { table: 'ok' }; }
    catch (e){ console.warn('Table resize failed; adding rows instead', e); }
    if (b.rowCount >= aoa.length) return { table: 'short' };   // only columns were missing: rows.add can't add those
    try {
      const add = aoa.slice(b.rowCount).map(r => Array.from({ length: b.columnCount }, (_, j) => (r[j] == null ? '' : String(r[j]))));
      t.rows.add(null, add.map(r => r.map(() => '')));   // blank first: in a General cell '0090001' turns into a number and '=…' into a formula
      const g = ws.getRangeByIndexes(b.rowCount, 0, add.length, b.columnCount); g.numberFormat = add.map(r => r.map(() => '@')); g.values = add;
      await ctx.sync();
    } catch (e){ console.warn('Adding table rows failed', e); return { table: 'short' }; }
    try {
      const a = t.getRange(); a.load('rowIndex,columnIndex,rowCount,columnCount'); const u = ws.getUsedRangeOrNullObject(true); u.load('rowIndex,rowCount,columnIndex,columnCount'); await ctx.sync();
      const end = u.isNullObject ? 0 : u.rowIndex + u.rowCount, top = a.rowIndex + a.rowCount;
      if (end > top){ ws.getRangeByIndexes(top, 0, end - top, Math.max(a.columnCount, u.columnIndex + u.columnCount)).clear('Contents'); await ctx.sync(); }
    } catch (e){ console.warn('Clearing below the table failed', e); }   // copies left below the table are harmless (last row per Kind + Key wins)
    return { table: 'ok' };
  }
  const settings = () => Office.context.document.settings;
  return {
    live: true,
    // step(i, info), when given, ticks the loading screen as each read finishes (0 tabs, 1 template grids, 2 lookups, 3 visits)
    load: step => Excel.run(async ctx => {
      const tick = (i, o) => { if (step) try { step(i, o); } catch (e){ console.error(e); } };
      const wss = ctx.workbook.worksheets; wss.load('items/name,items/visibility'); await ctx.sync();
      const info = wss.items.map(ws => { const u = ws.getUsedRangeOrNullObject(true); u.load('rowCount,columnCount,rowIndex,columnIndex'); return { ws, name: ws.name, hidden: ws.visibility !== 'Visible', u }; });
      await ctx.sync();
      tick(0, { tabs: info.length });
      const dims = x => x.u.isNullObject ? null : { rows: x.u.rowIndex + x.u.rowCount, cols: x.u.columnIndex + x.u.columnCount };
      const out = { names: info.map(x => x.name), grids: {}, cfg: {}, appt: null, hidden: info.filter(x => x.hidden).map(x => x.name) };
      // a Clinic Eligibility file (it has SE Info): its own sheets are data, never templates or the appointment list
      const seFile = info.some(x => x.name.toLowerCase() === SR.SE_SHEETS.info.toLowerCase());
      // Sohar v0.29 (CTT 1.2.0): the v2 sheets (Clinic Day, SE Appointments, SE Estimates, ...) are the file's own too
      const seNames = Object.values(SR.SE_SHEETS).concat(Object.values(SR.SE2_SHEETS || {})).map(n => n.toLowerCase());
      const isSE = x => seFile && seNames.includes(x.name.toLowerCase());
      const apptX = info.find(x => !isSE(x) && !x.hidden && dims(x) && /^(appointment list|appt list)/i.test(x.name)) || info.find(x => !isSE(x) && dims(x) && /appointment|appt/i.test(x.name) && dims(x).rows > 50);
      const cfgKey = n => (Object.entries(SHEETS).find(([k, v]) => k !== 'appt' && v.toLowerCase() === n.toLowerCase()) || [])[0];
      // templates live on small visible sheets; hidden sheets and report tabs are never read
      const small = info.filter(x => x !== apptX && !isSE(x) && dims(x) && !x.hidden && !x.name.startsWith(OUT_PREFIX) && !x.name.startsWith(PT_PREFIX) && !cfgKey(x.name) && dims(x).rows <= 800 && dims(x).cols <= 80);
      for (let i = 0; i < small.length; i += 6){
        const batch = small.slice(i, i + 6).map(x => { const d = dims(x); const g = x.ws.getRangeByIndexes(0, 0, d.rows, d.cols); g.load('values'); return { x, g }; });
        await ctx.sync(); batch.forEach(b => { out.grids[b.x.name] = b.g.values; });
      }
      tick(1, { scanned: small.length });
      for (const x of info){ const k = cfgKey(x.name); const d = dims(x); if (k && d) out.cfg[k] = await readBig(ctx, x.ws, d.rows, Math.min(d.cols, 20)); }
      tick(2, { lookups: Object.keys(out.cfg).map(k => SHEETS[k]) });
      if (apptX){ const d = dims(apptX); out.appt = { sheet: apptX.name, values: await readBig(ctx, apptX.ws, d.rows, Math.min(d.cols, 60)) }; }
      // SE sheets are hidden and hold 1-3 KB JSON cells: every column, 500 rows a sync (Excel on the web caps a response at 5 MB)
      if (seFile){ out.se = {}; for (const x of info){ const d = dims(x); if (isSE(x) && d && x.name.toLowerCase() !== SR.SE_SHEETS.readMe.toLowerCase()) out.se[x.name] = await readBig(ctx, x.ws, d.rows, d.cols, 500); } }
      tick(3, { appt: out.appt ? { sheet: out.appt.sheet, rows: Math.max(0, out.appt.values.length - 1) } : null, se: seFile });
      return out;
    }),
    // replace a sheet's contents (report and config tabs)
    // fmt.change (Clinic Work; a plain object with its own When, so full screen relays it as is): two people can work one clinic
    // file, so the change is applied (SoharRules.workRows, by header name) to the rows on the sheet now, read in this same run,
    // and aoa is not used. Writing the pane's own copy would drop rows the other person saved since this pane read the sheet.
    // The result then carries rows: the Clinic Work rows written.
    writeSheet: (name, aoa, fmt = {}) => Excel.run(async ctx => {
      const { ws, fresh } = await sheetFor(ctx, name);
      const keep = fmt.keepFormat && !fresh;     // lookup tabs a PM may have colored: replace values only
      let merged = null;
      const apply = cur => { merged = SR.workRows(cur, lastWins(cur, fmt.change)); return [SR.CLINIC_WORK_COLS].concat(merged.map(x => SR.CLINIC_WORK_COLS.map(c => x[c]))); };
      const done = res => (merged ? Object.assign({}, res, { rows: merged }) : res);
      // inPlace (Clinic Work): write over the old rows first and clear what is left below only after that, so a failed write keeps them
      if (fmt.inPlace && !fresh){
        const u = ws.getUsedRangeOrNullObject(true); u.load('rowIndex,rowCount,columnIndex,columnCount'); await ctx.sync();
        const rows = u.isNullObject ? 0 : u.rowIndex + u.rowCount, cols = u.isNullObject ? 0 : u.columnIndex + u.columnCount;
        if (fmt.change) aoa = apply(rows ? await readBig(ctx, ws, rows, cols, 500) : []);
        const w = await writeRows(ctx, ws, aoa, 0, fmt.text);
        if (rows > aoa.length) ws.getRangeByIndexes(aoa.length, 0, rows - aoa.length, Math.max(cols, w)).clear('Contents');
        if (cols > w && aoa.length) ws.getRangeByIndexes(0, w, Math.min(rows, aoa.length), cols - w).clear('Contents');
        await ctx.sync();
        return done(fmt.table ? await fitTable(ctx, ws, fmt.table, aoa, w).catch(e => { console.warn(e); return { table: 'short' }; }) : undefined);
      }
      if (fmt.change) aoa = apply([]);   // a new sheet has no rows yet
      ws.getRange().clear(keep ? 'Contents' : undefined); await ctx.sync();
      const w = await writeRows(ctx, ws, aoa, 0, fmt.text);
      if (keep){ await ctx.sync(); return done(undefined); }
      const hdr = ws.getRangeByIndexes(0, 0, 1, w); hdr.format.font.bold = true; hdr.format.fill.color = '#DCEFED';
      for (const [c, f] of Object.entries(fmt.numFmt || {})) if (aoa.length > 1) ws.getRangeByIndexes(1, +c, aoa.length - 1, 1).numberFormat = Array.from({ length: aoa.length - 1 }, () => [f]);
      ws.freezePanes.freezeRows(1);
      try { ws.getRangeByIndexes(0, 0, Math.min(aoa.length, 400), w).format.autofitColumns(); } catch {}
      await ctx.sync();
      return done(fmt.table ? { table: 'missing' } : undefined);   // a sheet made here has no table
    }),
    replaceAppts: (sheetName, aoa, dateCol) => Excel.run(async ctx => {
      const { ws } = await sheetFor(ctx, sheetName || SHEETS.appt); ws.getRange().clear(); await ctx.sync();
      await writeRows(ctx, ws, aoa);
      if (dateCol != null && aoa.length > 1) ws.getRangeByIndexes(0, dateCol, aoa.length, 1).numberFormat = aoa.map(() => ['m/d/yyyy']);
      await ctx.sync();
    }),
    createTemplate: spec => Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.add(spec.sheet);
      await writeRows(ctx, ws, spec.cells);
      const n = spec.times.length, last = 6 + n;     // grid rows 7..last (1-based)
      ws.getRange(`A7:A${last}`).numberFormat = spec.times.map(() => ['h:mm AM/PM']);
      ws.getRange('B3').numberFormat = [['m/d/yyyy']]; ws.getRange('E3').numberFormat = [['m/d/yyyy']]; ws.getRange('F4').numberFormat = [['m/d/yyyy']];
      const g = ws.getRange(`B7:F${last}`);
      ws.getRange('I5').formulas = [[`=IFERROR(SORT(UNIQUE(TOCOL(B7:F${last},1))),"")`]];
      ws.getRange('J5').formulas = [[`=IF(I5#="","",COUNTIF($B$7:$F$${last},I5#))`]];
      ws.getRange('K5').formulas = [[`=IF(I5#="","",COUNTIF($B$7:$F$${last},I5#)*${spec.step}/60)`]];
      ['B', 'C', 'D', 'E', 'F'].forEach((c, i) => { ws.getRange(String.fromCharCode(76 + i) + '5').formulas = [[`=IF($I5#="","",COUNTIF(${c}$7:${c}$${last},$I5#))`]]; });
      ws.getRange('I2').values = [['Clinical slots / week']];
      ws.getRange('J2').formulas = [[`=SUMPRODUCT(COUNTIF(B7:F${last},FILTER('${SHEETS.st}'!$A$2:$A$300,'${SHEETS.st}'!$B$2:$B$300="Clinical","~")))`]];
      ws.getRange('A2').format.font.size = 14; ws.getRange('A2').format.font.bold = true;
      ['A3', 'D3', 'A4', 'E4', 'A5', 'A6:F6', 'I2', 'I4:P4'].forEach(a => { ws.getRange(a).format.font.bold = true; });
      ws.getRange('A6:F6').format.fill.color = '#DCEFED'; ws.getRange('I4:P4').format.fill.color = '#DCEFED';
      const b = g.format.borders; ['EdgeTop', 'EdgeBottom', 'EdgeLeft', 'EdgeRight', 'InsideVertical', 'InsideHorizontal'].forEach(k => { b.getItem(k).style = 'Continuous'; b.getItem(k).color = '#C9CFC7'; });
      ws.getRange('A:A').format.columnWidth = 70; ws.getRange('B:F').format.columnWidth = 150; ws.getRange('I:I').format.columnWidth = 150;
      try { g.dataValidation.rule = { list: { inCellDropDown: true, source: `='${SHEETS.st}'!$A$2:$A$300` } }; g.dataValidation.errorAlert = { showAlert: false }; } catch {}
      ws.activate(); await ctx.sync();
    }),
    // duplicate a PM's own template tab so its colors, conditional formats, dropdowns, merges and formulas carry over,
    // then drop the other grids on it. Writes use the source tab's coordinates; rows are deleted last, bottom up.
    copyTemplate: spec => Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(spec.src).copy('End'); ws.name = spec.sheet; await ctx.sync();
      for (const [r, c, v, f] of spec.writes){ const g = ws.getRangeByIndexes(r, c, 1, 1); g.values = [[v]]; if (f) g.numberFormat = [[f]]; }
      if (spec.clearSlots) ws.getRangeByIndexes(...spec.slots).clear('Contents');
      await ctx.sync();
      for (const [r0, r1] of spec.deleteRows) ws.getRange(`${r0 + 1}:${r1 + 1}`).delete('Up');
      await ctx.sync();
      // a dropdown that pointed at another grid's list now reads #REF; point it at the Slot Types list instead
      const sl = ws.getRangeByIndexes(...spec.slotsAfter); sl.dataValidation.load('rule'); await ctx.sync();
      const list = sl.dataValidation.rule && sl.dataValidation.rule.list;
      if (!list || /#REF/i.test(String(list.source))){ try { sl.dataValidation.clear(); sl.dataValidation.rule = { list: { inCellDropDown: true, source: spec.dvSource } }; sl.dataValidation.errorAlert = { showAlert: false }; } catch {} }
      ws.activate(); ws.getRangeByIndexes(spec.slotsAfter[0], spec.slotsAfter[1], 1, 1).select(); await ctx.sync();
    }),
    getDoc: k => { try { return settings().get(k); } catch { return null; } },
    setDoc: (k, v) => new Promise(res => { try { settings().set(k, v); settings().saveAsync(() => res()); } catch { res(); } }),
    // add a name to the workbook's list: re-read the saved settings first so a name someone else added since this pane opened
    // isn't lost, then save. Returns the list. A read-only workbook keeps it for this session only.
    addUser: name => new Promise(res => {
      let done = false;
      const add = () => {
        if (done) return; done = true;
        let next = []; try { next = withUser(settings().get(USERS_KEY), name); settings().set(USERS_KEY, next); settings().saveAsync(() => res(next)); } catch { res(next); }
      };
      try { settings().refreshAsync(() => add()); } catch { add(); }
      setTimeout(add, 5000);   // refreshAsync that never answers
    }),
  };
}

// Full screen: an in-page Office dialog that relays its workbook calls through the pane.
const CH = 12000;
function sendChunks(fn, obj){ const s = JSON.stringify(obj); const id = Math.random().toString(36).slice(2); const n = Math.max(1, Math.ceil(s.length / CH)); for (let i = 0; i < n; i++) fn(JSON.stringify({ c: id, i, n, d: s.slice(i * CH, (i + 1) * CH) })); }
function makeRx(handler){ const buf = {}; return str => { let m; try { m = JSON.parse(str); } catch { return; } if (!m || !m.c) return; const b = buf[m.c] || (buf[m.c] = []); b[m.i] = m.d; if (b.filter(x => x != null).length === m.n){ delete buf[m.c]; try { handler(JSON.parse(b.join(''))); } catch (e){ console.error(e); } } }; }
const RELAY_OPS = ['load', 'writeSheet', 'replaceAppts', 'createTemplate', 'copyTemplate', 'setDoc', 'addUser'];
// the full-screen side: Dev Update ids seen in the pane, and the pane's pick when someone switches user there
function RemoteStore(){
  const pend = new Map(); let docs = {};
  const rx = makeRx(m => {
    if (window.DevUpdates && DevUpdates.receive(m)) return;
    if (m.ev === 'who'){ S.name = m.name || ''; S.picking = false; render(); return; }
    if (m.ev === 'theme'){ applyTheme(m.theme, true); render(); S.themeSwap = false; return; }   // switched in the pane
    if (m.rid && pend.has(m.rid)){ const p = pend.get(m.rid); pend.delete(m.rid); m.ok ? p.res(m.res) : p.rej(new Error(m.err)); }
  });
  Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, a => rx(a.message));
  const up = obj => sendChunks(s => Office.context.ui.messageParent(s), obj);
  const call = (op, args) => new Promise((res, rej) => { const rid = Math.random().toString(36).slice(2); pend.set(rid, { res, rej }); up({ rid, op, args }); setTimeout(() => { if (pend.has(rid)){ pend.delete(rid); rej(new Error('Excel didn’t answer. Keep the add-in panel open behind full screen, then try again.')); } }, 120000); });
  return {
    live: true, remote: true,
    async load(){ const d = await call('load'); docs = d.docs || {}; return d; },
    writeSheet: (...a) => call('writeSheet', a), replaceAppts: (...a) => call('replaceAppts', a), createTemplate: (...a) => call('createTemplate', a), copyTemplate: (...a) => call('copyTemplate', a),
    getDoc: k => docs[k] ?? null, async setDoc(k, v){ docs[k] = v; await call('setDoc', [k, v]); },
    async addUser(n){ const r = await call('addUser', [n]); docs[USERS_KEY] = r; return r; },
    send(obj){ up(obj); },
    close(){ up({ ev: 'close' }); },
  };
}
let DLG = null, toChild = null;
const closedFull = () => { DLG = null; toChild = null; S.full = false; if (window.DevUpdates) DevUpdates.setSend(null); reload(); };
function openFull(){
  if (DLG || S.mode !== 'pane') return;
  const base = location.href.replace(/[?#].*$/, '') + '?mode=dialog&theme=' + S.theme;   // opens in the pane's light / dark
  // the Dev Updates already dismissed here go along, so full screen doesn't show them again
  const url = window.DevUpdates ? DevUpdates.dialogUrl(base) : base;
  // 1.5.0 (Brendan, 11/30): full screen opens inside the Excel window (an in-page Office dialog), never a separate window,
  // the way the IVK Tracker and Call Pool PTO do it. Every read and write still goes through this pane.
  Office.context.ui.displayDialogAsync(url, FULL_FRAME, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded){ toast('bad', 'Couldn’t open full screen: ' + esc(res.error && res.error.message)); return; }
    wireFull(res.value);
  });
}
const FULL_FRAME = { height: 95, width: 95, displayInIframe: true };
function wireFull(dlg){
  {   // the full-screen relay, as before 1.2.1
    DLG = dlg; S.full = true; render();
    const reply = obj => { try { sendChunks(s => DLG && DLG.messageChild(s), obj); } catch (e){ console.error(e); } };
    toChild = reply; if (window.DevUpdates) DevUpdates.setSend(reply);
    const rx = makeRx(async m => {
      if (window.DevUpdates && DevUpdates.receive(m)) return;   // a Dev Update dismissed in full screen
      if (m.ev === 'close'){ try { DLG.close(); } catch {} closedFull(); return; }
      if (m.ev === 'who'){ setWho(m.name); render(); return; }   // switched user in full screen
      if (m.ev === 'theme'){ applyTheme(m.theme, true); render(); S.themeSwap = false; return; }   // light / dark switched in full screen
      const { rid, op, args } = m;
      try {
        if (!RELAY_OPS.includes(op)) throw new Error('Unknown request');
        let r = await S.store[op](...(args || []));
        if (op === 'load') r = Object.assign({}, r, { who: S.name, docs: { ctOpts: S.store.getDoc('ctOpts'), ctEsk: S.store.getDoc('ctEsk'), ctEskAt: S.store.getDoc('ctEskAt'), ctFilters: S.store.getDoc('ctFilters'), [AUTO_SHOW]: S.store.getDoc(AUTO_SHOW), [USERS_KEY]: S.store.getDoc(USERS_KEY), [WBID_KEY]: S.store.getDoc(WBID_KEY) } });
        if (op === 'addUser') S.users = userList(r);
        reply({ rid, ok: true, res: r ?? null });
      } catch (e){ reply({ rid, ok: false, err: e.message || String(e) }); }
    });
    DLG.addEventHandler(Office.EventType.DialogMessageReceived, a => rx(a.message));
    DLG.addEventHandler(Office.EventType.DialogEventReceived, () => closedFull());
  }
}
// Closing full screen asks first (1.2.1): the Exit button through the tool's own box, the dialog's X through the
// browser's "Leave site?" box. Every change is already on Clinic Work, so the question is only "did you mean to".
async function askCloseFull(){
  const msg = S.saving ? 'A change is still saving. Close full screen anyway? It finishes saving in the side pane.' : 'Close full screen? Everything you changed is already saved.';
  if (!(await ask(msg, 'Close full screen'))) return false;
  S.closingFull = true;
  S.store.close();
  return true;
}
window.addEventListener && window.addEventListener('beforeunload', e => {
  if (S.mode !== 'dialog' || S.closingFull) return;
  e.preventDefault(); e.returnValue = '';
});

// ---------- reading the workbook into the model ----------
function cfgRows(values, spec){
  if (!values || !values.length) return [];
  let hr = values.findIndex(r => r.some(v => Object.values(spec).some(re => re.test(String(v).trim())))); if (hr < 0) return [];
  const h = values[hr].map(v => String(v).trim()); const idx = {};
  for (const [k, re] of Object.entries(spec)){ const i = h.findIndex(x => re.test(x)); if (i >= 0) idx[k] = i; }
  return values.slice(hr + 1).filter(r => r.some(v => String(v).trim())).map(r => Object.fromEntries(Object.entries(idx).map(([k, i]) => [k, r[i]])));
}
const SPEC = {
  ref: { event: /^event$/i, resType: /^resource/i, sched: /schedule\s*class/i, cls: /^event\s*class/i, sl: /^service\s*line/i, elig: /eligible/i, role: /^role$/i },
  st: { type: /^slot\s*type$|^type$/i, kind: /^kind$/i, accepts: /^accepts?/i, notes: /^notes?$/i },
  prov: { name: /^nextgen|^provider$/i, label: /template\s*label|^label$/i, cred: /^cred/i, include: /^include/i, clinical: /^clinical\s*(hrs|hours)/i, admin: /^admin\s*(hrs|hours)/i },
  hist: { date: /^snapshot/i, prov: /^provider$/i, type: /^slot\s*type$/i, next: /^next/i, third: /^3na/i, open: /^open/i },
};
// Clinic Eligibility file: central Sohar's export for one clinic, unpacked with Sohar's own rules.js. Clinic Work = the clinic's edits.
function seUnpack(raw){
  if (!raw.se) return { se: null, seErr: null, work: [] };
  const pick = n => { const k = Object.keys(raw.se).find(x => x.toLowerCase() === n.toLowerCase()); return k ? raw.se[k] : null; };
  const work = SR.tableObjects(pick(SR.SE_SHEETS.work) || []);
  try { return { se: SR.clinicUnpack(raw.se), seErr: null, work }; }
  catch (e){ console.error(e); return { se: null, seErr: e.message || String(e), work }; }
}
function prepare(raw){
  const templates = [];
  for (const [name, values] of Object.entries(raw.grids || {})) templates.push(...TE.parseTemplates(name, values));
  const ap = raw.appt ? TE.parseAppts(raw.appt.values) : null;
  if (ap && raw.appt) ap.sheet = raw.appt.sheet;
  const se = seUnpack(raw);
  return {
    se: se.se, seErr: se.seErr, work: se.work,
    names: raw.names || [], hidden: raw.hidden || [], grids: raw.grids || {}, templates, ap,
    ref: cfgRows(raw.cfg.ref, SPEC.ref), refExists: !!raw.cfg.ref,
    st: cfgRows(raw.cfg.st, SPEC.st), stExists: !!raw.cfg.st,
    prov: cfgRows(raw.cfg.prov, SPEC.prov).map(p => ({ name: String(p.name || '').trim(), label: String(p.label || '').trim(), cred: String(p.cred || '').trim(), include: p.include, clinical: p.clinical === '' || p.clinical == null ? null : +p.clinical, admin: p.admin === '' || p.admin == null ? null : +p.admin })), provExists: !!raw.cfg.prov,
    // template exceptions (time off, call-outs, admin time, closures): every row, removed ones too, so a save keeps them
    exAll: TX.parse(raw.cfg.ex, { keepRemoved: true }), exExists: !!raw.cfg.ex,
    coRows: raw.cfg.co || [], wlRows: raw.cfg.wl || [], rgRows: raw.cfg.rg || [],
    eskStatus: raw.cfg.eskst ? TC.readEskStatus(raw.cfg.eskst) : null,
    payerRules: raw.cfg.pcr ? PayerRules.read(raw.cfg.pcr) : null,
    hist: cfgRows(raw.cfg.hist, SPEC.hist).map(h => ({ date: TE.parseDate(h.date), prov: String(h.prov || ''), type: String(h.type || ''), next: h.next === '' ? null : +h.next, third: h.third === '' ? null : +h.third, open: +h.open || 0 })),
  };
}
const activeEx = () => ((S.data && S.data.exAll) || []).filter(e => e.status !== 'Removed');
const stRows = () => S.data.st.length ? S.data.st : TE.DEFAULT_SLOT_TYPES.map(r => ({ type: r[0], kind: r[1], accepts: r[2] }));
function asOfSerial(){ const o = TE.parseDate(S.opts.asOf); if (o != null) return o; const r = S.data && S.data.ap && S.data.ap.runAt; return r != null ? Math.floor(r) : TE.todaySerial(); }
// cadence and recall settings, with the defaults from the spec
function copts(){
  const o = S.opts, tm = (v, d) => { const x = TE.parseTime(v); return x == null ? d : x; };
  return { releaseHours: +o.releaseHours || 24, convDays: +o.convDays || 90, lapsedDays: +o.lapsedDays || 60, overdueMult: +o.overdueMult || 1.5, tmsCount: +o.tmsCount || 30,
    maintDays: +o.maintDays || 180, matchDays: +o.matchDays || 10, dayStart: tm(o.dayStart, 480), dayEnd: tm(o.dayEnd, 1080) };
}
function run(){
  const d = S.data; if (!d || !d.ap || d.ap.error){ S.R = null; S.C = null; return; }
  const f = S.f; const P = s => TE.parseDate(s); const co = copts();
  S.R = TE.analyze({
    templates: d.templates.map(t => Object.assign({}, t)), appts: d.ap.rows, ref: d.ref, slotTypes: stRows(), providers: d.prov, exceptions: activeEx(),
    opts: { asOf: asOfSerial(), from: P(f.from), to: P(f.to), lateHours: +S.opts.lateHours || 24, provs: f.prov ? new Set([f.prov]) : null, locs: f.loc ? new Set([f.loc]) : null, sls: f.sl ? new Set([f.sl]) : null,
      releaseHours: co.releaseHours, dayStart: co.dayStart, dayEnd: co.dayEnd },
  });
  runCadence(co);
  runPayerRules();
  S.Rall = null; ptoRun(); runPlanning(); S.EXV = null;
}
// ESK visits against the Payer Credential Rules sheet (needs the sheet and a payer column on the report)
function runPayerRules(){
  const d = S.data, R = S.R, pr = d.payerRules; S.P = null;
  if (!pr || pr.error || !pr.rules.length || !d.ap.has.payer) return;
  const one = x => x ? new Set([x]) : null;
  S.P = TC.eskCredentials(d.ap.rows, d.ref, pr.rules, PayerRules, n => PayerRules.credOf(credOf(n)), new Set(R.people), { asOf: R.asOf, from: R.from, to: R.to, provs: one(S.f.prov), locs: one(S.f.loc) });
}
// patient-level views need a patient column; everything else works without one
function runCadence(co){
  const d = S.data, R = S.R; S.C = null; S.Cerr = null;
  if (!d.ap.has.pt && !d.ap.has.mrn) return;
  try {
    const one = x => x ? new Set([x]) : null;
    const o = Object.assign({}, co, { asOf: R.asOf, from: R.from, to: R.to, provs: one(S.f.prov), sls: one(S.f.sl), locs: one(S.f.loc) });
    const v = TC.visits(d.ap.rows, d.ref, o, new Set(R.people));
    const cad = TC.cadence(v.list, o);
    const esk = d.eskStatus && !d.eskStatus.error ? d.eskStatus : null;
    const rc = TC.recall(v.list, o, cad, esk);
    const now = d.ap.runAt != null && !S.opts.asOf ? d.ap.runAt : R.asOf + co.dayStart / 1440;   // report run time, else the start of the as-of day
    S.C = { o, v, cad, rc, now, esk, fun: TC.funnel(v.list, R, o), flex: TC.flexUsage(R, v.list, o), rel: TC.releaseList(R, o, now), matches: TC.slotMatches(rc, R, v.list, o, now) };
  } catch (e){ console.error(e); S.Cerr = e.message || String(e); }
}
// the clinic's view at this moment (fresh re-verify days, passed visits drop out); Clinic Work overrides ticks and notes
function runSE(){
  S.E = null; S.Eerr = null; if (!S.SE) return;
  try { S.E = SR.clinicDerive(S.SE, S.data.work, new Date()); } catch (e){ console.error(e); S.Eerr = e.message || String(e); }
  if (!S.E) return;
  // 1.2.0: visits the rotation has not priced get an estimate from the file's own fee tables (pricing.js, Sohar's fees.js)
  if (S.priceFor !== S.SE){ S.priceFor = S.SE; S.priceOf = typeof CTTPricing !== 'undefined' && typeof SoharFees !== 'undefined' ? CTTPricing.pricer(S.SE, { SR, SF: SoharFees, SC }) : null; }
  const day = SR.clinicDay ? SR.clinicDay(S.E, { priceOf: S.priceOf || undefined }) : [];
  S.dayByAppt = new Map((S.E.appts || []).map((a, i) => [a, day[i]]));
  seDayQueue(day);
}
// Clinic Day (1.2.0): the visible sheet is a view of the hidden tables and Clinic Work, rewritten here after each change.
// Only the pane writes it (full screen relays its changes to the pane), and only when the file has it: the file's
// structure may be locked, so no sheet is ever made here.
let dayT = null, dayLast = '';
function seDayQueue(day){
  if (!S.store || !S.store.live || S.mode === 'dialog' || !SR.SE2_SHEETS) return;
  const name = SR.SE2_SHEETS.day;
  if (!(S.data.names || []).some(n => n.toLowerCase() === name.toLowerCase())) return;
  const aoa = [SR.CLINIC_DAY_COLS].concat(day.map(r => SR.CLINIC_DAY_COLS.map(c => r[c])));
  const sig = JSON.stringify(aoa); if (sig === dayLast) return;
  clearTimeout(dayT);
  dayT = setTimeout(() => {
    const p = workQ.then(() => S.store.writeSheet(name, aoa, { keepFormat: true, inPlace: true, text: true, table: 'tblClinicDay' }));
    workQ = p.catch(() => {});
    p.then(() => { dayLast = sig; }, e => console.warn('Clinic Day not written', e));
  }, S.dayDelay == null ? 1200 : S.dayDelay);
}
// the loading screen on first open: each step ticks as its read finishes (OfficeStore.load), then the templates are measured
const BOOT = ['Connecting to the workbook', 'Looking for template grids', 'Reading Slot Types, Ref and Providers', 'Reading the appointment list', 'Measuring the templates'];
const plural = (n, w) => `${num(n)} ${w}${n === 1 ? '' : 's'}`;
function bootStep(i, o){
  const B = S.boot || (S.boot = { i: 0, m: [] });
  B.m[i] = i === 0 ? plural(o.tabs, 'tab') : i === 1 ? `${plural(o.scanned, 'tab')} scanned` : i === 2 ? (o.lookups.length ? o.lookups.join(', ') : 'None yet, using built-in slot types')
    : o.appt ? `${plural(o.appt.rows, 'row')} on ${o.appt.sheet}` : o.se ? 'Clinic Eligibility file' : 'No Appointment List tab yet';
  B.i = i + 1; render();
}
function bootDone(){
  const B = S.boot || (S.boot = { i: 0, m: [] });
  B.m[4] = S.R ? `${plural(S.R.tByProv.size, 'template')} · ${plural(S.data.ap.rows.length, 'visit')}` : S.SE ? 'Clinic eligibility ready' : 'Nothing to measure yet'; B.i = 5;
}
function bootHTML(){
  const B = S.boot || { i: 0, m: [] }, steps = S.mode === 'dialog' ? ['Getting the workbook from the task pane'] : BOOT;
  return `<div class="boot" role="status" aria-live="polite"><div class="bootin"><div class="spinner" aria-hidden="true"></div><h1>Clinic Template Tool</h1><p class="muted">Reading the workbook.</p>
    <ol class="steps">${steps.map((t, i) => `<li class="step ${B.i > i ? 'done' : B.i === i ? 'now' : 'next'}"><span class="k">${B.i > i ? '✓' : ''}</span><span><span class="t">${t}</span><span class="m">${esc(B.m[i] || '')}</span></span></li>`).join('')}</ol></div></div>`;
}
// "Enter your name": this workbook's list only, the people who've used this computer here first, nobody picked
function pickHTML(){
  const L = pickOrder(S.users, S.mode === 'dialog' ? [] : whoRead().used), cancel = S.picking && S.name;
  return `<div class="boot who"><div class="bootin"><div class="whohero"><h1>Enter your name</h1>
    <p class="muted">${L.length ? 'Pick yours below, or add it if you’re new.' : 'Nobody has added their name to this workbook yet. Add yours to start.'}</p></div>
    ${L.length ? `<div class="wholist" role="group" aria-label="People on this workbook">${L.map(u => `<button class="btn whob" data-act="pickUser" data-v="${esc(u.name)}">${esc(u.name)}${u.here ? '<span class="tag">On this computer</span>' : ''}</button>`).join('')}</div>` : ''}
    <details class="whonew"${L.length ? '' : ' open'}><summary>${L.length ? 'I’m not on the list' : 'Add your name'}</summary>
      <label class="fld">Your name<input id="whoNew" autocomplete="off" spellcheck="false" maxlength="30"><span class="small muted">Usually your first name. Add a last initial if someone here shares it.</span></label>
      <div class="row"><button class="btn primary" data-act="addUser">Add me and start</button></div></details>
    ${cancel ? `<div class="row" style="margin-top:12px"><button class="btn sm" data-act="pickCancel">Stay as ${esc(S.name)}</button></div>` : ''}</div></div>`;
}
async function addUser(){
  const n = cleanName($('#whoNew') && $('#whoNew').value); if (!n){ toast('warn', 'Type your name first.'); return; }
  const had = S.users.find(u => userKey(u.name) === userKey(n));
  if (!had){
    busy(true, 'Adding you…');
    try {
      if (S.store.addUser) S.users = userList(await S.store.addUser(n));
      else { const next = withUser(S.users, n); await S.store.setDoc(USERS_KEY, next); S.users = next; }
    } finally { busy(false); }
  }
  pickUser(had ? had.name : n);
}
function pickUser(n){ if (!n) return; setWho(n); render(); toast('ok', `Hi ${esc(n)}.`, 2500); }

async function reload(){
  const opening = !S.data;   // first read: the loading screen, not the busy overlay
  if (opening){ S.err = null; S.boot = { i: 0, m: [] }; render(); } else busy(true, 'Reading the workbook…');
  try {
    const raw = await S.store.load(opening && S.mode === 'pane' ? bootStep : undefined);
    S.data = prepare(raw);
    S.users = userList(S.store.getDoc(USERS_KEY));
    if (S.mode === 'dialog'){ if (raw.who != null) S.name = raw.who; } else loadWho();
    S.opts = Object.assign(S.opts, S.store.getDoc('ctOpts') || {});
    S.esk = S.store.getDoc('ctEsk') || null;
    S.eskAt = S.store.getDoc('ctEskAt') || null;
    const first = !S.SE && S.data.se; S.SE = S.data.se;
    run(); runSE(); S.err = null;
    if (opening) bootDone();
    if (first) S.view = 'eligibility';
    // first open of a clinic file: save the setting that opens the pane with the document every time
    if (S.SE && S.mode === 'pane' && !S.store.getDoc(AUTO_SHOW)) Promise.resolve(S.store.setDoc(AUTO_SHOW, true)).catch(() => {});
  } catch (e){ console.error(e); S.err = e.message || String(e); }
  finally { busy(false); render(); }
}

// ---------- charts ----------
const CHARTS = {};
function lineChart(id, title, pts, fmt, yMaxFixed){
  const W = 360, H = 150, L = 38, R = 10, T = 8, B = 22;
  const ys = pts.map(p => p.y).filter(y => y != null);
  if (pts.length < 2 || !ys.length) return `<div class="chart"><div class="ttl">${esc(title)}</div><div class="small muted">Not enough weeks yet.</div></div>`;
  const yMax = yMaxFixed != null ? yMaxFixed : Math.max(...ys) * 1.1 || 1;
  const x = i => L + (W - L - R) * i / (pts.length - 1), y = v => T + (H - T - B) * (1 - v / yMax);
  let d = '', pen = false; pts.forEach((p, i) => { if (p.y == null){ pen = false; return; } d += (pen ? 'L' : 'M') + x(i).toFixed(1) + ' ' + y(p.y).toFixed(1); pen = true; });
  const grid = [0, .5, 1].map(f => `<line x1="${L}" x2="${W - R}" y1="${y(yMax * f)}" y2="${y(yMax * f)}" stroke="var(--line)" stroke-width="1"/><text x="${L - 6}" y="${y(yMax * f) + 4}" text-anchor="end" font-size="10" fill="var(--muted)">${esc(fmt(yMax * f))}</text>`).join('');
  CHARTS[id] = { pts, fmt, x: pts.map((p, i) => x(i)), y: pts.map(p => p.y == null ? null : y(p.y)), W, H, T, B };
  return `<div class="chart"><div class="ttl">${esc(title)}</div><svg viewBox="0 0 ${W} ${H}" data-chart="${id}" role="img" aria-label="${esc(title)} by week">${grid}
    <path d="${d}" fill="none" stroke="var(--s1)" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>
    <line class="xh" x1="0" x2="0" y1="${T}" y2="${H - B}" stroke="var(--muted)" stroke-width="1" opacity="0"/><circle class="dotp" r="4.5" fill="var(--s1)" stroke="var(--surface)" stroke-width="2" opacity="0"/>
    <text x="${L}" y="${H - 6}" font-size="10" fill="var(--muted)">${esc(pts[0].x)}</text><text x="${W - R}" y="${H - 6}" font-size="10" text-anchor="end" fill="var(--muted)">${esc(pts[pts.length - 1].x)}</text>
    <rect x="${L}" y="${T}" width="${W - L - R}" height="${H - T - B}" fill="transparent"/></svg></div>`;
}
document.addEventListener('mousemove', e => {
  const svg = e.target.closest && e.target.closest('svg[data-chart]'); const tip = $('#tip');
  document.querySelectorAll('svg[data-chart] .xh, svg[data-chart] .dotp').forEach(n => { if (!svg || !svg.contains(n)) n.setAttribute('opacity', 0); });
  if (!svg){ if (!e.target.closest || !e.target.closest('[data-tip]')) tip.hidden = true; else { tip.textContent = e.target.closest('[data-tip]').dataset.tip; tip.hidden = false; tip.style.left = (e.clientX + 12) + 'px'; tip.style.top = (e.clientY + 12) + 'px'; } return; }
  const c = CHARTS[svg.dataset.chart]; if (!c) return;
  const r = svg.getBoundingClientRect(); const vx = (e.clientX - r.left) * c.W / r.width;
  let best = 0; c.x.forEach((xx, i) => { if (Math.abs(xx - vx) < Math.abs(c.x[best] - vx)) best = i; });
  const p = c.pts[best]; svg.querySelector('.xh').setAttribute('x1', c.x[best]); svg.querySelector('.xh').setAttribute('x2', c.x[best]); svg.querySelector('.xh').setAttribute('opacity', .5);
  const dot = svg.querySelector('.dotp'); if (c.y[best] != null){ dot.setAttribute('cx', c.x[best]); dot.setAttribute('cy', c.y[best]); dot.setAttribute('opacity', 1); } else dot.setAttribute('opacity', 0);
  tip.innerHTML = `<b>Week of ${esc(p.x)}</b><br>${esc(p.y == null ? 'No data' : c.fmt(p.y))}${p.sub ? '<br><span class="muted">' + esc(p.sub) + '</span>' : ''}`; tip.hidden = false; tip.style.left = (e.clientX + 12) + 'px'; tip.style.top = (e.clientY + 12) + 'px';
});
const SEQ = ['var(--q1)', 'var(--q2)', 'var(--q3)', 'var(--q4)', 'var(--q5)', 'var(--q6)', 'var(--q7)'];
const seq = f => f == null ? 'transparent' : SEQ[Math.max(0, Math.min(6, Math.floor(f * 7 - 1e-9)))];
const seqInk = f => f != null && f > 0.57 ? 'var(--q-hi-ink)' : 'var(--ink)';
const barCell = (v, max, label) => `<td class="n bar-cell"><i style="width:${max ? Math.max(0, Math.min(100, 100 * v / max)) : 0}%"></i><span>${label}</span></td>`;

// ---------- views ----------
function credOf(n){ const p = (S.data.prov || []).find(x => x.name === n); return (p && p.cred) || TE.credentialOf(n); }
const target = () => +S.opts.target || 14;
function threeChip(v){ if (v == null) return '<span class="chip mute">None open</span>'; const t = target(); return `<span class="chip ${v <= t / 2 ? 'ok' : v <= t ? 'warn' : 'bad'}">${days(v)}</span>`; }

function filtersHTML(){
  const R = S.R, d = S.data; if (!R) return '';
  const locs = [...new Set(d.ap.rows.map(a => a.loc).filter(Boolean))].sort();
  const provs = R.people.slice().sort((a, b) => (R.tByProv.has(b) - R.tByProv.has(a)) || a.localeCompare(b));
  const ref = TE.buildRef(d.ref);
  const sls = [...new Set([...new Set(d.ap.rows.map(a => a.event))].map(ev => TE.classify(ref, ev).sl).flatMap(s => String(s).split(',').map(x => x.trim())).filter(x => x && x !== 'N/A'))].sort();
  const opt = (v, cur, label) => `<option value="${esc(v)}"${v === cur ? ' selected' : ''}>${esc(label || v)}</option>`;
  return `<div class="filters">
    <label>From<input type="date" data-f="from" value="${esc(S.f.from || TE.iso(R.from))}"></label>
    <label>To<input type="date" data-f="to" value="${esc(S.f.to || TE.iso(R.to))}"></label>
    <label>Location<select data-f="loc">${opt('', S.f.loc, 'All locations')}${locs.map(l => opt(l, S.f.loc)).join('')}</select></label>
    <label>Provider<select data-f="prov">${opt('', S.f.prov, 'All providers')}${provs.map(p => opt(p, S.f.prov, p + (R.tByProv.has(p) ? '' : ' (no template)'))).join('')}</select></label>
    <label>Service line<select data-f="sl">${opt('', S.f.sl, 'All service lines')}${sls.map(s => opt(s, S.f.sl)).join('')}</select></label>
    <span class="small muted" style="padding-bottom:6px">As of ${esc(TE.mdy(R.asOf))}${S.data.ap.runAt != null && !S.opts.asOf ? ' (report run time)' : ''}. Weeks run Sun–Sat.</span>
  </div>`;
}

function insights(R){
  const out = [];
  const typeRows = R.byType.filter(t => t.supply >= 40);
  for (const t of typeRows.filter(t => t.fit != null && t.fit < 0.5 && t.kept >= 20).sort((a, b) => a.fit - b.fit).slice(0, 2)){
    const mix = Object.entries(R.offMix[t.key] || {}).sort((a, b) => b[1] - a[1])[0];
    out.push(`<b>${esc(t.key)}</b> slots: only ${pct(t.fit)} of kept visits were the intended type${mix ? `; most often used for <b>${esc(mix[0])}</b> (${num(mix[1])})` : ''}. Either the slot type or the booking rules need a look.`);
  }
  for (const t of typeRows.filter(t => t.fill != null && t.fill < 0.25).sort((a, b) => a.fill - b.fill).slice(0, 2)) out.push(`<b>${esc(t.key)}</b> slots are rarely used: ${pct(t.fill)} filled across ${num(t.supply)} slots. Candidates to convert.`);
  const hours = R.byHour.filter(h => typeof h.key === 'number' && h.aKept + h.aNS >= 40 && h.nsRate != null).sort((a, b) => b.nsRate - a.nsRate);
  if (hours[0] && R.total.nsRate != null && hours[0].nsRate > R.total.nsRate * 1.4) out.push(`No-shows peak at <b>${TE.hourLabel(hours[0].key)}</b> (${pct(hours[0].nsRate, 1)} vs ${pct(R.total.nsRate, 1)} overall).`);
  const dw = R.byDow.filter(x => x.supply >= 40 && x.fill != null).sort((a, b) => a.fill - b.fill);
  if (dw.length > 1 && dw[dw.length - 1].fill - dw[0].fill > 0.1) out.push(`<b>${esc(dw[0].key)}</b> fills least (${pct(dw[0].fill)}); <b>${esc(dw[dw.length - 1].key)}</b> fills most (${pct(dw[dw.length - 1].fill)}).`);
  const imp = R.byProv.filter(p => p.inBlocked + p.offTemplate + p.dbl > 0).sort((a, b) => (b.inBlocked + b.offTemplate + b.dbl) - (a.inBlocked + a.offTemplate + a.dbl))[0];
  if (imp) out.push(`<b>${esc(imp.key)}</b> has the most visits outside clinical template time: ${num(imp.inBlocked)} in admin/lunch/meeting, ${num(imp.offTemplate)} outside template hours or days,${num(imp.dbl)} double-booked (${num(imp.overMin / 60)} h).`);
  const slow = R.threeNa.filter(x => x.prov !== 'All providers' && x.third != null && x.third > target()).sort((a, b) => b.third - a.third).slice(0, 3);
  if (slow.length) out.push(`3NA over the ${target()}-day target: ${slow.map(x => `${esc(x.type)} with ${esc(x.prov.split(',')[0])} (${days(x.third)})`).join('; ')}.`);
  if (!R.hasLate) out.push(`Late cancels can’t be measured yet: the report has no cancel time. Add <b>Last Modified</b> date and time (a cancelled visit’s last change is the cancel; and <b>Created Date</b> for lead time and 3NA history) to the NextGen report.`);
  return out;
}
function provTable(R){
  const rows = R.byProv.filter(p => p.supply || p.aAll).sort((a, b) => (R.tByProv.has(b.key) - R.tByProv.has(a.key)) || b.supply - a.supply || b.aAll - a.aAll);
  return `<div class="tw"><table><thead><tr><th>Provider</th><th>Cred</th><th class="n">Clinical slots</th><th class="n">Filled</th><th class="n">Kept use</th><th class="n">Template fit</th><th class="n">Open</th><th class="n">To admin</th><th class="n">PTO</th><th class="n">Visits</th><th class="n">No-show</th><th class="n">Cancel</th><th class="n">Late cx</th><th class="n">Outside template</th></tr></thead><tbody>
  ${rows.map(p => `<tr><td>${esc(p.key)}${R.tByProv.has(p.key) ? '' : ' <span class="chip mute">No template</span>'}</td><td>${esc(credOf(p.key))}</td><td class="n">${p.supply ? num(p.supply) : '—'}</td>${p.supply ? barCell(p.fill, 1, pct(p.fill)) : '<td class="n">—</td>'}<td class="n">${pct(p.util)}</td><td class="n">${pct(p.fit)}</td><td class="n">${p.supply ? num(p.open) : '—'}</td><td class="n">${p.supply ? num(p.admin) : '—'}</td><td class="n">${p.supply ? num(p.pto) : '—'}</td><td class="n">${num(p.aAll)}</td><td class="n">${pct(p.nsRate, 1)}</td><td class="n">${pct(p.cxRate, 1)}</td><td class="n">${R.hasLate ? pct(p.lcRate, 1) : '—'}</td><td class="n">${num(p.inBlocked + p.offTemplate)}</td></tr>`).join('')}
  </tbody></table></div>`;
}
function vOverview(){
  const R = S.R, t = R.total;
  const k = (l, v, s) => `<div class="kpi"><div class="l">${l}</div><div class="v">${v}</div><div class="s">${s}</div></div>`;
  const any = R.threeNa.filter(x => x.prov === 'All providers' && x.third != null).sort((a, b) => b.third - a.third)[0];
  return `<div class="kpis">
    ${k('Clinical template slots', num(t.supply), `${TE.mdy(R.from)} – ${TE.mdy(R.to)}`)}
    ${k('Filled', pct(t.fill), 'slots with a kept or no-show visit')}
    ${k('Template fit', pct(t.fit), 'kept visits that matched the slot type')}
    ${k('No-show rate', pct(t.nsRate, 1), `${num(t.aNS)} of ${num(t.aKept + t.aNS)} visits`)}
    ${k('Cancel rate', pct(t.cxRate, 1), 'all cancels, incl. reschedules')}
    ${k('Late cancel rate', R.hasLate ? pct(t.lcRate, 1) : '—', R.hasLate ? `within ${S.opts.lateHours} h of the visit` : 'needs Last Modified on the report')}
    ${k('Booked ahead', pct(t.futFill), 'of template slots after the as-of date')}
    ${k('Longest 3NA', any ? days(any.third) : '—', any ? esc(any.type) + ', all providers' : 'no open slots found')}
    ${k('Visits outside template', num(t.inBlocked + t.offTemplate), `${num(t.dbl)} double-booked`)}
  </div>
  <div class="card"><h2>What stands out</h2><ul class="ins">${insights(R).map(x => `<li>${x}</li>`).join('') || '<li class="muted">Nothing unusual in this range.</li>'}</ul></div>
  <div class="card"><h2>By provider</h2>${provTable(R)}<div class="small muted" style="margin-top:6px">Filled and template fit use past template slots only. Visit rates count every visit booked on the provider, with or without a template.</div></div>`;
}
function vTemplates(){
  const R = S.R; const st = TE.buildSlotTypes(stRows());
  const rows = R.byType.filter(t => t.supply || t.futSupply).sort((a, b) => b.supply - a.supply);
  const maxS = Math.max(1, ...rows.map(r => r.supply));
  const mixOf = k => { const e = Object.entries(R.offMix[k] || {}).sort((a, b) => b[1] - a[1]).slice(0, 2); return e.map(x => `${esc(x[0])} (${x[1]})`).join(', '); };
  const heatM = S.heatMetric; const metricOf = c => c ? ({ fill: c.fill, util: c.util, ns: c.nsRate, cx: c.cxRate, kept: c.aKept }[heatM]) : null;
  const H = new Map(R.heat.map(h => [h.key, h])); const hours = [...new Set(R.heat.filter(h => h.supply || h.futSupply).map(h => +String(h.key).split('|')[1]))].sort((a, b) => a - b);
  const vals = R.heat.map(metricOf).filter(v => v != null); const maxV = heatM === 'kept' ? Math.max(1, ...vals) : (heatM === 'ns' || heatM === 'cx' ? Math.max(0.01, ...vals) : 1);
  const fmtV = v => v == null ? '' : heatM === 'kept' ? num(v) : pct(v, heatM === 'ns' ? 1 : 0);
  const heat = `<div class="tw"><table class="heat"><thead><tr><th></th>${hours.map(h => `<th class="n">${TE.hourLabel(h)}</th>`).join('')}</tr></thead><tbody>${[1, 2, 3, 4, 5].map(d => `<tr><td>${TE.DAYS[d].slice(0, 3)}</td>${hours.map(h => { const c = H.get(d + '|' + h); const v = metricOf(c); const f = v == null ? null : v / maxV; return `<td class="h" style="background:${seq(f)};color:${seqInk(f)}" data-tip="${esc(`${TE.DAYS[d]} ${TE.hourLabel(h)}: ${c ? `${num(c.supply)} slots, ${pct(c.fill)} filled, ${num(c.aKept)} kept, no-show ${pct(c.nsRate, 1)}` : 'no slots'}`)}">${fmtV(v)}</td>`; }).join('')}</tr>`).join('')}</tbody></table></div>
    <div class="legend">Low <i style="background:linear-gradient(90deg,var(--q1),var(--q4),var(--q7))"></i> High${heatM === 'ns' || heatM === 'cx' ? ` (scale tops out at ${pct(maxV, 1)})` : ''}</div>`;
  const tplRows = S.data.templates.map(t => ({ t, prov: (R.templates.find(x => x.sheet === t.sheet && x.anchor[0] === t.anchor[0] && x.anchor[1] === t.anchor[1]) || {}).provider }));
  const wk = t => { let c = 0, b = 0; t.slots.forEach(s => { TE.slotTypeOf(st, s.type).kind === 'clinical' ? c++ : b++; }); return { c, b }; };
  return `<div class="card"><h2>Slot types</h2><div class="tw"><table><thead><tr><th>Slot type</th><th class="n">Slots</th><th class="n">Filled</th><th class="n">Template fit</th><th class="n">Kept as intended</th><th class="n">Kept, other visit</th><th class="n">Release bookings</th><th class="n">No-show</th><th class="n">Open</th><th class="n">To admin</th><th class="n">Booked ahead</th><th>Most common other visits</th></tr></thead><tbody>
    ${rows.map(r => `<tr><td>${esc(r.key)}${st.get(String(r.key).toLowerCase()) ? '' : ' <span class="chip warn" data-tip="Not on the Slot Types tab; using a guess">?</span>'}</td>${barCell(r.supply, maxS, num(r.supply))}<td class="n">${pct(r.fill)}</td><td class="n">${pct(r.fit)}</td><td class="n">${num(r.keptFit)}</td><td class="n">${num(r.keptOff)}</td><td class="n">${num(r.keptRel)}</td><td class="n">${num(r.ns)}</td><td class="n">${num(r.open)}</td><td class="n">${num(r.admin)}</td><td class="n">${pct(r.futFill)}</td><td class="small">${mixOf(r.key)}</td></tr>`).join('')}
    </tbody></table></div><div class="small muted" style="margin-top:6px">Template fit uses the Accepts column on the Slot Types tab. A release booking (made under ${copts().releaseHours} business hours before the visit) may take any slot, so it doesn’t count against fit. "To admin" = a clinical slot taken by an admin or meeting event in NextGen. PTO slots are left out of the slot counts.</div></div>
  ${flexCard()}
  <div class="card"><h2>Day of week × time of day <span class="sp"></span><select data-act="heatMetric">${[['fill', 'Filled %'], ['util', 'Kept use %'], ['ns', 'No-show %'], ['cx', 'Cancel %'], ['kept', 'Kept visits']].map(([v, l]) => `<option value="${v}"${v === heatM ? ' selected' : ''}>${l}</option>`).join('')}</select></h2>${heat}</div>
  <div class="cols"><div class="card"><h2>Morning vs afternoon</h2><table><thead><tr><th></th><th class="n">Slots</th><th class="n">Filled</th><th class="n">Fit</th><th class="n">No-show</th><th class="n">Cancel</th></tr></thead><tbody>${R.byPart.filter(p => p.key !== 'No time').map(p => `<tr><td>${p.key}</td><td class="n">${num(p.supply)}</td><td class="n">${pct(p.fill)}</td><td class="n">${pct(p.fit)}</td><td class="n">${pct(p.nsRate, 1)}</td><td class="n">${pct(p.cxRate, 1)}</td></tr>`).join('')}</tbody></table></div>
  <div class="card"><h2>Templates in this workbook</h2><div class="tw"><table><thead><tr><th>Tab</th><th>Label</th><th>Linked provider</th><th>Location</th><th>Applies from</th><th class="n">Clinical / wk</th><th class="n">Blocked / wk</th></tr></thead><tbody>${tplRows.map(({ t, prov }) => { const w = wk(t); return `<tr><td>${esc(t.sheet)}</td><td>${esc(t.label)}</td><td>${prov ? esc(prov) : '<span class="chip bad">Not linked</span>'}</td><td>${esc(t.location)}</td><td>${t.effFrom != null ? TE.mdy(t.effFrom) : '<span class="muted">All dates</span>'}</td><td class="n">${w.c}</td><td class="n">${w.b}</td></tr>`; }).join('') || '<tr><td colspan="7" class="muted">No template grids found. Use Setup → New template tab.</td></tr>'}</tbody></table></div>
  <div class="small muted" style="margin-top:6px">A template with no Effective From date applies to every date. Add one when a provider’s template changes, and keep the old tab so earlier weeks are measured against the template that was in place.</div></div></div>`;
}
function vAccess(){
  const R = S.R;
  const all = R.threeNa.filter(x => x.prov === 'All providers'); const per = R.threeNa.filter(x => x.prov !== 'All providers');
  const tbl = rows => `<table><thead><tr><th>Provider</th><th>Slot type</th><th class="n">Next available</th><th class="n">3NA</th><th class="n">Open slots ahead</th><th>Third open slot</th></tr></thead><tbody>${rows.map(x => `<tr><td>${esc(x.prov)}</td><td>${esc(x.type)}</td><td class="n">${days(x.next)}</td><td class="n">${threeChip(x.third)}</td><td class="n">${num(x.open)}</td><td>${x.thirdDate != null ? TE.mdy(x.thirdDate) : x.full ? '<span class="muted">Fully booked to end of report</span>' : ''}</td></tr>`).join('')}</tbody></table>`;
  const fut = R.byWeek.filter(w => w.futSupply).slice(0, 12);
  // 3NA trend: saved snapshots, or rebuilt weekly when the report has created dates
  const types = [...new Set([...(S.data.hist || []).map(h => h.type), ...((R.threeNaHist || []).map(h => h.type))])].sort();
  const tt = S.trendType && types.includes(S.trendType) ? S.trendType : (types.includes('Any clinical slot') ? 'Any clinical slot' : types[0]);
  let trend = '';
  if (R.threeNaHist && tt){ const pts = R.threeNaHist.filter(h => h.type === tt).map(h => ({ x: TE.mdy(h.week), y: h.third })); trend = lineChart('t3na', `3NA, ${tt} (rebuilt from created dates)`, pts, v => Math.round(v) + ' d'); }
  else if (tt){ const byD = new Map(); (S.data.hist || []).filter(h => h.type === tt && h.prov === 'All providers').forEach(h => byD.set(h.date, h.third)); const pts = [...byD.entries()].sort((a, b) => a[0] - b[0]).map(([d, v]) => ({ x: TE.mdy(d), y: v })); trend = lineChart('t3na', `3NA, ${tt} (saved snapshots)`, pts, v => Math.round(v) + ' d'); }
  const esk = (S.esk ? eskCard() : '') + payerCard();
  return `<div class="card"><h2>Third next available (3NA)<span class="sp"></span><button class="btn sm" data-act="snapshot">Save 3NA snapshot</button></h2>
    <div class="small muted">Calendar days from ${TE.mdy(R.asOf)} to the third open template slot of each type. Open = no Kept, Expected or No Show visit on the report, and no PTO or admin booked. Target: ${target()} days (change in Setup).</div>
    <h3>All providers</h3><div class="tw">${tbl(all)}</div><h3>By provider</h3><div class="tw">${tbl(per)}</div>
    <div class="small muted" style="margin-top:6px">Each slot counts once. A visit that needs two slots in a row (for example a 60-minute consult) may wait longer than this shows.</div></div>
  <div class="cols"><div class="card"><h2>Booked ahead by week</h2><table><thead><tr><th>Week of</th><th class="n">Template slots</th><th class="n">Booked</th><th class="n">Booked %</th></tr></thead><tbody>${fut.map(w => `<tr><td>${TE.mdy(w.key)}</td><td class="n">${num(w.futSupply)}</td><td class="n">${num(w.futBooked)}</td>${barCell(w.futFill, 1, pct(w.futFill))}</tr>`).join('') || '<tr><td colspan="4" class="muted">No future weeks on the report.</td></tr>'}</tbody></table></div>
  <div class="card"><h2>3NA over time<span class="sp"></span>${types.length ? `<select data-act="trendType">${types.map(t => `<option${t === tt ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select>` : ''}</h2>${trend || `<div class="small muted">${R.hasBooked ? '' : 'Save a snapshot each week (it’s stored on the TA 3NA History tab), or add Created Date to the NextGen report so the tool can rebuild past weeks.'}</div>`}</div></div>${esk}`;
}
function eskCard(){
  const m = S.esk, R = S.R; const st = TE.buildSlotTypes(stRows());
  const eskSlots = prov => { const list = R.tByProv.get(prov) || []; const t = list[list.length - 1]; if (!t) return null; return t.slots.filter(s => { const x = TE.slotTypeOf(st, s.type); return !x.any && TE.accepts(x, { cls: 'EFU', event: 'Esketamine Follow Up', sl: 'ESK' }); }).length; };   // dedicated ESK slots; Open Schedule would overstate it
  const rows = (m.providers || []).map(p => { const nm = TE.matchProvider(String(p.Provider || ''), R.people) || String(p.Provider || ''); return { p, nm, ours: eskSlots(nm) }; });
  return `<div class="card"><h2>${esc(m.modality || 'ESK')} access model <span class="chip mute">${esc(m.clinic || '')} · ${esc(String(m.generated || '').slice(0, 10))}</span></h2>
    <div class="tw"><table><thead><tr><th>Provider (tracker)</th><th>Matched to</th><th>Cred</th><th class="n">Patients</th><th class="n">Need / wk</th><th class="n">Tracker template slots / wk</th><th class="n">ESK slots / wk in this template</th><th class="n">Booked / wk</th></tr></thead><tbody>
    ${rows.map(({ p, nm, ours }) => `<tr><td>${esc(p.Provider)}</td><td>${esc(nm)}</td><td>${esc(p.Credential)}</td><td class="n">${num(+p.Patients)}</td><td class="n">${esc(p['Need per week'])}</td><td class="n">${esc(p['Template slots per week'])}</td><td class="n">${ours == null ? '—' : ours}</td><td class="n">${esc(p['Booked per week'])}</td></tr>`).join('')}
    </tbody></table></div><div class="small muted" style="margin-top:6px">From the ESK Tracker’s Access export. Need per week is the panel’s expected visits; compare it with the slots this template workbook gives ESK.</div></div>`;
}
// ---------- cadence, funnel, recall ----------
const ROLE_LABEL = { consult: 'Consult', start: 'Start', treatment: 'Treatment', followup: 'Follow-up', admin: 'Admin' };
const STATE = { overdue: ['warn', 'Overdue'], lapsed: ['bad', 'Lapsed'], unaccounted: ['bad', 'Unaccounted'], maintenance: ['warn', 'Maintenance due'], active: ['ok', 'Booked'], current: ['mute', 'Not due'], completed: ['mute', 'Completed'], paused: ['mute', 'Paused'], discontinued: ['mute', 'Discontinued'] };
const stateChip = s => `<span class="chip ${(STATE[s] || ['mute'])[0]}">${esc((STATE[s] || [0, s])[1])}</span>`;
const code = c => c ? esc(c) : '<span class="muted" data-tip="Pat Name isn’t in “Last, First” form, so no LASFIR code">(check name)</span>';
const gapD = x => x == null ? '—' : Math.round(x) + ' d';
function needPatients(){
  if (S.Cerr) return `<div class="card"><div class="msg bad">Couldn’t work out cadence: ${esc(S.Cerr)}</div></div>`;
  return `<div class="card"><h2>Needs a patient column</h2><div class="msg info">Cadence, funnel and recall follow each patient from visit to visit. Add <b>Pat Name</b> (and <b>Md Rc</b>, so two patients with the same name stay apart) to the NextGen report, then import it again. The tool shows and writes LASFIR codes only.</div></div>`;
}
function vCadence(){
  const C = S.C; if (!C) return needPatients();
  const rows = C.cad.rows.filter(r => r.patients); const H = C.cad.hist;
  const hc = (n, tot) => { const f = tot ? n / tot : null; return `<td class="h" style="background:${seq(n ? f : null)};color:${seqInk(f)}" data-tip="${esc(`${n} of ${tot} returns`)}">${tot && n ? pct(f) : ''}</td>`; };
  const pts = C.cad.patients;
  return `<div class="card"><h2>How often patients come back</h2>
    <div class="tw"><table class="heat"><thead><tr><th>Provider</th><th>Service line</th><th class="n">Patients</th><th class="n">Kept visits</th><th class="n">Visits / patient</th><th class="n">Returning</th><th class="n">Mean gap</th><th class="n">Median gap</th><th class="n">Usual return</th><th class="n">No-show</th><th class="n">Tele</th>${H.map(h => `<th class="n">${esc(h)}</th>`).join('')}</tr></thead><tbody>
    ${rows.map(r => `<tr${r.prov === 'All providers' ? ' class="tot"' : ''}><td>${esc(r.prov)}</td><td>${esc(r.bucket)}</td><td class="n">${num(r.patients)}</td><td class="n">${num(r.kept)}</td><td class="n">${r.perPt == null ? '—' : r.perPt.toFixed(1)}</td><td class="n">${num(r.returning)}</td><td class="n">${gapD(r.mean)}</td><td class="n">${gapD(r.median)}</td><td class="n">${r.modeWk == null ? '—' : `${r.modeWk === 1 ? '≤1' : r.modeWk} wk <span class="muted">(${pct(r.modeShare)})</span>`}</td><td class="n">${pct(r.nsRate, 1)}</td><td class="n">${pct(r.telePct)}</td>${r.hist.map(n => hc(n, r.n)).join('')}</tr>`).join('') || '<tr><td colspan="19" class="muted">No kept visits in this range.</td></tr>'}
    </tbody></table></div>
    <div class="small muted" style="margin-top:6px">Kept visits only; same-day bookings count once. Gaps are days between a patient’s kept visits in the same service line, credited to the provider they last saw in it (TMS and ESK treatments on chairs count toward that provider). Usual return is the most common gap in whole weeks, with the share of gaps that fall in it. Consults start a chain but aren’t part of it (see Funnel). No-show rate = no-shows ÷ (kept + no-shows).</div></div>
  <div class="card"><h2>By patient <span class="chip mute">${num(pts.length)}</span></h2>
    <div class="tw" style="max-height:480px"><table><thead><tr><th>Patient</th><th>Provider</th><th>Service line</th><th class="n">Kept</th><th>First seen</th><th>Last seen</th><th class="n">Mean gap</th><th class="n">Last gap</th><th>Modality</th></tr></thead><tbody>
    ${pts.slice(0, 400).map(p => `<tr><td>${code(p.code)}</td><td>${esc(p.prov)}</td><td>${esc(p.bucket)}</td><td class="n">${num(p.kept)}</td><td>${TE.mdy(p.first)}</td><td>${TE.mdy(p.last)}</td><td class="n">${gapD(p.meanGap)}</td><td class="n">${gapD(p.lastGap)}</td><td class="small">${p.telePct == null ? '' : `Tele ${pct(p.telePct)} / In person ${pct(1 - p.telePct)}`}</td></tr>`).join('')}
    </tbody></table></div>${pts.length > 400 ? `<div class="small muted">Showing 400 of ${num(pts.length)}. Write patient tabs for the full list.</div>` : ''}</div>`;
}
function vFunnel(){
  const C = S.C; if (!C) return needPatients();
  const rows = C.fun; const co = C.o;
  const flag = r => r.flag === 'over' ? '<span class="chip warn">More than needed</span>' : r.flag === 'under' ? '<span class="chip bad">Short</span>' : r.flag === 'ok' ? '<span class="chip ok">About right</span>' : '';
  const h = x => x == null ? '—' : x.toFixed(1);
  return `<div class="card"><h2>Consult to start</h2>
    <div class="tw"><table><thead><tr><th>Provider</th><th>Service line</th><th class="n">Consult slots</th><th class="n">Consults kept</th><th class="n">Consult fill</th><th class="n">Started</th><th class="n">Pending</th><th class="n">Conversion</th><th class="n">Median days to start</th><th class="n">Start hours offered</th><th class="n">Start hours used</th><th class="n">Start hours needed</th><th></th></tr></thead><tbody>
    ${rows.map(r => `<tr><td>${esc(r.prov)}</td><td>${esc(r.sl)}</td><td class="n">${num(r.consultSlots)}</td><td class="n">${num(r.consults)}</td><td class="n">${pct(r.consultFill)}</td><td class="n">${num(r.converted)}</td><td class="n">${num(r.pending)}</td><td class="n">${pct(r.rate)}</td><td class="n">${r.medDays == null ? '—' : days(Math.round(r.medDays))}</td><td class="n">${h(r.startHoursOffered)}</td><td class="n">${h(r.startHoursUsed)}</td><td class="n">${h(r.startHoursNeeded)}</td><td>${flag(r)}</td></tr>`).join('') || '<tr><td colspan="13" class="muted">No kept consults in this range.</td></tr>'}
    </tbody></table></div>
    <div class="small muted" style="margin-top:6px">A consult converts when the same patient has a kept start (Provider MT, ESK start and similar) in that service line within ${co.convDays} days, with any provider. Consults from the last ${co.convDays} days that haven’t started yet are pending and left out of the rate. Start hours needed = kept consults × conversion × start visit length; size start time from this, not from the consult hours offered. Slots come from this provider’s template; Open Schedule and other flex slots count toward both consults and starts.</div></div>`;
}
function flexCard(){
  const C = S.C; if (!C || !C.flex.length) return '';
  const roles = ['consult', 'start', 'treatment', 'followup'];
  return `<div class="card"><h2>Flex slots: what actually fills them</h2><div class="tw"><table><thead><tr><th>Provider</th><th>Slot type</th><th>Accepts</th><th class="n">Offered</th><th class="n">Used</th><th class="n">Use</th>${roles.map(r => `<th class="n">${ROLE_LABEL[r]}</th>`).join('')}<th class="n">Release bookings</th></tr></thead><tbody>
    ${C.flex.map(r => `<tr><td>${esc(r.prov)}</td><td>${esc(r.type)}</td><td class="small">${r.accepts.map(x => ROLE_LABEL[x]).join(', ') || 'Anything'}</td><td class="n">${num(r.offered)}</td><td class="n">${num(r.used)}</td><td class="n">${pct(r.useRate)}</td>${roles.map(x => `<td class="n">${num(r.roles[x] || 0)}</td>`).join('')}<td class="n">${num(r.release)} <span class="muted">${r.used ? '(' + pct(r.releaseShare) + ')' : ''}</span></td></tr>`).join('')}
    </tbody></table></div><div class="small muted" style="margin-top:6px">Flex = a slot type whose Accepts list takes two or more kinds of visit. If a consult/start flex pool is mostly starts, it has quietly become start overflow.</div></div>`;
}
function vRecall(){
  const C = S.C; if (!C) return needPatients();
  const counts = {}; C.rc.forEach(r => { counts[r.state] = (counts[r.state] || 0) + 1; });
  const call = C.rc.filter(r => TC.CALL.has(r.state));
  const pick = S.recallState === 'call' ? call : S.recallState ? C.rc.filter(r => r.state === S.recallState) : C.rc;
  const opt = (v, l) => `<option value="${v}"${v === S.recallState ? ' selected' : ''}>${l}</option>`;
  const eskAge = S.eskAt != null ? TE.todaySerial() - S.eskAt : null;
  const esk = S.data.eskStatus;
  const eskLine = esk && esk.error ? `<span class="chip bad">${esc(esk.error)}</span>` : esk ? `<span class="chip ${eskAge != null && eskAge > 7 ? 'warn' : 'mute'}">ESK Tracker: ${num(esk.rows.length)} patients${S.eskAt != null ? ', imported ' + TE.mdy(S.eskAt) : ''}</span>` : '<span class="chip mute">No ESK Tracker status loaded</span>';
  const t = (d, m) => `${TE.DAYS[TE.dow(d)].slice(0, 3)} ${TE.mdy(d)} ${TE.hhmm(m)}`;
  const m = C.matches;
  return `<div class="card"><h2>Recall <span class="sp"></span><select data-act="recallState">${opt('call', `Call list (${num(call.length)})`)}${opt('', `Everyone (${num(C.rc.length)})`)}${Object.keys(STATE).filter(k => counts[k]).map(k => opt(k, `${STATE[k][1]} (${num(counts[k])})`)).join('')}</select>
      <button class="btn sm primary" data-act="copyOutreach">Copy outreach list</button><label class="btn sm">Import ESK status…<input type="file" accept=".csv,.xlsx,.xls" data-act="importEskStatus" hidden></label><button class="btn sm" data-act="writePatients">Write patient tabs</button></h2>
    <div class="row" style="margin-bottom:6px">${Object.keys(STATE).filter(k => counts[k]).map(k => `<span class="small">${stateChip(k)} ${num(counts[k])}</span>`).join('')}${eskLine}</div>
    <div class="tw" style="max-height:520px"><table><thead><tr><th>Patient</th><th>Provider</th><th>Service line</th><th>Clinic</th><th>Last seen</th><th class="n">Days since</th><th class="n">Usual interval</th><th>State</th><th>Since then</th><th>Next booked</th><th>ESK Tracker</th><th>Return date</th><th>Pause reason</th></tr></thead><tbody>
    ${pick.slice(0, 500).map(r => `<tr><td>${code(r.code)}</td><td>${esc(r.prov)}</td><td>${esc(r.bucket)}</td><td>${esc(r.loc)}</td><td>${TE.mdy(r.last)}</td><td class="n">${num(r.daysSince)}</td><td class="n">${r.exp == null ? '—' : r.exp + ' d'}</td><td>${stateChip(r.state)}</td><td>${r.post ? `<span class="chip warn">${esc(r.post)}</span>` : ''}</td><td>${r.next != null ? TE.mdy(r.next) + (S.CO && S.CO.pills.has(r.key + '|' + r.next) ? ' ' + pillOf('info', 'Call-out', 'Rescheduled because of a provider call-out') : '') : ''}</td><td class="small">${esc(r.tracker)}</td><td>${r.ret != null ? TE.mdy(r.ret) : ''}</td><td class="small">${esc(r.reason)}</td></tr>`).join('') || '<tr><td colspan="13" class="muted">Nobody in this group.</td></tr>'}
    </tbody></table></div>${pick.length > 500 ? `<div class="small muted">Showing 500 of ${num(pick.length)}. Write patient tabs for the full list.</div>` : ''}
    <div class="small muted" style="margin-top:6px">As of ${TE.mdy(S.R.asOf)}. Overdue = more than ${C.o.overdueMult}× the service line’s usual return interval since the last kept visit, with nothing booked. Lapsed = over ${C.o.lapsedDays} days. TMS counts as completed after ${C.o.tmsCount} treatments and a follow-up, and comes back as maintenance due after ${C.o.maintDays} days. Paused and discontinued come from the ESK Tracker import; an overdue ESK patient the tracker doesn’t list is unaccounted. “Since then” flags a no-show or cancel after the last kept visit.</div></div>
  <div class="cols"><div class="card"><h2>Open slots for the call list <span class="chip mute">next ${C.o.matchDays} business days</span></h2>
    <div class="tw" style="max-height:420px"><table><thead><tr><th>Patient</th><th>Service line</th><th>Slot with</th><th>When</th><th>Slot type</th><th>Why it fits</th></tr></thead><tbody>
    ${m.slice(0, 300).map(x => `<tr><td>${code(x.code)}</td><td>${esc(x.bucket)}</td><td>${esc(x.prov)}${x.prov === x.patientProv ? '' : ' <span class="chip mute">other provider</span>'}</td><td>${t(x.date, x.min)}</td><td>${esc(x.type)}</td><td>${x.why === 'released' ? '<span class="chip ok">Released</span>' : x.why === 'flex' ? '<span class="chip mute">Flex</span>' : 'Takes this visit'}</td></tr>`).join('') || '<tr><td colspan="6" class="muted">No open template slots match.</td></tr>'}
    </tbody></table></div><div class="small muted" style="margin-top:6px">Up to three per patient: their own provider first, then the soonest. Released = inside the ${C.o.releaseHours}-business-hour window, open to any visit.</div></div>
  <div class="card"><h2>Opening for any visit <span class="chip mute">release window</span></h2>
    <div class="tw" style="max-height:420px"><table><thead><tr><th>Provider</th><th>Slot</th><th>Slot type</th><th>Status</th></tr></thead><tbody>
    ${C.rel.map(x => `<tr><td>${esc(x.prov)}</td><td>${t(x.date, x.min)}</td><td>${esc(x.type)}</td><td>${x.released ? '<span class="chip ok">Open to any visit now</span>' : `Opens ${t(Math.floor(x.enters), Math.round((x.enters % 1) * 1440))}`}</td></tr>`).join('') || '<tr><td colspan="4" class="muted">No open slots in or near the window.</td></tr>'}
    </tbody></table></div><div class="small muted" style="margin-top:6px">Open template slots less than ${C.o.releaseHours} business hours away (Mon–Fri, ${TE.hhmm(C.o.dayStart)}–${TE.hhmm(C.o.dayEnd)}), plus the ones that cross into the window by the end of the next business day. Counted from ${t(Math.floor(C.now), Math.round((C.now % 1) * 1440))}.</div></div></div>`;
}

// ---------- PTO impact ----------
// Cover can come from any provider, so this runs its own analysis without the page's provider and service-line filters.
function ptoR(){
  if (S.Rall) return S.Rall;
  const d = S.data, co = copts(), f = S.f;
  if (!f.prov && !f.sl && !f.loc && !f.from && !f.to) return (S.Rall = S.R);
  S.Rall = TE.analyze({ templates: d.templates.map(t => Object.assign({}, t)), appts: d.ap.rows, ref: d.ref, slotTypes: stRows(), providers: d.prov, exceptions: activeEx(),
    opts: { asOf: asOfSerial(), lateHours: +S.opts.lateHours || 24, releaseHours: co.releaseHours, dayStart: co.dayStart, dayEnd: co.dayEnd } });
  return S.Rall;
}
function ptoRun(){
  const p = S.pto, R = ptoR(); S.PT = null; if (!R || !p.prov || !p.from) return;
  const P = s => TE.parseDate(s), T = s => s ? TE.parseTime(s) : null, co = copts();
  const now = S.data.ap.runAt != null && !S.opts.asOf ? S.data.ap.runAt : R.asOf + co.dayStart / 1440;
  S.PT = TP.impact(R, { prov: p.prov, from: P(p.from), to: P(p.to || p.from), start: T(p.start), end: T(p.end), others: p.others, preserveAdmin: p.preserveAdmin,
    weekdaysOnly: p.weekdaysOnly, searchDays: +p.searchDays || 45, adminTypes: p.adminTypes || 'admin', maxFill: (+p.maxFill || 50) / 100, now, cred: credOf });
}
const hrs = m => { const x = Math.round(m / 6) / 10; return x + (x === 1 ? ' hr' : ' hrs'); };
const ptoWhen = (d, m) => `${TE.DAYS[TE.dow(d)].slice(0, 3)} ${TE.mdy(d)} ${m == null ? '(no time)' : TE.hhmm(m)}`;
const ptoSlot = o => `${TE.DAYS[TE.dow(o.date)].slice(0, 3)} ${TE.mdy(o.date)} ${TE.hhmm(o.min)} · ${o.type} · ${o.prov.split(',')[0]}${o.same ? '' : ' (other provider' + (o.credDiff ? ', ' + o.cred : '') + ')'}`;
function vPto(){
  const R = ptoR(), p = S.pto, X = S.PT;
  const provs = R.people.slice().sort((a, b) => (R.tByProv.has(b) - R.tByProv.has(a)) || a.localeCompare(b));
  const opt = (v, cur, l) => `<option value="${esc(v)}"${v === cur ? ' selected' : ''}>${esc(l || v)}</option>`;
  const ck = (k, l, tip) => `<label class="ck"><input type="checkbox" data-pto="${k}"${p[k] ? ' checked' : ''}> ${l}${tip ? ` <span class="small muted">${tip}</span>` : ''}</label>`;
  const form = `<div class="card"><h2>PTO impact</h2>
    <div class="small muted" style="margin-bottom:6px">Pick the provider and the days off. Add a time range for part of a day (3:00–5:00 PM, say); it applies to every day picked.</div>
    <div class="filters" style="padding:0">
      <label>Provider<select data-pto="prov">${opt('', p.prov, 'Pick a provider')}${provs.map(x => opt(x, p.prov, x + (R.tByProv.has(x) ? '' : ' (no template)'))).join('')}</select></label>
      <label>First day off<input type="date" data-pto="from" value="${esc(p.from)}"></label>
      <label>Last day off<input type="date" data-pto="to" value="${esc(p.to)}" placeholder="same day"></label>
      <label>From time <span class="muted">(optional)</span><input type="time" data-pto="start" value="${esc(p.start)}" step="900"></label>
      <label>To time<input type="time" data-pto="end" value="${esc(p.end)}" step="900"></label>
      <label>Look ahead (days)<input type="number" min="5" max="180" data-pto="searchDays" value="${esc(p.searchDays)}" style="width:80px"></label>
    </div>
    <div style="margin-top:6px">${ck('others', 'Offer other providers’ open slots', '(own provider is always first)')}${ck('preserveAdmin', 'Preserve admin time', '(count the admin slots lost and suggest low-use times to move them to)')}${ck('weekdaysOnly', 'Weekdays only')}</div>
    ${p.preserveAdmin ? `<div class="filters" style="padding:4px 0 0"><label>Admin slot types<input data-pto="adminTypes" value="${esc(p.adminTypes)}" style="width:170px" title="Words matched against the template’s slot type, separated by commas"></label><label>Only times filled at most (%)<input type="number" min="0" max="100" data-pto="maxFill" value="${esc(p.maxFill)}" style="width:80px"></label></div>` : ''}
  </div>`;
  if (!p.prov || !p.from) return form;
  if (!X) return form;
  if (X.error) return form + `<div class="card"><div class="msg bad">${esc(X.error)}</div></div>`;
  const win = `${TE.mdy(X.q.from)}${X.q.to !== X.q.from ? ' – ' + TE.mdy(X.q.to) : ''}${X.q.start != null || X.q.end != null ? `, ${TE.hhmm(X.q.start ?? 0)}–${TE.hhmm(X.q.end ?? 1440)}` : ', all day'}`;
  const k = (l, v, s) => `<div class="kpi"><div class="l">${l}</div><div class="v">${v}</div><div class="s">${s}</div></div>`;
  const warn = [];
  if (!X.hasTemplate) warn.push(`<div class="msg warn">${esc(X.q.prov)} has no template here, so template time and admin can’t be counted. Booked visits are still listed.</div>`);
  if (X.maxD < X.q.to) warn.push(`<div class="msg warn">The appointment list stops at ${TE.mdy(X.maxD)}, before the last day off. Run the NextGen report further out so every booked visit shows up.</div>`);
  const kpis = `<div class="kpis">${k('Patients to move', num(X.visits.length), X.visits.length ? `${num(X.placed)} with a suggested slot${X.unplaced ? `, <b>${num(X.unplaced)} without</b>` : ''}` : 'nothing booked')}
    ${k('Clinical time off', hrs(X.clinical.min), `${num(X.clinical.slots)} template slots, ${num(X.clinical.open)} were still open`)}
    ${k('Admin time lost', hrs(X.admin.min), X.admin.min ? (p.preserveAdmin ? `${hrs(X.adminPlaced)} placed in low-use times` : 'tick Preserve admin to move it') : 'none in the window')}
    ${X.otherBlocked.slots ? k('Other blocked time', hrs(X.otherBlocked.min), esc(X.otherBlocked.types.join(', ')) + ' (not moved)') : ''}</div>`;
  const rows = X.visits.map(v => `<tr><td>${code(v.code)}</td><td>${ptoWhen(v.date, v.start)}${v.noTime ? ' <span class="chip warn">no time</span>' : ''}</td><td>${esc(v.event)}</td>
    <td>${v.pick ? `${esc(ptoSlot(v.pick))}${v.pick.credDiff ? ' <span class="chip warn" data-tip="Check the payer allows this credential">' + esc(v.pick.cred) + '</span>' : ''}` : `<span class="chip bad">No open slot in ${num(X.q.searchDays)} days</span>`}</td>
    <td class="small">${v.options.filter(o => o !== v.pick).map(o => esc(ptoSlot(o))).join('<br>')}</td></tr>`).join('');
  const saved = p.exId ? (S.data.exAll || []).find(e => e.id === p.exId) : null;
  const exLine = `<div class="card"><div class="row">${saved ? `${pillOf('ok', 'Saved as ' + saved.type)} <span class="small muted">${esc(saved.status)} · these slots are closed on every page. Track each patient under Call-outs & waitlist.</span>` : `<span class="small muted">Planning only so far. Save it to close these slots everywhere and track each patient’s reschedule.</span><span class="sp" style="flex:1"></span><select data-pto="exType">${['PTO', 'Half day PTO', 'Call out', 'Leave'].map(t => optOf(t, p.exType || (X.q.start != null ? 'Half day PTO' : 'PTO'))).join('')}</select><button class="btn sm primary" data-act="ptoSaveEx">Save as time off</button>`}</div></div>`;
  const pts = exLine + `<div class="card"><h2>Patients to reschedule <span class="chip mute">${esc(win)}</span><span class="sp"></span>${X.visits.length ? '<button class="btn sm primary" data-act="copyPto">Copy list</button><button class="btn sm" data-act="writePto">Write tabs</button>' : ''}</h2>
    <div class="tw" style="max-height:520px"><table><thead><tr><th>Patient</th><th>Booked visit</th><th>Visit</th><th>Suggested slot</th><th>Other options</th></tr></thead><tbody>
    ${rows || '<tr><td colspan="5" class="muted">No booked visits in this window.</td></tr>'}</tbody></table></div>
    <div class="small muted" style="margin-top:6px">Booked (Expected) visits with ${esc(X.q.prov)} that overlap the time off. Suggestions are open template slots whose type takes the visit and that fit its length, through ${TE.mdy(X.horizon)}: the same provider first, then the day closest to the original visit. Each patient gets a different suggested slot, and never one that clashes with their other visits. Cover by another provider is marked; for esketamine, check the payer allows that credential (Access → payer rules).</div></div>`;
  let adm = '';
  if (X.admin.min || p.preserveAdmin){
    adm = `<div class="card"><h2>Admin time <span class="chip mute">${hrs(X.admin.min)} lost</span></h2>
      ${X.admin.byType.length ? `<div class="tw"><table><thead><tr><th>Slot type</th><th class="n">Slots</th><th class="n">Time</th></tr></thead><tbody>${X.admin.byType.map(t => `<tr><td>${esc(t.type)}</td><td class="n">${num(t.slots)}</td><td class="n">${hrs(t.min)}</td></tr>`).join('')}</tbody></table></div>` : '<div class="small muted">No admin slots in the window.</div>'}
      ${p.preserveAdmin && X.admin.min ? `<h3>Where it could go</h3><div class="tw" style="max-height:360px"><table><thead><tr><th>Day</th><th>Time</th><th>Replaces</th><th class="n">Usually filled</th></tr></thead><tbody>
        ${X.adminBlocks.map(b => `<tr><td>${TE.DAYS[TE.dow(b.date)].slice(0, 3)} ${TE.mdy(b.date)}</td><td>${TE.hhmm(b.start)}–${TE.hhmm(b.end)}</td><td>${esc(b.types.join(', '))}</td><td class="n">${pct(b.fill)}</td></tr>`).join('') || `<tr><td colspan="4" class="muted">No open slot of ${esc(X.q.prov.split(',')[0])}’s is filled ${num(p.maxFill)}% or less of the time.</td></tr>`}
        </tbody></table></div>${X.adminBlocks.length ? '<div class="row" style="margin-top:8px"><button class="btn sm primary" data-act="ptoAdminEx">Add these as admin time</button><span class="small muted">Saves each block as an Admin time exception: those slots become admin on the template, so the admin hours are kept.</span></div>' : ''}<div class="small muted" style="margin-top:6px">${esc(X.q.prov.split(',')[0])}’s own open clinical slots through ${TE.mdy(X.horizon)} at a weekday and hour that past weeks mostly left empty (filled ${num(p.maxFill)}% or less, at least 4 past slots), emptiest first, until the lost admin time is covered${X.adminPlaced < X.admin.min ? ` (${hrs(X.admin.min - X.adminPlaced)} still to place)` : ''}. Moving admin there keeps the admin time and takes out template time that wasn’t being used, so utilization goes up. Slots suggested for a patient above are skipped.</div>` : ''}</div>`;
  }
  return form + warn.join('') + kpis + pts + adm;
}
async function copyPto(){
  const X = S.PT; if (!X || !X.visits.length) return;
  const cols = [['Pat Name', v => v.code || '(check name)'], ['Booked visit', v => ptoWhen(v.date, v.start)], ['Visit', v => v.event], ['Suggested slot', v => v.pick ? ptoSlot(v.pick) : 'No open slot'], ['Other options', v => v.options.filter(o => o !== v.pick).map(ptoSlot).join('; ')]];
  const th = 'style="background:#1f4e79;color:#fff;text-align:left;padding:6px 8px;font-family:Aptos Display,Aptos,Calibri,Arial,sans-serif;border:1px solid #ccc;font-size:12px"';
  const td = 'style="padding:6px 8px;font-family:Aptos Display,Aptos,Calibri,Arial,sans-serif;border:1px solid #ccc;font-size:12px;vertical-align:top"';
  const title = `${X.q.prov}: PTO ${TE.mdy(X.q.from)}${X.q.to !== X.q.from ? ' – ' + TE.mdy(X.q.to) : ''}${X.q.start != null || X.q.end != null ? ` ${TE.hhmm(X.q.start ?? 0)}–${TE.hhmm(X.q.end ?? 1440)}` : ''}`;
  const html = `<p style="margin:0 0 6px;font-family:Aptos,Calibri,Arial,sans-serif"><b>${esc(title)}</b> (${X.visits.length})</p><table style="border-collapse:collapse"><tr>${cols.map(c => `<th ${th}>${esc(c[0])}</th>`).join('')}</tr>${X.visits.map(v => `<tr>${cols.map(c => `<td ${td}>${esc(c[1](v))}</td>`).join('')}</tr>`).join('')}</table>`;
  const text = `${title}\n${cols.map(c => c[0]).join('\t')}\n${X.visits.map(v => cols.map(c => c[1](v)).join('\t')).join('\n')}\n`;
  const done = () => toast('ok', `Copied ${X.visits.length} patients.`);
  try { if (navigator.clipboard && window.ClipboardItem){ await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([text], { type: 'text/plain' }) })]); done(); return; } } catch {}
  const box = document.createElement('div'); box.contentEditable = 'true'; box.style.cssText = 'position:fixed;left:-9999px;top:0'; box.innerHTML = html; document.body.appendChild(box);
  const rg = document.createRange(); rg.selectNodeContents(box); const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(rg);
  let ok = false; try { ok = document.execCommand('copy'); } catch {}
  sel.removeAllRanges(); box.remove();
  if (ok) done(); else toast('bad', 'Couldn’t copy here. Use Write tabs and copy from PT PTO Impact instead.', 9000);
}
// PT PTO Impact lists patients by LASFIR code only; TA PTO Admin is counts and times only
async function writePto(){
  const X = S.PT; if (!X) return;
  if (!(await ask('Write PT PTO Impact and TA PTO Admin? PT PTO Impact lists patients by LASFIR code (no names or record numbers), so share this workbook only with people who may see patient-level schedules.', 'Write tabs'))) return;
  busy(true, 'Writing PTO tabs…');
  const o = (v, i) => v.options.filter(x => x !== v.pick)[i];
  await S.store.writeSheet('PT PTO Impact', [['Provider', 'PTO from', 'PTO to', 'Time range', 'LASFIR', 'Visit date', 'Visit time', 'Visit', 'Suggested provider', 'Suggested date', 'Suggested time', 'Slot type', 'Other provider', 'Credential differs', 'Option 2', 'Option 3']]
    .concat(X.visits.map(v => [X.q.prov, X.q.from, X.q.to, X.q.start != null || X.q.end != null ? `${TE.hhmm(X.q.start ?? 0)}–${TE.hhmm(X.q.end ?? 1440)}` : 'All day', v.code || '(check name)', v.date, TE.hhmm(v.start), v.event,
      v.pick ? v.pick.prov : 'No open slot', v.pick ? v.pick.date : '', v.pick ? TE.hhmm(v.pick.min) : '', v.pick ? v.pick.type : '', v.pick && !v.pick.same ? 'Yes' : '', v.pick && v.pick.credDiff ? v.pick.cred : '',
      o(v, 0) ? ptoSlot(o(v, 0)) : '', o(v, 1) ? ptoSlot(o(v, 1)) : ''])), { numFmt: { 1: 'm/d/yyyy', 2: 'm/d/yyyy', 5: 'm/d/yyyy', 9: 'm/d/yyyy' } });
  await S.store.writeSheet('TA PTO Admin', [['Provider', 'Kind', 'Date', 'From', 'To', 'Slot type', 'Minutes', 'Usually filled']]
    .concat(X.admin.byType.map(t => [X.q.prov, 'Admin lost', '', '', '', t.type, t.min, '']))
    .concat(X.adminBlocks.map(b => [X.q.prov, 'Move admin to', b.date, TE.hhmm(b.start), TE.hhmm(b.end), b.types.join(', '), b.end - b.start, Math.round(b.fill * 100) / 100])), { numFmt: { 2: 'm/d/yyyy', 7: '0%' } });
  busy(false); toast('ok', 'Wrote PT PTO Impact and TA PTO Admin.');
}

// ---------- time off & closures (template exceptions) ----------
// Same model as the IVK Tracker's time off and coverage, plus a time window. Each exception closes (or turns to admin) the template
// slots it covers on every page; the template grids and visit history don't change. Entered here by hand for now (a Rippling report
// import comes later); each one stays flagged until it is submitted and NextGen shows the PTO.
const EX_BLANK = () => ({ id: '', type: 'PTO', provider: '', from: '', to: '', start: '', end: '', cov: '', useTpl: false, status: 'Pending', submitted: '', note: '' });
function exValidation(){
  const d = S.data, R = S.R; if (!d || !d.ap || d.ap.error) return null;
  const span = (p, day) => { if (!R) return null; const l = R.slots.filter(s => (s.prov === p || s.covering === p) && s.date === day && s.st.kind === 'clinical'); return l.length ? l.reduce((n, s) => n + s.len, 0) : (R.tByProv.has(p) ? 0 : null); };
  return TX.validate(activeEx(), d.ap.rows, d.ref, { today: asOfSerial(), daySpan: span });
}
// booked visits (Expected) an exception displaces: with that provider, or with anyone on a closure day
function exVisits(e){
  const R = S.R; if (!R) return [];
  return R.appts.filter(a => a.kind === 'pt' && a.status === 'Expected' && a.date >= e.from && a.date <= e.to && (e.closed || a.prov === e.provider) && (a.start == null || TX.covers(e, a.start, a.dur || 30)) && e.kind !== 'admin');
}
const exPill = st => { const p = TX.STATE_PILL[st] || ['mute', st, '']; return `<span class="chip ${p[0]}" data-tip="${esc(p[2])}">${esc(p[1])}</span>`; };
const typePill = e => `<span class="chip ${e.closed ? 'bad' : e.kind === 'admin' ? 'info' : e.type === 'Call out' ? 'warn' : 'mute'}">${esc(e.type)}</span>`;
function vExceptions(){
  const R = S.R, f = S.exf || (S.exf = EX_BLANK()), V = S.EXV = exValidation();
  const today = asOfSerial(), past = !!S.exPast;
  const provs = (R ? R.people : []).slice().sort((a, b) => (R.tByProv.has(b) - R.tByProv.has(a)) || a.localeCompare(b));
  const opt = (v, cur, l) => `<option value="${esc(v)}"${v === cur ? ' selected' : ''}>${esc(l || v)}</option>`;
  const closed = f.type === 'Clinic closed';
  const form = `<div class="card"><h2>${f.id ? 'Change this exception' : 'Add time off, a call-out or a closure'}</h2>
    <div class="small muted" style="margin-bottom:8px">An exception sits on top of the provider’s template: the slots it covers close (or become admin) on every page, from Access to PTO impact, without changing the template grid or visit history. Leave the times blank for whole days.</div>
    <div class="filters" style="padding:0">
      <label>Type<select data-exf="type">${TX.TYPES.map(t => opt(t.type, f.type)).join('')}</select></label>
      ${closed ? '' : `<label>Provider<select data-exf="provider">${opt('', f.provider, 'Pick a provider')}${provs.map(p => opt(p, f.provider)).join('')}</select></label>`}
      <label>From<input type="date" data-exf="from" value="${esc(f.from)}"></label>
      <label>To<input type="date" data-exf="to" value="${esc(f.to)}"></label>
      <label>Start time <span class="muted">(optional)</span><input type="time" step="900" data-exf="start" value="${esc(f.start)}"></label>
      <label>End time<input type="time" step="900" data-exf="end" value="${esc(f.end)}"></label>
    </div>
    ${closed || f.type === 'Admin time' ? '' : `<div class="filters" style="padding:8px 0 0">
      <label>Who covers <span class="muted">(optional)</span><select data-exf="cov">${opt('', f.cov, 'Nobody')}${provs.filter(p => p !== f.provider).map(p => opt(p, f.cov)).join('')}</select></label>
      ${f.cov ? `<label class="ck" style="align-self:center"><input type="checkbox" data-exf="useTpl"${f.useTpl ? ' checked' : ''}> Works ${esc((f.provider || 'the absent provider').split(',')[0])}’s template that day <span class="small muted">(else keeps their own)</span></label>` : ''}</div>`}
    <div class="filters" style="padding:8px 0 0">
      <label>Status<select data-exf="status">${TX.STATUSES.filter(x => x !== 'Removed').map(x => opt(x, f.status)).join('')}</select></label>
      <label>Submitted on<input type="date" data-exf="submitted" value="${esc(f.submitted)}"></label>
      <label style="flex:1;min-width:180px">Note<input data-exf="note" value="${esc(f.note)}" placeholder="Rippling request, reason, who asked"></label>
    </div>
    <div class="row" style="margin-top:10px"><button class="btn primary" data-act="exSave">${f.id ? 'Save changes' : 'Add exception'}</button>${f.id || f.from ? '<button class="btn" data-act="exClear">Clear</button>' : ''}${f.from && (f.provider || closed) && f.type !== 'Admin time' ? '<button class="btn" data-act="exImpact">See who’s affected</button>' : ''}</div></div>`;
  if (!V) return form;
  const rows = V.rows.filter(r => past || r.e.to >= today - 7).sort((a, b) => a.e.from - b.e.from || String(a.e.provider).localeCompare(b.e.provider));
  const k = (l, v, s, cls = '') => `<div class="kpi ${cls}"><div class="l">${l}</div><div class="v">${v}</div><div class="s">${s}</div></div>`;
  const up = V.rows.filter(r => r.e.to >= today);
  const notIn = up.filter(r => r.state === 'not-in-ng' || r.state === 'differs').length;
  const closures = up.filter(r => r.e.closed);
  const kpis = `<div class="kpis">${k('Coming up', num(up.length), `${num(up.filter(r => !r.e.closed).length)} provider, ${num(closures.length)} closure${closures.length === 1 ? '' : 's'}`)}
    ${k('Needs follow-up', num(V.pending), 'pending, or not matching NextGen')}${k('Not in NextGen', num(notIn), 'submitted, NextGen differs or is missing')}
    ${k('In NextGen, not entered', num(V.orphans.length), 'PTO booked with no exception here')}</div>`;
  const list = `<div class="card"><h2>Exceptions <span class="chip mute">${num(rows.length)}</span><span class="sp"></span><label class="ck" style="margin:0"><input type="checkbox" data-act="exPast"${past ? ' checked' : ''}> Show older</label></h2>
    <div class="tw"><table><thead><tr><th>Dates</th><th>Time</th><th>Provider</th><th>Type</th><th>Coverage</th><th>Status</th><th>NextGen</th><th class="n">Visits to move</th><th></th></tr></thead><tbody>
    ${rows.map(r => { const e = r.e, n = e.to >= today ? exVisits(e).filter(a => a.date >= today).length : null;
      return `<tr><td>${esc(TX.datesText(e))}</td><td>${esc(TX.windowText(e))}</td><td>${esc(e.closed ? 'Everyone (clinic closed)' : e.provider)}</td><td>${typePill(e)}</td>
      <td class="small">${e.cov ? `${esc(e.cov.split(',')[0])}${e.useTpl ? ' <span class="chip mute">on their template</span>' : ''}` : ''}</td>
      <td><span class="chip ${e.status === 'Pending' ? 'warn' : 'mute'}">${esc(e.status)}</span>${e.submitted ? `<div class="small muted">${TE.mdy(e.submitted)}</div>` : ''}</td>
      <td>${exPill(r.state)}${r.missing.length && r.missing.length < r.days.length ? `<div class="small muted">missing ${r.missing.map(d => TE.mdy(d)).slice(0, 3).join(', ')}${r.missing.length > 3 ? '…' : ''}</div>` : ''}</td>
      <td class="n">${n == null ? '—' : n ? `<button class="btn sm" data-act="exImpact" data-id="${esc(e.id)}">${num(n)}</button>` : '0'}</td>
      <td style="white-space:nowrap"><button class="btn sm" data-act="exEdit" data-id="${esc(e.id)}">Edit</button>${e.status === 'Pending' && !e.closed ? ` <button class="btn sm" data-act="exSubmitted" data-id="${esc(e.id)}">Submitted</button>` : ''} <button class="btn sm" data-act="exRemove" data-id="${esc(e.id)}" aria-label="Remove">✕</button></td></tr>`; }).join('') || '<tr><td colspan="9" class="muted">No exceptions yet. Add a provider’s time off or a clinic closure above.</td></tr>'}
    </tbody></table></div>
    <div class="small muted" style="margin-top:6px">PTO, half days and leave are <b>validated</b> once they’re submitted (or approved) and NextGen has PTO booked on every weekday of them, inside the time window when there is one. Call-outs, admin time and closures aren’t booked as PTO, so NextGen isn’t checked for them.</div></div>`;
  const orph = V.orphans.length ? `<div class="card"><h2>PTO in NextGen with no exception here <span class="chip bad">${num(V.orphans.length)}</span></h2>
    <div class="tw"><table><thead><tr><th>Provider</th><th>Dates</th><th>Time</th><th>NextGen events</th><th></th></tr></thead><tbody>
    ${V.orphans.map((g, i) => `<tr><td>${esc(g.prov)}</td><td>${TE.mdy(g.from)}${g.to !== g.from ? ' – ' + TE.mdy(g.to) : ''}</td><td>${g.start != null ? `${TE.hhmm(g.start)}–${TE.hhmm(g.end)}` : 'All day'}</td><td class="small">${esc([...new Set(g.list.map(a => a.event))].join(', '))}</td><td><button class="btn sm" data-act="exAdopt" data-i="${i}">Add as exception</button></td></tr>`).join('')}
    </tbody></table></div><div class="small muted" style="margin-top:6px">From 30 days back. Adding one fills the form above as Submitted; check the dates and save.</div></div>` : '';
  const cl = closures.map(r => ({ e: r.e, list: exVisits(r.e).filter(a => a.date >= today) })).filter(x => x.list.length);
  const clash = cl.length ? `<div class="card"><h2>Visits still booked on closure days</h2>${cl.map(x => `<h3>${esc(TX.datesText(x.e))}${x.e.note ? ' · ' + esc(x.e.note) : ''}</h3><div class="tw"><table><tbody>${x.list.map(a => `<tr><td>${code(TE.lasfir(a.pt))}</td><td>${ptoWhen(a.date, a.start)}</td><td>${esc(a.prov)}</td><td>${esc(a.event)}</td></tr>`).join('')}</tbody></table></div>`).join('')}</div>` : '';
  return form + kpis + list + orph + clash;
}
function exFormFrom(e){
  return { id: e.id, type: e.type, provider: e.closed ? '' : e.provider, from: TE.iso(e.from), to: TE.iso(e.to), start: e.start == null ? '' : hm24(e.start), end: e.end == null ? '' : hm24(e.end), cov: e.cov || '', useTpl: !!e.useTpl, status: e.status, submitted: e.submitted != null ? TE.iso(e.submitted) : '', note: e.note || '' };
}
const hm24 = m => `${String(Math.floor(m / 60)).padStart(2, '0')}:${String(m % 60).padStart(2, '0')}`;
// the whole tab is written back each save, every row kept (removed ones too). A clinic file never gets a new sheet.
async function exWrite(list, msg){
  if (S.SE && !S.data.exExists) throw new Error('This is a clinic file from Sohar, so a new tab can’t be added. Keep time off in the template workbook.');
  busy(true, 'Saving time off…');
  await S.store.writeSheet(SHEETS.ex, TX.toRows(list), { keepFormat: true, numFmt: { 3: 'm/d/yyyy', 4: 'm/d/yyyy', 10: 'm/d/yyyy' } });
  busy(false); toast('ok', msg); await reload();
}
async function exSave(){
  const f = S.exf, closed = f.type === 'Clinic closed';
  const from = TE.parseDate(f.from), to = TE.parseDate(f.to || f.from), st = f.start ? TE.parseTime(f.start) : null, en = f.end ? TE.parseTime(f.end) : null;
  if (from == null) throw new Error('Pick the first day.');
  if (!closed && !f.provider) throw new Error('Pick the provider.');
  if (to < from) throw new Error('The last day is before the first.');
  if (st != null && en != null && en <= st) throw new Error('The end time is before the start time.');
  const t = TX.typeOf(f.type);
  const e = { id: f.id || TX.newId(), provider: closed ? TX.CLOSED : f.provider, closed, type: t.type, kind: t.kind, from, to, start: st, end: en, cov: closed ? '' : f.cov, useTpl: !!f.cov && !!f.useTpl,
    status: f.status, submitted: f.submitted ? TE.parseDate(f.submitted) : (f.status !== 'Pending' ? TE.todaySerial() : null), source: 'Manual', note: f.note, by: S.name || '', updated: new Date().toISOString() };
  const list = S.data.exAll.filter(x => x.id !== e.id).concat([e]);
  S.exf = EX_BLANK();
  await exWrite(list, `${f.id ? 'Saved' : 'Added'} ${e.type.toLowerCase()} for ${closed ? 'the clinic' : e.provider.split(',')[0]}, ${TX.datesText(e)}.`);
}
async function exSet(id, ch, msg){
  const list = S.data.exAll.map(x => x.id === id ? Object.assign({}, x, ch, { by: S.name || x.by, updated: new Date().toISOString() }) : x);
  await exWrite(list, msg);
}
// open PTO impact for an exception (or the form): the provider, days and window carry over
function exToImpact(e){
  if (e.closed){ toast('info', 'PTO impact looks at one provider. The visits on closure days are listed under Time off & closures.'); return; }
  Object.assign(S.pto, { prov: e.provider, from: TE.iso(e.from), to: TE.iso(e.to), start: e.start == null ? '' : hm24(e.start), end: e.end == null ? '' : hm24(e.end), exId: e.id || '' });
  S.view = 'pto'; ptoRun(); render(); window.scrollTo(0, 0);
}

// ---------- planning runs (after every analysis) ----------
// Call-outs, the waitlist and the contract check use the unfiltered analysis: cover and openings can be with anyone.
function runPlanning(){
  const d = S.data; S.CO = null; S.CK = null; S.WL = []; S.WLM = [];
  if (!d || !S.R) return;
  try {
    const R = ptoR();
    S.CO = TO.build(R, activeEx(), TO.readTracker(d.coRows), { asOf: R.asOf });
    S.CK = TB.contract(R, d.prov);
    S.WL = TO.readWaitlist(d.wlRows, { keepRemoved: true });
    const co = copts(); const now = d.ap.runAt != null && !S.opts.asOf ? d.ap.runAt : R.asOf + co.dayStart / 1440;
    S.WLM = TO.matchWaitlist(R, S.WL, { now, refMap: R.ref });
  } catch (e){ console.error(e); }
}
const pillOf = (cls, label, tip) => `<span class="chip ${cls}"${tip ? ` data-tip="${esc(tip)}"` : ''}>${esc(label)}</span>`;
const kpi = (l, v, s, act) => `<div class="kpi${act ? '" style="cursor:pointer' : ''}"${act ? ` data-act="${act}"` : ''}><div class="l">${l}</div><div class="v">${v}</div><div class="s">${s}</div></div>`;
const optOf = (v, cur, l) => `<option value="${esc(v)}"${String(v) === String(cur) ? ' selected' : ''}>${esc(l == null ? v : l)}</option>`;
const provList = R => R.people.slice().sort((a, b) => (R.tByProv.has(b) - R.tByProv.has(a)) || a.localeCompare(b));

// ---------- access demand ----------
function vDemand(){
  const R = ptoR(), C = S.C, p = S.dm || (S.dm = { sl: '', prov: '', weeks: 8 });
  if (!C) return needPatients();
  const A = S.DM = TA.demand(R, C, { weeks: +p.weeks || 8, sl: p.sl, prov: p.prov });
  const t = A.tiles;
  const form = `<div class="card"><div class="filters" style="padding:0">
    <label>Service line<select data-dm="sl">${optOf('', p.sl, 'Every service line')}${A.buckets.map(b => optOf(b, p.sl)).join('')}</select></label>
    <label>Provider<select data-dm="prov">${optOf('', p.prov, 'Everyone')}${provList(R).filter(x => R.tByProv.has(x)).map(x => optOf(x, p.prov)).join('')}</select></label>
    <label>Weeks<select data-dm="weeks">${[4, 6, 8, 12, 16].map(w => optOf(w, p.weeks)).join('')}</select></label>
    <span class="sp" style="flex:1"></span><button class="btn sm" data-act="expXlsx">Export Excel</button><button class="btn sm" data-act="expHtml">Interactive HTML</button><button class="btn sm" data-act="expPrint">Print / PDF</button></div></div>`;
  const tiles = `<div class="kpis">${kpi('Scheduled out 4 weeks', pct(t.through4), `of ${num(A.live)} patients in care`)}${kpi('Open slots, next 4 weeks', num(t.open4), `${num(t.booked4)} booked`)}
    ${kpi('Projected need, next 4 weeks', num(t.need4), 'visits due, not booked')}${kpi('Consults booked', num(t.consults4), `${num(t.starts4)} starts`)}${t.closed4 ? kpi('Closed by time off', num(t.closed4), 'slots, next 4 weeks') : ''}</div>`;
  const gap = r => r.beyond ? '<span class="muted" data-tip="The NextGen report ends before this week">report ends</span>' : r.gap < 0 ? pillOf('bad', `${r.gap}`, 'More projected need than open slots') : r.gap <= 2 ? pillOf('warn', `+${r.gap}`) : `<span class="muted">+${r.gap}</span>`;
  const table = `<div class="card"><h2>Week by week <span class="chip mute">${esc(p.sl || 'every service line')}${p.prov ? ' · ' + esc(p.prov.split(',')[0]) : ''}</span></h2>
    <div class="tw"><table><thead><tr><th>Week of (Sun)</th><th class="n">Template slots</th><th class="n">Booked</th><th class="n">Open</th><th class="n">Closed</th><th class="n">Projected need</th><th class="n">Open − need</th><th class="n">Scheduled through</th><th class="n">Consults</th><th class="n">Starts</th></tr></thead><tbody>
    ${A.rows.map(r => `<tr${r.beyond ? ' class="muted"' : ''}><td>${TE.mdy(r.week)}</td>${barCell(r.slots, Math.max(...A.rows.map(x => x.slots), 1), num(r.slots))}<td class="n">${num(r.booked)}</td><td class="n">${num(r.open)}</td><td class="n">${r.closed ? num(r.closed) : ''}</td><td class="n">${num(r.need)}</td><td class="n">${gap(r)}</td><td class="n">${pct(r.through)}</td><td class="n">${r.consults || ''}</td><td class="n">${r.starts || ''}</td></tr>`).join('')}
    </tbody></table></div>
    <div class="small muted" style="margin-top:6px">Template slots take the service line (flex slots count for every line they take), with time off, call-outs and closures already closed. Projected need: each patient in care (booked, not due, overdue or maintenance on Recall) keeps their service line’s usual return interval from their last booked visit, or from their last kept visit when nothing is booked (overdue ones are due now). Scheduled through: the share of those patients booked that week or later. Visits booked on chairs (TMS treatments) aren’t on provider templates, so they aren’t in Booked.</div></div>`;
  return form + tiles + table;
}

// ---------- TMS access ----------
// Treatments booked and unique patients by region, clinic, payer, device, month or week, with the accelerated mix (patients with 2+
// treatments on a day): by patients and by treatments. Click a row to drill into it; the breadcrumb steps back. Chairs included.
const TMS_ORDER = ['region', 'loc', 'payer', 'device', 'month', 'week'];
const tmLabel = (by, key) => by === 'month' && /^\d{4}-\d{2}$/.test(key) ? new Date(+key.slice(0, 4), +key.slice(5) - 1, 1).toLocaleString('en-US', { month: 'short', year: 'numeric' }) : by === 'week' && /^\d{4}-\d{2}-\d{2}$/.test(key) ? 'Week of ' + TE.mdy(TE.parseDate(key)) : key;
const dimName = k => (TA.TMS_DIMS.find(d => d[0] === k) || [k, k])[1];
function tmsState(){
  if (S.tm) return S.tm;
  const ap = S.data.ap; return (S.tm = { from: ap.min != null ? TE.iso(ap.min) : '', to: ap.max != null ? TE.iso(ap.max) : '', status: 'booked', by: 'loc', trend: 'month', drill: [] });
}
function tmsData(){
  const t = tmsState(), d = S.data;
  const key = [t.from, t.to, t.status, d.ap.rows.length, (d.rgRows || []).length].join('|');
  if (S.TMA && S.TMA.key === key) return S.TMA;
  return (S.TMA = Object.assign(TA.tmsAccess(d.ap.rows, d.ref, { from: TE.parseDate(t.from), to: TE.parseDate(t.to), status: t.status, asOf: S.R.asOf, region: regionMap() }), { key }));
}
function regionMap(){ const m = new Map(); const v = S.data.rgRows || []; const h = (v[0] || []).map(x => String(x || '').trim().toLowerCase()); const li = h.indexOf('location'), ri = h.indexOf('region');
  if (li >= 0 && ri >= 0) for (const r of v.slice(1)){ const l = String(r[li] || '').trim(), g = String(r[ri] || '').trim(); if (l && g) m.set(l, g); } return m; }
const tmFilt = () => Object.fromEntries(tmsState().drill.map(x => [x.by, x.key]));
function tmGrid(P, by, act){
  const max = Math.max(...P.rows.map(r => r.treatments), 1);
  return `<div class="tw"><table><thead><tr><th>${esc(dimName(by))}</th><th class="n">Patients</th><th class="n">Accelerated</th><th class="n">% of patients</th><th class="n">Treatments</th><th class="n">On accelerated days</th><th class="n">% of treatments</th><th class="n">Share of patients</th><th class="n">Share of treatments</th></tr></thead><tbody>
    ${P.rows.map(r => `<tr class="click" data-act="${act}" data-by="${by}" data-v="${esc(r.key)}" title="Drill into ${esc(tmLabel(by, r.key))}"><td><b>${esc(tmLabel(by, r.key))}</b></td><td class="n">${num(r.patients)}</td><td class="n">${num(r.accelPatients)}</td><td class="n">${r.accelPatients ? pillOf(r.accelPtShare >= 0.25 ? 'warn' : 'mute', pct(r.accelPtShare)) : '—'}</td>
      ${barCell(r.treatments, max, num(r.treatments))}<td class="n">${num(r.accelTreatments)}</td><td class="n">${r.accelTreatments ? pct(r.accelTxShare) : '—'}</td><td class="n">${pct(r.ptShare)}</td><td class="n">${pct(r.txShare)}</td></tr>`).join('') || '<tr><td colspan="9" class="muted">No TMS treatments here.</td></tr>'}
    ${P.rows.length > 1 ? `<tr class="tot"><td><b>Total</b></td><td class="n"><b>${num(P.total.patients)}</b></td><td class="n"><b>${num(P.total.accelPatients)}</b></td><td class="n">${pct(P.total.accelPtShare)}</td><td class="n"><b>${num(P.total.treatments)}</b></td><td class="n"><b>${num(P.total.accelTreatments)}</b></td><td class="n">${pct(P.total.accelTxShare)}</td><td></td><td></td></tr>` : ''}
    </tbody></table></div>`;
}
function vTmsDay(){
  const t = tmsState(), D = tmsData(), filt = tmFilt();
  const used = t.drill.map(x => x.by); if (used.includes(t.by)) t.by = TMS_ORDER.find(k => !used.includes(k)) || t.by;
  const P = TA.tmsPivot(D.recs, t.by, filt), T = P.total;
  const form = `<div class="card"><div class="filters" style="padding:0">
    <label>From<input type="date" data-tm="from" value="${esc(t.from)}"></label><label>To<input type="date" data-tm="to" value="${esc(t.to)}"></label>
    <label>Treatments<select data-tm="status">${optOf('booked', t.status, 'Booked (not cancelled)')}${optOf('kept', t.status, 'Kept')}${optOf('upcoming', t.status, 'Upcoming')}</select></label>
    <label>Group by<select data-tm="by">${TA.TMS_DIMS.filter(d => !used.includes(d[0])).map(d => optOf(d[0], t.by, d[1])).join('')}</select></label>
    <label>Trend<select data-tm="trend">${optOf('month', t.trend, 'Month over month')}${optOf('week', t.trend, 'Week over week')}</select></label>
    <span class="sp" style="flex:1"></span><button class="btn sm" data-act="tmExport">Interactive HTML</button></div></div>`;
  const crumbs = `<div class="chips" style="margin:0 0 12px">${[`<button class="chip ${t.drill.length ? 'mute' : 'info'}" data-act="tmCrumb" data-i="0">All TMS</button>`].concat(t.drill.map((x, i) => `<button class="chip ${i === t.drill.length - 1 ? 'info' : 'mute'}" data-act="tmCrumb" data-i="${i + 1}">${esc(dimName(x.by))}: ${esc(tmLabel(x.by, x.key))}</button>`)).join(' › ')}</div>`;
  const k = `<div class="kpis">${kpi('Treatments', num(T.treatments), `${num(T.accelTreatments)} on accelerated days (${pct(T.accelTxShare)})`)}${kpi('Unique patients', num(T.patients), `${num(T.accelPatients)} accelerated (${pct(T.accelPtShare)})`)}
    ${kpi('Treatments a patient', T.patients ? (T.treatments / T.patients).toFixed(1) : '—', `${num(T.days)} patient-days`)}${kpi('Accelerated days', num(T.accelDays), '2+ treatments in a day')}</div>`;
  const grid = `<div class="card"><h2>By ${esc(dimName(t.by).toLowerCase())} <span class="chip mute">click a row to drill in</span></h2>${tmGrid(P, t.by, 'tmDrill')}
    <div class="small muted" style="margin-top:6px">Accelerated: a patient with 2 or more TMS treatments on one day. “% of patients” counts accelerated patients out of the unique patients in the row; “% of treatments” counts treatments given on those days. Shares are of everything above the breadcrumb; a patient seen in two months or under two payers counts in each, so patient shares can add past 100%.</div></div>`;
  const TR = TA.tmsPivot(D.recs, t.trend, filt);
  const trend = used.includes(t.trend) ? '' : `<div class="card"><h2>${t.trend === 'month' ? 'Month over month' : 'Week over week'}</h2>${tmGrid(TR, t.trend, 'tmDrill')}</div>`;
  const pts = TA.tmsPatients(D.recs, filt);
  const list = `<div class="card"><h2>Patients <span class="chip mute">${num(pts.length)}</span><span class="sp"></span><button class="btn sm" data-act="tmCopy">Copy list</button></h2><div class="tw" style="max-height:420px"><table><thead><tr><th>Patient</th><th>MRN</th><th>Payer</th><th>Clinic</th><th>Device</th><th class="n">Treatments</th><th class="n">Days</th><th class="n">Accelerated days</th><th>First</th><th>Last</th></tr></thead><tbody>
    ${pts.slice(0, 400).map(p => `<tr><td>${code(p.code)}${p.accelDays ? ' ' + pillOf('warn', 'Accelerated') : ''}</td><td>${esc(p.mrn)}</td><td>${esc(p.payers)}</td><td>${esc(p.locs)}</td><td>${esc(p.devices)}</td><td class="n">${num(p.treatments)}</td><td class="n">${num(p.days)}</td><td class="n">${p.accelDays || ''}</td><td>${TE.mdy(TE.parseDate(p.first))}</td><td>${TE.mdy(TE.parseDate(p.last))}</td></tr>`).join('') || '<tr><td colspan="10" class="muted">None.</td></tr>'}
    </tbody></table></div>${pts.length > 400 ? `<div class="small muted">First 400 of ${num(pts.length)}; the HTML export has them all.</div>` : ''}</div>`;
  const rm = regionMap(), edits = S.rgEdit || (S.rgEdit = {});
  const regions = `<details class="card"${rm.size ? '' : ' open'}><summary><b>Regions</b> <span class="small muted">${rm.size ? `${num(rm.size)} clinics assigned` : 'none assigned yet: every clinic shows as Unassigned'}</span></summary>
    <div class="small muted" style="margin:6px 0">The NextGen report has no region, so it comes from the Clinic Regions tab (Location, Region). Type a region beside each location and save.</div>
    <div class="tw"><table><thead><tr><th>Location</th><th>Region</th></tr></thead><tbody>${[...new Set(D.locs.concat([...rm.keys()]))].sort().map(l => `<tr><td>${esc(l)}</td><td><input data-rg="${esc(l)}" value="${esc(edits[l] != null ? edits[l] : rm.get(l) || '')}" placeholder="e.g. Bay Area" style="width:180px"></td></tr>`).join('')}</tbody></table></div>
    <div class="row" style="margin-top:8px"><button class="btn sm primary" data-act="rgSave">Save regions</button></div></details>`;
  return form + crumbs + k + grid + trend + list + regions;
}
async function rgSave(){
  if (S.SE) throw new Error('This is a clinic file from Sohar, so a new tab can’t be added.');
  const m = regionMap(); for (const [l, g] of Object.entries(S.rgEdit || {})){ if (String(g).trim()) m.set(l, String(g).trim()); else m.delete(l); }
  busy(true, 'Saving regions…'); await S.store.writeSheet(SHEETS.rg, [['Location', 'Region']].concat([...m.entries()].sort()), { keepFormat: true }); busy(false);
  S.rgEdit = {}; S.TMA = null; toast('ok', `Saved ${m.size} clinic region${m.size === 1 ? '' : 's'}.`); await reload();
}
// The interactive report: every patient-day (LASFIR, MRN, payer, clinic, region, device), and the same grouping and drill-down as the
// pane (TA.tmsPivot is copied in as is). Opens in any browser, nothing to install. LASFIR codes and MRNs: MHS OneDrive or SharePoint only.
function tmsReportHtml(){
  const t = tmsState(), D = tmsData();
  const data = JSON.stringify(D.recs.map(r => [r.k, r.code, r.mrn, r.date, r.month, r.week, r.loc, r.region, r.payer, r.device, r.n, r.accel])).replace(/</g, '\\u003c');
  const css = `:root{--bg:#F3F4F1;--s:#fff;--s2:#E9EBE6;--s3:#F7F8F5;--ink:#1B211F;--mu:#66706B;--ac:#1E6B59;--acs:#DDEDE6;--wa:#8F5400;--was:#FAE9CF}
*{box-sizing:border-box}body{font:14px/1.45 "IBM Plex Sans","Segoe UI",system-ui,sans-serif;background:var(--bg);color:var(--ink);margin:0;padding:24px;font-variant-numeric:tabular-nums}
h1{font-size:24px;margin:0 0 2px;letter-spacing:-.02em}.sub{color:var(--mu);margin:0 0 16px}.card{background:var(--s);border-radius:16px;box-shadow:0 1px 2px rgba(16,24,20,.05),0 12px 32px -14px rgba(16,24,20,.14);padding:16px 18px;margin:0 0 14px}
.bar{display:flex;gap:10px;flex-wrap:wrap;align-items:end}label{display:flex;flex-direction:column;font-size:12px;color:var(--mu);gap:3px}select,input{font:inherit;border:1.5px solid var(--s2);border-radius:10px;padding:6px 10px;background:var(--s);color:var(--ink)}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;margin:0 0 14px}.kpi{background:var(--s);border-radius:14px;box-shadow:0 1px 2px rgba(16,24,20,.05),0 12px 32px -14px rgba(16,24,20,.14);padding:12px 14px}.kpi .l{color:var(--mu);font-size:13px}.kpi .v{font-size:24px;font-weight:600}.kpi .s{color:var(--mu);font-size:12.5px}
.crumbs{display:flex;gap:6px;flex-wrap:wrap;align-items:center;margin:0 0 12px}.chip{border:0;border-radius:12px;padding:3px 10px;font:600 12.5px/1.4 inherit;background:var(--s2);color:var(--ink);cursor:pointer}.chip.on{background:var(--acs);color:var(--ac)}.chip.w{background:var(--was);color:var(--wa);cursor:default}
table{border-collapse:collapse;width:100%;font-size:13px}th,td{padding:6px 8px;border-bottom:1px solid var(--s2);text-align:left;white-space:nowrap}th{color:var(--mu);font-weight:600;cursor:pointer;user-select:none}td.n,th.n{text-align:right}
tr.click{cursor:pointer}tr.click:hover td{background:var(--s3)}tr.tot td{border-top:2px solid var(--s2)}.barc{position:relative}.barc i{position:absolute;left:0;top:4px;bottom:4px;background:var(--acs);border-radius:4px;z-index:0}.barc span{position:relative}
.tw{overflow:auto;max-height:560px}h2{font-size:15px;margin:0 0 10px}.muted{color:var(--mu);font-size:12.5px}@media print{body{background:#fff;padding:0}.card,.kpi{box-shadow:none;border:1px solid var(--s2)}.bar,#q{display:none}.tw{max-height:none}}`;
  const js = `const F=['k','code','mrn','date','month','week','loc','region','payer','device','n','accel'];const RECS=${data}.map(a=>Object.fromEntries(F.map((f,i)=>[f,a[i]])));
const tmsPivot=${TA.tmsPivot.toString()};
const DIMS=${JSON.stringify(TA.TMS_DIMS)};const ORDER=${JSON.stringify(TMS_ORDER)};
const st={by:${JSON.stringify(t.by)},trend:${JSON.stringify(t.trend)},drill:${JSON.stringify(t.drill)},q:''};
const $=s=>document.querySelector(s),esc=s=>String(s==null?'':s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'})[c]);
const pct=x=>x==null?'—':Math.round(x*100)+'%',num=x=>Number(x).toLocaleString('en-US'),dn=k=>(DIMS.find(d=>d[0]===k)||[k,k])[1];
const lab=(by,k)=>by==='month'&&/^\\d{4}-\\d{2}$/.test(k)?new Date(+k.slice(0,4),+k.slice(5)-1,1).toLocaleString('en-US',{month:'short',year:'numeric'}):by==='week'&&/^\\d{4}-\\d{2}-\\d{2}$/.test(k)?'Week of '+(+k.slice(5,7))+'/'+(+k.slice(8))+'/'+k.slice(0,4):k;
const filt=()=>Object.fromEntries(st.drill.map(x=>[x.by,x.key]));
function grid(P,by){const mx=Math.max(1,...P.rows.map(r=>r.treatments));return '<div class="tw"><table><thead><tr><th>'+esc(dn(by))+'</th><th class="n">Patients</th><th class="n">Accelerated</th><th class="n">% of patients</th><th class="n">Treatments</th><th class="n">On accelerated days</th><th class="n">% of treatments</th><th class="n">Share of patients</th><th class="n">Share of treatments</th></tr></thead><tbody>'+
P.rows.map(r=>'<tr class="click" data-by="'+by+'" data-v="'+esc(r.key)+'"><td><b>'+esc(lab(by,r.key))+'</b></td><td class="n">'+num(r.patients)+'</td><td class="n">'+num(r.accelPatients)+'</td><td class="n">'+(r.accelPatients?pct(r.accelPtShare):'—')+'</td><td class="n barc"><i style="width:'+Math.round(r.treatments/mx*100)+'%"></i><span>'+num(r.treatments)+'</span></td><td class="n">'+num(r.accelTreatments)+'</td><td class="n">'+(r.accelTreatments?pct(r.accelTxShare):'—')+'</td><td class="n">'+pct(r.ptShare)+'</td><td class="n">'+pct(r.txShare)+'</td></tr>').join('')+
(P.rows.length>1?'<tr class="tot"><td><b>Total</b></td><td class="n"><b>'+num(P.total.patients)+'</b></td><td class="n"><b>'+num(P.total.accelPatients)+'</b></td><td class="n">'+pct(P.total.accelPtShare)+'</td><td class="n"><b>'+num(P.total.treatments)+'</b></td><td class="n"><b>'+num(P.total.accelTreatments)+'</b></td><td class="n">'+pct(P.total.accelTxShare)+'</td><td></td><td></td></tr>':'')+'</tbody></table></div>';}
function patients(){const f=filt(),fk=Object.keys(f),m=new Map();for(const r of RECS){if(!fk.every(k=>String(r[k])===String(f[k])))continue;let p=m.get(r.k);if(!p){p={code:r.code,mrn:r.mrn,pay:new Set(),loc:new Set(),dev:new Set(),tx:0,days:0,ad:0,first:r.date,last:r.date};m.set(r.k,p);}p.pay.add(r.payer);p.loc.add(r.loc);p.dev.add(r.device);p.tx+=r.n;p.days++;p.ad+=r.accel;if(r.date<p.first)p.first=r.date;if(r.date>p.last)p.last=r.date;}
return [...m.values()].sort((a,b)=>b.ad-a.ad||b.tx-a.tx||a.code.localeCompare(b.code));}
function draw(){const used=st.drill.map(x=>x.by);if(used.includes(st.by))st.by=ORDER.find(k=>!used.includes(k))||st.by;const P=tmsPivot(RECS,st.by,filt()),T=P.total;
$('#by').innerHTML=DIMS.filter(d=>!used.includes(d[0])).map(d=>'<option value="'+d[0]+'"'+(d[0]===st.by?' selected':'')+'>'+d[1]+'</option>').join('');$('#trend').value=st.trend;
$('#crumbs').innerHTML=['<button class="chip'+(st.drill.length?'':' on')+'" data-i="0">All TMS</button>'].concat(st.drill.map((x,i)=>'<button class="chip'+(i===st.drill.length-1?' on':'')+'" data-i="'+(i+1)+'">'+esc(dn(x.by))+': '+esc(lab(x.by,x.key))+'</button>')).join(' › ');
$('#kpis').innerHTML=[['Treatments',num(T.treatments),num(T.accelTreatments)+' on accelerated days ('+pct(T.accelTxShare)+')'],['Unique patients',num(T.patients),num(T.accelPatients)+' accelerated ('+pct(T.accelPtShare)+')'],['Treatments a patient',T.patients?(T.treatments/T.patients).toFixed(1):'—',num(T.days)+' patient-days'],['Accelerated days',num(T.accelDays),'2+ treatments in a day']].map(k=>'<div class="kpi"><div class="l">'+k[0]+'</div><div class="v">'+k[1]+'</div><div class="s">'+k[2]+'</div></div>').join('');
$('#g1h').textContent='By '+dn(st.by).toLowerCase();$('#g1').innerHTML=grid(P,st.by);
const tr=used.includes(st.trend);$('#trc').style.display=tr?'none':'';if(!tr){$('#g2h').textContent=st.trend==='month'?'Month over month':'Week over week';$('#g2').innerHTML=grid(tmsPivot(RECS,st.trend,filt()),st.trend);}
const q=st.q.toLowerCase(),ps=patients().filter(p=>!q||[p.code,p.mrn,...p.pay,...p.loc,...p.dev].join(' ').toLowerCase().includes(q));
$('#pn').textContent=ps.length;$('#pl').innerHTML='<table><thead><tr><th>Patient</th><th>MRN</th><th>Payer</th><th>Clinic</th><th>Device</th><th class="n">Treatments</th><th class="n">Days</th><th class="n">Accelerated days</th><th>First</th><th>Last</th></tr></thead><tbody>'+ps.map(p=>'<tr><td>'+esc(p.code)+(p.ad?' <span class="chip w">Accelerated</span>':'')+'</td><td>'+esc(p.mrn)+'</td><td>'+esc([...p.pay].join(', '))+'</td><td>'+esc([...p.loc].join(', '))+'</td><td>'+esc([...p.dev].join(', '))+'</td><td class="n">'+p.tx+'</td><td class="n">'+p.days+'</td><td class="n">'+(p.ad||'')+'</td><td>'+p.first+'</td><td>'+p.last+'</td></tr>').join('')+'</tbody></table>';}
document.addEventListener('click',e=>{const r=e.target.closest('tr.click');if(r){st.drill.push({by:r.dataset.by,key:r.dataset.v});draw();scrollTo(0,0);return;}const c=e.target.closest('#crumbs .chip');if(c){st.drill=st.drill.slice(0,+c.dataset.i);draw();return;}
const h=e.target.closest('#pl th');if(h){const t=h.closest('table'),i=[...h.parentNode.children].indexOf(h),b=t.tBodies[0],rs=[...b.rows],d=h.dataset.d==='a'?'d':'a';h.dataset.d=d;rs.sort((x,y)=>{const a=x.cells[i].textContent,c2=y.cells[i].textContent,na=parseFloat(a),nc=parseFloat(c2);const v=!isNaN(na)&&!isNaN(nc)?na-nc:a.localeCompare(c2);return d==='a'?v:-v});rs.forEach(x=>b.appendChild(x));}});
$('#by').onchange=e=>{st.by=e.target.value;draw();};$('#trend').onchange=e=>{st.trend=e.target.value;draw();};$('#q').oninput=e=>{st.q=e.target.value;draw();};draw();`;
  const range = `${t.from ? TE.mdy(TE.parseDate(t.from)) : 'start'} – ${t.to ? TE.mdy(TE.parseDate(t.to)) : 'end'}`;
  return `<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>TMS access ${stamp()}</title><style>${css}</style></head><body>
<h1>TMS access</h1><p class="sub">${esc(range)} · ${esc({ booked: 'booked (not cancelled)', kept: 'kept', upcoming: 'upcoming' }[t.status])} treatments · made ${esc(TE.mdy(TE.todaySerial()))}${S.name ? ' by ' + esc(S.name) : ''} · Clinic Template Tool ${esc(APP_VERSION)}. Has LASFIR codes and MRNs: MHS OneDrive or SharePoint only.</p>
<div class="card bar"><label>Group by<select id="by"></select></label><label>Trend<select id="trend"><option value="month">Month over month</option><option value="week">Week over week</option></select></label><span class="muted" style="flex:1">Click any row to drill in; the chips step back.</span></div>
<div class="crumbs" id="crumbs"></div><div class="kpis" id="kpis"></div>
<div class="card"><h2 id="g1h"></h2><div id="g1"></div><p class="muted">Accelerated: 2 or more TMS treatments for one patient on one day. Shares are of everything in the breadcrumb; a patient in two months or under two payers counts in each.</p></div>
<div class="card" id="trc"><h2 id="g2h"></h2><div id="g2"></div></div>
<div class="card"><h2>Patients (<span id="pn"></span>)</h2><input id="q" placeholder="Filter by LASFIR, MRN, payer, clinic or device" style="width:100%;margin:0 0 8px"><div class="tw" id="pl"></div></div>
<script>${js}<\/script></body></html>`;
}

// ---------- template builder ----------
function vBuilder(){
  const R = ptoR(), C = S.C, b = S.bd || (S.bd = { prov: '', weeks: 12, low: 35, toType: '', hours: 4, mode: 'convert', from: '', conv: '', vpw: '', chairs: '', eff: '' });
  const withTpl = provList(R).filter(x => R.tByProv.has(x));
  if (!b.prov && withTpl.length) b.prov = withTpl[0];
  const head = `<div class="card"><div class="small muted" style="margin-bottom:8px">Build a baseline from how each template slot was actually used, by weekday and time, against the mix of visits by service line and visit type. Then plan growth: add hours of a slot type (say, interventional) and see which slots convert, what the other service lines lose, and what has to grow to keep the new time full.</div>
    <div class="filters" style="padding:0"><label>Provider<select data-bd="prov">${withTpl.map(x => optOf(x, b.prov)).join('')}</select></label>
    <label>Look back (weeks)<select data-bd="weeks">${[4, 8, 12, 16, 26].map(w => optOf(w, b.weeks)).join('')}</select></label>
    <label>Low use at or under (%)<input type="number" min="0" max="100" data-bd="low" value="${esc(b.low)}" style="width:80px"></label></div></div>`;
  if (!C) return head + needPatients();
  if (!b.prov) return head + '<div class="card"><div class="msg info">No template grids link to a provider yet.</div></div>';
  const B = S.BD = TB.baseline(R, { prov: b.prov, weeks: +b.weeks || 12, lowUse: (+b.low || 0) / 100, vs: C.v.list, rc: C.rc });
  if (B.error) return head + `<div class="card"><div class="msg bad">${esc(B.error)}</div></div>`;
  // growth inputs, pre-filled from the funnel (consult -> start) and cadence (visits a patient a week)
  const clin = [...R.stMap.values()].filter(t => t.kind === 'clinical').map(t => t.type);
  if (!b.toType) b.toType = clin.find(t => /esk|mt|interventional|ivk/i.test(t)) || clin[0] || '';
  const G = b.hours ? S.GR = TB.growth(R, B, { toType: b.toType, hours: +b.hours, mode: b.mode, from: b.from, conv: b.conv !== '' ? (+b.conv) / 100 : defConv(b.prov, b.toType, B), visitsPerPtWk: +b.vpw || defVpw(b.toType, B, C), chairs: +b.chairs || 0, others: othersAt(R, b.prov, b.toType), contract: provContract(b.prov) }) : null;
  const k = `<div class="kpis">${kpi('Clinical', B.clinicalHrs.toFixed(1) + ' hrs', 'a week on the template')}${kpi('Admin', B.adminHrs.toFixed(1) + ' hrs', provContract(b.prov).admin != null ? `contract ${provContract(b.prov).admin} hrs` : 'a week')}
    ${kpi('Low-use time', B.convertibleHrs.toFixed(1) + ' hrs', `filled ${b.low}% or less over ${B.weeks} weeks`)}${kpi('Kept visits', num(B.keptTotal), `last ${B.weeks} weeks`)}</div>`;
  const mix = `<div class="card"><h2>Mix: what the template offers, what was kept, what patients need</h2><div class="tw"><table><thead><tr><th>Service line</th><th class="n">Slots a week</th><th class="n">Only this line</th><th class="n">Hours</th><th class="n">Kept a week</th><th class="n">Share of kept</th><th class="n">Need a week</th><th class="n">Use</th>${G && !G.error ? '<th class="n">Slots after</th><th class="n">Use after</th>' : ''}</tr></thead><tbody>
    ${(G && !G.error ? G.after : B.mix).map(m => `<tr><td>${esc(m.bucket)}${m.interventional ? ' ' + pillOf('info', 'Interventional') : ''}</td><td class="n">${num(m.slotsAny)}</td><td class="n">${num(m.slotsOnly)}</td><td class="n">${m.hoursAny.toFixed(1)}</td><td class="n">${m.keptWk.toFixed(1)}</td>${barCell(m.keptShare, 1, pct(m.keptShare))}<td class="n">${m.needWk ? m.needWk.toFixed(1) : '—'}</td><td class="n">${pct(m.slotsAny ? m.keptWk / m.slotsAny : null)}</td>${G && !G.error ? `<td class="n">${num(m.slotsAfter)}${m.gain ? ` <span class="chip ok">+${m.gain}</span>` : m.lost ? ` <span class="chip warn">−${m.lost}</span>` : ''}</td><td class="n">${pct(m.utilAfter)}${m.short ? ' ' + pillOf('bad', 'short') : ''}</td>` : ''}</tr>`).join('')}
    </tbody></table></div><div class="small muted" style="margin-top:6px">Slots a week: template slots whose type takes the line (flex slots count for each line they take). Need a week: patients in care with this provider × 7 ÷ their usual return interval (Cadence).</div></div>`;
  const grid = builderGrid(B, G && !G.error ? G : null);
  const gform = `<div class="card"><h2>Growth and conversion</h2><div class="filters" style="padding:0">
    <label>Slot type to add<select data-bd="toType">${clin.map(t => optOf(t, b.toType)).join('')}</select></label>
    <label>Hours a week<input type="number" min="0" step="0.5" data-bd="hours" value="${esc(b.hours)}" style="width:80px"></label>
    <label>How<select data-bd="mode">${optOf('convert', b.mode, 'Convert existing slots')}${optOf('add', b.mode, 'Add new hours')}</select></label>
    ${b.mode === 'add' ? '' : `<label>Take from<select data-bd="from">${optOf('', b.from, 'Lowest use first')}${B.mix.map(m => optOf(m.bucket, b.from)).join('')}</select></label>`}
    <label>Consult → start (%)<input type="number" min="0" max="100" data-bd="conv" value="${esc(b.conv)}" placeholder="${(() => { const c = defConv(b.prov, b.toType, B); return c ? Math.round(c * 100) : 'Funnel'; })()}" style="width:90px"></label>
    <label>Visits / patient / week<input type="number" min="0" step="0.5" data-bd="vpw" value="${esc(b.vpw)}" placeholder="${defVpw(b.toType, B, C).toFixed(1)}" style="width:90px"></label>
    <label>Chairs (optional)<input type="number" min="0" data-bd="chairs" value="${esc(b.chairs)}" style="width:80px"></label></div>
    ${G && G.error ? `<div class="msg bad">${esc(G.error)}</div>` : G ? `
    <div class="kpis" style="margin-top:12px">${kpi('Adds', `${G.hours.toFixed(1)} hrs`, `${num(G.slotsAdded)} ${esc(G.toType)} slots a week`)}${kpi('Converts', num(G.picks.length), 'slots (emptiest first)')}
      ${kpi('Visits displaced', Object.values(G.displaced).reduce((n, x) => n + x, 0).toFixed(1), 'a week, at past use')}${kpi('Patients to fill it', G.patients.toFixed(1), `in ${esc(G.target)}`)}</div>
    ${G.flags.length ? `<h3>What to plan for</h3><ul class="ins">${G.flags.map(f => `<li>${f.bad ? pillOf('bad', 'Bottleneck') : pillOf('warn', 'Watch')} <b>${esc(f.what)}</b><br><span class="small muted">${esc(f.why)}</span></li>`).join('')}</ul>` : ''}
    ${G.picks.length ? `<h3>Slots to convert</h3><div class="tw" style="max-height:300px"><table><thead><tr><th>Day</th><th>Time</th><th>Now</th><th>Becomes</th><th class="n">Used</th><th>What filled it</th></tr></thead><tbody>${G.picks.map(c => `<tr><td>${TE.DAYS[c.dow]}</td><td>${TE.hhmm(c.min)}</td><td>${esc(c.type)}</td><td>${esc(G.toType)}</td><td class="n">${pct(c.fill)}</td><td class="small">${esc(Object.entries(c.mix).map(([k, v]) => `${k} ${v}`).join(', ') || '—')}</td></tr>`).join('')}</tbody></table></div>` : ''}
    <div class="row" style="margin-top:10px"><label class="small muted">Effective from<input type="date" data-bd="eff" value="${esc(b.eff)}" style="margin-left:6px"></label><button class="btn primary" data-act="bdProposal">Save as a proposal tab</button></div>
    <div class="small muted" style="margin-top:6px">The proposal is written as a “TA Proposal …” tab in the template layout, so it doesn’t change anything yet. To make it the provider’s template from that date, rename the tab without “TA ” (it becomes a revision with that Effective From).</div>` : ''}</div>`;
  return head + k + gform + grid + mix;
}
function provContract(n){ const p = (S.data.prov || []).find(x => x.name === n); return { clinical: p && p.clinical != null ? p.clinical : null, admin: p && p.admin != null ? p.admin : null }; }
function defConv(prov, type, B){
  const C = S.C; if (!C || !C.fun) return null; const st = TE.slotTypeOf(ptoR().stMap, type);
  const lines = [...B.samples.entries()].filter(([, s]) => TE.accepts(st, s)).map(([k]) => k);
  const r = C.fun.find(x => x.prov === prov && lines.includes(x.sl) && x.rate != null) || C.fun.find(x => lines.includes(x.sl) && x.rate != null);
  return r ? r.rate : null;
}
function defVpw(type, B, C){
  const st = TE.slotTypeOf(ptoR().stMap, type); const lines = [...B.samples.entries()].filter(([, s]) => TE.accepts(st, s)).map(([k]) => k);
  const r = C.cad.rows.find(x => x.prov === 'All providers' && lines.includes(x.bucket) && x.median);
  return r ? Math.max(0.25, Math.round(7 / r.median * 4) / 4) : 1;
}
function othersAt(R, prov, type){
  const m = new Map(); for (const [p, list] of R.tByProv){ if (p === prov) continue; const t = TB.versionOn(R, p, R.asOf); if (!t) continue; for (const c of t.slots) if (String(c.type).toLowerCase() === String(type).toLowerCase()){ const k = c.dow + '|' + c.min; m.set(k, (m.get(k) || 0) + 1); } }
  return m;
}
// the week as a grid: each slot's type, how full it ran, and (with a plan) what it becomes
function builderGrid(B, G){
  const cells = G ? G.proposed : B.cells; const days = [...new Set(cells.map(c => c.dow))].sort(); const times = [...new Set(cells.map(c => c.min))].sort((a, b) => a - b);
  const at = (d, m) => cells.find(c => c.dow === d && c.min === m);
  const tile = c => { if (!c) return '<td></td>'; const f = c.fill;
    const bg = c.kind !== 'clinical' ? 'var(--surface-3)' : f == null ? 'transparent' : `color-mix(in srgb,var(--accent) ${Math.round(8 + f * 40)}%,var(--surface))`;
    return `<td class="bcell${c.changed ? ' chg' : ''}${c.convertible && !c.changed ? ' low' : ''}" style="background:${bg}" data-tip="${esc(`${c.was ? c.was + ' → ' : ''}${c.type} · used ${f == null ? '—' : Math.round(f * 100) + '%'} of ${c.n}${c.dominant ? ' · mostly ' + c.dominant : ''}`)}"><b>${esc(c.type)}</b><small>${c.kind === 'clinical' ? (f == null ? '—' : pct(f)) + (c.dominant ? ' · ' + esc(c.dominant) : '') : ''}</small></td>`; };
  return `<div class="card"><h2>${G ? 'Proposed week' : 'Baseline week'} <span class="chip mute">${esc(B.tpl.label)}${B.tpl.effFrom != null ? ' · from ' + TE.mdy(B.tpl.effFrom) : ''}</span><span class="sp"></span><span class="small muted">${G ? 'Outlined: converted' : 'Dashed: low use'} · shade: how full it ran</span></h2>
    <div class="tw"><table class="bgrid"><thead><tr><th>Time</th>${days.map(d => `<th>${TE.DAYS[d].slice(0, 3)}</th>`).join('')}</tr></thead><tbody>
    ${times.map(m => `<tr><td class="small muted">${TE.hhmm(m)}</td>${days.map(d => tile(at(d, m))).join('')}</tr>`).join('')}</tbody></table></div></div>`;
}
async function bdProposal(){
  const B = S.BD, G = S.GR; if (!B || !G || G.error) return;
  if (S.SE) throw new Error('This is a clinic file from Sohar, so a new tab can’t be added.');
  const t = B.tpl, days = [1, 2, 3, 4, 5].filter(d => G.proposed.some(c => c.dow === d)), times = [...new Set(G.proposed.map(c => c.min))].sort((a, b) => a - b);
  const eff = TE.parseDate(S.bd.eff) || TE.todaySerial();
  const label = t.label || B.prov.split(',')[0];
  const aoa = [[`${label} (proposal: +${G.hours.toFixed(1)} hrs ${G.toType})`], ['Effective From:', eff], ['Location:', t.location || ''], ['Last Modified:', TE.todaySerial()], ['Provider:'].concat(days.map(() => label)), ['Time'].concat(days.map(d => TE.DAYS[d]))]
    .concat(times.map(m => [TE.hhmm(m)].concat(days.map(d => { const c = G.proposed.find(x => x.dow === d && x.min === m); return c ? c.type : ''; }))))
    .concat([[], ['Changes'], ['Day', 'Time', 'Was', 'Becomes', 'Used']].concat(G.picks.map(c => [TE.DAYS[c.dow], TE.hhmm(c.min), c.type, G.toType, Math.round((c.fill || 0) * 100) + '%'])));
  const name = ('TA Proposal ' + label).slice(0, 31);
  busy(true, 'Writing the proposal…'); await S.store.writeSheet(name, aoa, { numFmt: { 1: 'm/d/yyyy' } }); busy(false);
  toast('ok', `Wrote “${name}”. Rename it without “TA ” to make it ${label}’s template from ${TE.mdy(eff)}.`, 9000);
}

// ---------- contract check ----------
function vContract(){
  const R = ptoR(), K = S.CK, V = S.EXV || (S.EXV = exValidation());
  const edits = S.ck || (S.ck = {});
  const rowsP = provList(R).filter(p => R.tByProv.has(p));
  const val = (p, k) => edits[p + '|' + k] != null ? edits[p + '|' + k] : (provContract(p)[k] ?? '');
  const byProv = new Map((K ? K.rows : []).map(r => [r.prov, r]));
  const table = `<div class="card"><h2>Contracted hours a week <span class="sp"></span><button class="btn sm primary" data-act="ckSave"${Object.keys(edits).length ? '' : ' disabled'}>Save to Providers tab</button></h2>
    <div class="tw"><table><thead><tr><th>Provider</th><th class="n">Clinical (contract)</th><th class="n">Admin (contract)</th><th class="n">Template clinical</th><th class="n">Template admin</th><th>Next weeks (clinical / admin / off)</th><th>Flags</th></tr></thead><tbody>
    ${rowsP.map(p => { const r = byProv.get(p); const t = TB.versionOn(R, p, R.asOf); const mins = f => t ? t.slots.filter(f).reduce((n, c) => n + c.len, 0) / 60 : null;
      const tc = r ? r.tplClinical : mins(c => TE.slotTypeOf(R.stMap, c.type).kind === 'clinical'), ta = r ? r.tplAdmin : mins(c => TE.slotTypeOf(R.stMap, c.type).kind !== 'clinical' && /admin/i.test(c.type));
      return `<tr><td>${esc(p)}</td><td class="n"><input type="number" step="0.5" min="0" data-ck="${esc(p)}|clinical" value="${esc(val(p, 'clinical'))}" style="width:70px"></td><td class="n"><input type="number" step="0.5" min="0" data-ck="${esc(p)}|admin" value="${esc(val(p, 'admin'))}" style="width:70px"></td>
      <td class="n">${tc == null ? '—' : tc.toFixed(1)}</td><td class="n">${ta == null ? '—' : ta.toFixed(1)}</td>
      <td class="small">${r ? r.weeks.map(w => `<span class="chip ${w.adminShort || w.clinicalOver ? 'bad' : w.off ? 'warn' : 'mute'}" data-tip="${esc(`Week of ${TE.mdy(w.week)}: ${w.clinical.toFixed(1)} clinical, ${w.admin.toFixed(1)} admin${w.owedAdmin != null ? ` (${w.owedAdmin.toFixed(1)} owed)` : ''}, ${w.off.toFixed(1)} off`)}">${TE.mdy(w.week).replace(/\/\d+$/, '')}</span>`).join(' ') : '<span class="muted">Set contract hours</span>'}</td>
      <td>${r && r.flags.length ? pillOf(r.flags.some(f => f.bad) ? 'bad' : 'warn', `${r.flags.length} flag${r.flags.length === 1 ? '' : 's'}`) : r ? pillOf('ok', 'OK') : ''}</td></tr>`; }).join('')}
    </tbody></table></div><div class="small muted" style="margin-top:6px">Template hours are the template in force today; the weeks apply time off, call-outs, closures and admin-time exceptions. A week with days off owes admin in proportion to the days worked. Contract hours are saved on the Providers tab (Clinical hrs/wk, Admin hrs/wk).</div></div>`;
  const flags = (K ? K.flags : []).map(f => `<li>${pillOf(f.bad ? 'bad' : 'warn', f.prov.split(',')[0])} <b>${esc(f.what)}</b><br><span class="small muted">${esc(f.why)}</span></li>`);
  const exFlags = V ? V.rows.filter(r => r.e.to >= asOfSerial() && !['validated', 'ok', 'n/a'].includes(r.state)).map(r => `<li>${pillOf(TX.STATE_PILL[r.state][0], (r.e.closed ? 'Clinic' : r.e.provider.split(',')[0]))} <b>${esc(r.e.type)} ${esc(TX.datesText(r.e))}: ${esc(TX.STATE_PILL[r.state][1])}</b><br><span class="small muted">${esc(TX.STATE_PILL[r.state][2])}</span></li>`) : [];
  const orph = V ? V.orphans.map(g => `<li>${pillOf('bad', g.prov.split(',')[0])} <b>PTO in NextGen ${TE.mdy(g.from)}${g.to !== g.from ? ' – ' + TE.mdy(g.to) : ''} isn’t entered here</b><br><span class="small muted">Add it under Time off & closures so it’s planned for and exported.</span></li>`) : [];
  const fl = `<div class="card"><h2>Flags <span class="chip ${flags.length + exFlags.length + orph.length ? 'bad' : 'ok'}">${num(flags.length + exFlags.length + orph.length)}</span><span class="sp"></span><button class="btn sm" data-act="expTimeOff">Export time off</button></h2>
    ${flags.length + exFlags.length + orph.length ? `<ul class="ins">${flags.concat(exFlags, orph).join('')}</ul>` : '<div class="small muted">Nothing to flag: templates match contracts, and every time off entered is submitted and in NextGen.</div>'}
    <div class="small muted" style="margin-top:6px">Time off stays flagged until it’s submitted (Rippling, for now marked by hand) and NextGen shows the PTO. Export time off gives every exception with the template hours it takes, for payroll or a Rippling check.</div></div>`;
  return fl + table;
}
async function ckSave(){
  const edits = S.ck || {}; if (!Object.keys(edits).length) return;
  const prov = S.data.prov.map(p => Object.assign({}, p));
  for (const [k, v] of Object.entries(edits)){ const [name, f] = [k.slice(0, k.lastIndexOf('|')), k.slice(k.lastIndexOf('|') + 1)]; let p = prov.find(x => x.name === name); if (!p){ p = { name, label: '', cred: TE.credentialOf(name), include: '' }; prov.push(p); } p[f] = v === '' ? null : +v; }
  busy(true, 'Writing Providers…');
  await S.store.writeSheet(SHEETS.prov, [['NextGen provider', 'Template label', 'Credential', 'Include', 'Clinical hrs/wk', 'Admin hrs/wk']].concat(prov.map(p => [p.name, p.label, p.cred, p.include ?? '', p.clinical ?? '', p.admin ?? ''])), { keepFormat: true });
  busy(false); S.ck = {}; toast('ok', 'Saved contract hours on the Providers tab.'); await reload();
}

// ---------- call-outs & waitlist ----------
const CO_CLS = { 'To reschedule': 'warn', Rescheduled: 'ok', 'Cancelled (call-out)': 'mute', Unsuccessful: 'bad', Waitlisted: 'info' };
function vCallouts(){
  const X = S.CO; const show = S.coShow || 'open';
  if (!X) return '<div class="card"><div class="msg info">Add a provider’s time off or call-out under Time off & closures; the visits it displaces show here.</div></div>';
  const items = X.items.filter(i => show === 'all' ? true : show === 'open' ? (i.status === 'To reschedule' || i.status === 'Unsuccessful') : i.status === show);
  const k = `<div class="kpis">${kpi('To reschedule', num(X.items.filter(i => i.status === 'To reschedule').length), 'displaced, no new visit yet', 'coOpen')}${kpi('Unsuccessful', num(X.failed), 'attempts that didn’t reach or rebook')}
    ${kpi('Rescheduled', num(X.rescheduled), `${num(X.confirmed)} confirmed in NextGen${X.unconfirmed ? `, <b>${num(X.unconfirmed)} not yet</b>` : ''}`)}${kpi('Cancelled', num(X.cancelled), 'because of the call-out')}${kpi('Waitlisted', num(X.waitlisted), 'want sooner or another day')}</div>`;
  const chips = ['open', 'To reschedule', 'Unsuccessful', 'Rescheduled', 'Cancelled (call-out)', 'Waitlisted', 'all'].map(s => `<button class="chip ${s === show ? 'info' : 'mute'}" data-act="coShow" data-v="${esc(s)}" aria-pressed="${s === show}">${esc(s === 'open' ? 'Needs action' : s === 'all' ? 'All' : s)}</button>`).join('');
  const row = i => `<tr><td>${code(i.code)}${i.status === 'Rescheduled' ? ' ' + pillOf('info', 'Call-out', 'Rescheduled because of a provider call-out') : ''}</td>
    <td>${ptoWhen(i.date, i.start)}<div class="small muted">${esc(i.prov.split(',')[0])} · ${esc(i.event)}</div></td>
    <td class="small">${typePill(i.e)} ${esc(TX.datesText(i.e))}</td>
    <td>${pillOf(i.ngStatus === 'Cancelled' ? 'mute' : i.ngStatus === 'Expected' ? 'warn' : 'mute', i.ngStatus === 'Expected' ? 'Still booked' : i.ngStatus, 'Status on the NextGen report')}</td>
    <td><select data-co="${esc(i.key)}">${TO.CO_STATUS.map(s => optOf(s, i.status)).join('')}</select></td>
    <td class="n">${num(i.attempts)} <button class="btn sm" data-act="coTry" data-k="${esc(i.key)}" data-tip="Log an attempt that didn’t reach the patient or rebook">+1</button></td>
    <td class="small">${i.newDate != null ? `${ptoWhen(i.newDate, i.newTime)}${i.newProv ? ' · ' + esc(i.newProv.split(',')[0]) : ''} ${i.confirmed ? pillOf('ok', 'In NextGen') : pillOf('warn', 'Not on NextGen yet', 'Shows as confirmed once a NextGen report has the new visit')}` : i.rebook ? `<span class="muted">Looks rebooked:</span> ${ptoWhen(i.rebook.date, i.rebook.start)} <button class="btn sm" data-act="coUse" data-k="${esc(i.key)}">Use</button>` : ''}</td>
    <td><button class="btn sm" data-act="coNote" data-k="${esc(i.key)}">${i.note ? 'Note ✓' : 'Note'}</button> <button class="btn sm" data-act="coWl" data-k="${esc(i.key)}">Waitlist</button></td></tr>`;
  const list = `<div class="card"><h2>Visits displaced by time off and call-outs <span class="sp"></span><button class="btn sm" data-act="copyCo">Copy list</button></h2><div class="chips">${chips}</div>
    <div class="tw" style="max-height:520px"><table><thead><tr><th>Patient</th><th>Visit</th><th>Because of</th><th>NextGen</th><th>Status</th><th class="n">Attempts</th><th>New visit</th><th></th></tr></thead><tbody>
    ${items.map(row).join('') || '<tr><td colspan="8" class="muted">Nothing here.</td></tr>'}</tbody></table></div>
    <div class="small muted" style="margin-top:6px">Every visit an exception covers (time off, call-outs, closures): still booked, or cancelled after the exception was entered. A visit the patient booked afterwards in the same service line shows as “Looks rebooked”; a reschedule shows as confirmed once the NextGen report has the new visit. Changes save on the Call-out Tracker tab (LASFIR and MRN only).</div></div>`;
  return k + list + waitlistHTML();
}
function waitlistHTML(){
  const f = S.wlf || (S.wlf = { code: '', mrn: '', prov: '', visit: '', current: '', days: [], tod: 'Any', earliest: '', latest: '', reason: 'Sooner', note: '' });
  const R = ptoR(); const events = [...new Set(R.appts.filter(a => a.kind === 'pt').map(a => a.event))].sort();
  const dayBtns = [1, 2, 3, 4, 5].map(d => `<button class="chip ${f.days.includes(d) ? 'info' : 'mute'}" data-act="wlDay" data-v="${d}" aria-pressed="${f.days.includes(d)}">${TO.DAY3[d]}</button>`).join('');
  const form = `<div class="card"><h2>Waitlist: sooner or preferred times</h2><div class="filters" style="padding:0">
    <label>LASFIR<input data-wlf="code" value="${esc(f.code)}" style="width:90px;text-transform:uppercase" maxlength="6"></label><label>MRN<input data-wlf="mrn" value="${esc(f.mrn)}" style="width:100px"></label>
    <label>Provider<select data-wlf="prov">${optOf('', f.prov, 'Anyone')}${provList(R).filter(x => R.tByProv.has(x)).map(x => optOf(x, f.prov)).join('')}</select></label>
    <label>Visit<select data-wlf="visit">${optOf('', f.visit, 'Pick a visit type')}${events.map(e => optOf(e, f.visit)).join('')}</select></label>
    <label>Current visit<input type="date" data-wlf="current" value="${esc(f.current)}"></label></div>
    <div class="filters" style="padding:8px 0 0"><label>Days<span class="chips" style="margin:0">${dayBtns}</span></label><label>Time of day<select data-wlf="tod">${['Any', 'AM', 'PM'].map(x => optOf(x, f.tod)).join('')}</select></label>
    <label>Earliest<input type="date" data-wlf="earliest" value="${esc(f.earliest)}"></label><label>Latest<input type="date" data-wlf="latest" value="${esc(f.latest)}"></label>
    <label>Reason<select data-wlf="reason">${['Sooner', 'Call-out', 'Preferred day/time'].map(x => optOf(x, f.reason)).join('')}</select></label>
    <label style="flex:1;min-width:140px">Note<input data-wlf="note" value="${esc(f.note)}"></label></div>
    <div class="row" style="margin-top:10px"><button class="btn primary" data-act="wlAdd">Add to waitlist</button></div></div>`;
  const M = S.WLM || [];
  const list = `<div class="card"><h2>Waiting <span class="chip mute">${num(M.length)}</span></h2><div class="tw"><table><thead><tr><th>Patient</th><th>Wants</th><th>Visit</th><th>Openings that fit</th><th>Status</th><th></th></tr></thead><tbody>
    ${M.map(({ w, hits }) => `<tr><td>${code(w.code)}<div class="small muted">${esc(w.mrn)}</div></td><td class="small">${esc(w.reason)}${w.current != null ? ` · before ${TE.mdy(w.current)}` : ''}<br>${w.days.length ? esc(w.days.map(d => TO.DAY3[d]).join(', ')) : 'Any day'} · ${esc(w.tod)}${w.prov ? ' · ' + esc(w.prov.split(',')[0]) : ''}</td><td class="small">${esc(w.visit || w.sl)}</td>
      <td class="small">${hits.length ? hits.map(s => `${ptoWhen(s.date, s.min)} · ${esc(s.prov.split(',')[0])}${s.same ? '' : ' ' + pillOf('mute', 'other provider')}`).join('<br>') : '<span class="muted">No opening yet</span>'}</td>
      <td>${pillOf(w.status === 'Offered' ? 'info' : 'warn', w.status)}</td><td style="white-space:nowrap"><button class="btn sm" data-act="wlSet" data-id="${esc(w.id)}" data-v="Offered">Offered</button> <button class="btn sm" data-act="wlSet" data-id="${esc(w.id)}" data-v="Booked">Booked</button> <button class="btn sm" data-act="wlSet" data-id="${esc(w.id)}" data-v="Removed" aria-label="Remove">✕</button></td></tr>`).join('') || '<tr><td colspan="6" class="muted">Nobody is waiting.</td></tr>'}
    </tbody></table></div><div class="small muted" style="margin-top:6px">Openings: open template slots that take the visit, on their days and time of day, between earliest and latest, before their current visit; their provider first. Saved on the Waitlist tab (LASFIR and MRN only).</div></div>`;
  return form + list;
}
async function coSet(key, ch, msg){
  const d = S.data; const map = TO.readTracker(d.coRows); const i = S.CO.items.find(x => x.key === key); if (!i) return;
  if (S.SE && !d.coRows.length) throw new Error('This is a clinic file from Sohar, so a new tab can’t be added.');
  const cur = map.get(key) || { key, exId: i.e.id, code: i.code, mrn: i.mrn, prov: i.prov, date: i.date, time: i.start, event: i.event, status: i.status, attempts: i.attempts, newDate: i.newDate, newTime: i.newTime, newProv: i.newProv, note: i.note };
  map.set(key, Object.assign(cur, ch, { by: S.name || '', when: new Date().toISOString() }));
  busy(true, 'Saving…'); await S.store.writeSheet(SHEETS.co, TO.trackerRows(map), { keepFormat: true, numFmt: { 5: 'm/d/yyyy', 11: 'm/d/yyyy' } }); busy(false);
  if (msg) toast('ok', msg); await reload();
}
async function wlWrite(list, msg){
  if (S.SE && !S.data.wlRows.length) throw new Error('This is a clinic file from Sohar, so a new tab can’t be added.');
  busy(true, 'Saving the waitlist…'); await S.store.writeSheet(SHEETS.wl, TO.waitlistRows(list), { keepFormat: true, numFmt: { 6: 'm/d/yyyy', 9: 'm/d/yyyy', 10: 'm/d/yyyy', 13: 'm/d/yyyy' } }); busy(false);
  toast('ok', msg); await reload();
}
async function wlAdd(){
  const f = S.wlf, code = String(f.code || '').trim().toUpperCase();
  if (!/^[A-Z]{2,6}$/.test(code)) throw new Error('Enter the patient’s LASFIR code (first 3 letters of the last name, then of the first).');
  if (!f.visit) throw new Error('Pick the visit type.');
  const P = s => s ? TE.parseDate(s) : null;
  const c = TE.classify(ptoR().ref, f.visit);
  const w = { id: 'w' + Date.now().toString(36), code, mrn: String(f.mrn || '').trim(), prov: f.prov, visit: f.visit, sl: String(c.sl || '').split(',')[0], current: P(f.current), days: f.days.slice().sort(), tod: f.tod, earliest: P(f.earliest), latest: P(f.latest), reason: f.reason, status: 'Waiting', added: TE.todaySerial(), by: S.name || '', note: f.note };
  S.wlf = null; await wlWrite(S.WL.concat([w]), `Added ${code} to the waitlist.`);
}
function coWlFrom(key){
  const i = S.CO.items.find(x => x.key === key); if (!i) return;
  S.wlf = { code: i.code, mrn: i.mrn || '', prov: i.prov, visit: i.event, current: TE.iso(i.newDate ?? i.date), days: [], tod: 'Any', earliest: '', latest: '', reason: 'Call-out', note: '' };
  render(); const el = document.querySelector('[data-wlf="code"]'); if (el && el.scrollIntoView) el.scrollIntoView({ block: 'center' });
}
function coNoteDialog(key){
  const i = S.CO.items.find(x => x.key === key); if (!i) return;
  openModal(`<h2>Note for ${esc(i.code)}</h2><div class="small muted">${ptoWhen(i.date, i.start)} · ${esc(i.prov)}</div><label class="fld">Note (no names)<textarea id="coNoteText">${esc(i.note)}</textarea></label>
    <div class="row"><button class="btn primary" data-act="coNoteSave" data-k="${esc(key)}">Save</button><button class="btn" data-act="close">Cancel</button></div>`, '#coNoteText');
}
async function copyTable(title, cols, rows, okMsg){
  const th = 'style="background:#1E6B59;color:#fff;text-align:left;padding:6px 8px;font-family:Aptos,Calibri,Arial,sans-serif;border:1px solid #ccc;font-size:12px"';
  const td = 'style="padding:6px 8px;font-family:Aptos,Calibri,Arial,sans-serif;border:1px solid #ccc;font-size:12px;vertical-align:top"';
  const html = `<p style="margin:0 0 6px;font-family:Aptos,Calibri,Arial,sans-serif"><b>${esc(title)}</b> (${rows.length})</p><table style="border-collapse:collapse"><tr>${cols.map(c => `<th ${th}>${esc(c[0])}</th>`).join('')}</tr>${rows.map(r => `<tr>${cols.map(c => `<td ${td}>${esc(c[1](r))}</td>`).join('')}</tr>`).join('')}</table>`;
  const text = `${title}\n${cols.map(c => c[0]).join('\t')}\n${rows.map(r => cols.map(c => c[1](r)).join('\t')).join('\n')}\n`;
  try { if (navigator.clipboard && window.ClipboardItem){ await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([text], { type: 'text/plain' }) })]); toast('ok', okMsg); return; } } catch {}
  const box = document.createElement('div'); box.contentEditable = 'true'; box.style.cssText = 'position:fixed;left:-9999px;top:0'; box.innerHTML = html; document.body.appendChild(box);
  const rg = document.createRange(); rg.selectNodeContents(box); const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(rg);
  let ok = false; try { ok = document.execCommand('copy'); } catch {}
  sel.removeAllRanges(); box.remove(); toast(ok ? 'ok' : 'bad', ok ? okMsg : 'Couldn’t copy here.');
}

// ---------- export report (the IVK Access tool's three outputs: Excel, interactive HTML, print / PDF) ----------
// Sections: access demand, 3NA, template mix (when the builder has a provider), time off & closures, call-outs, waitlist,
// TMS same-day. Patients are LASFIR and MRN only: MHS OneDrive or SharePoint, never email outside MHS.
function reportSections(){
  const R = ptoR(), out = [];
  const A = S.DM || (S.C ? TA.demand(R, S.C, S.dm || {}) : null);
  if (A) out.push({ title: 'Access demand', cols: ['Week of', 'Template slots', 'Booked', 'Open', 'Closed', 'Projected need', 'Open − need', 'Scheduled through', 'Consults', 'Starts'], rows: A.rows.map(r => [TE.mdy(r.week), r.slots, r.booked, r.open, r.closed, r.need, r.gap, r.through == null ? '' : Math.round(r.through * 100) + '%', r.consults, r.starts]) });
  out.push({ title: '3NA', cols: ['Provider', 'Slot type', 'Next available (days)', '3NA (days)', 'Open slots ahead'], rows: R.threeNa.map(x => [x.prov, x.type, x.next ?? '', x.third ?? '', x.open]) });
  if (S.BD && !S.BD.error) out.push({ title: `Template mix: ${S.BD.prov}`, cols: ['Service line', 'Slots a week', 'Only this line', 'Hours', 'Kept a week', 'Share of kept', 'Need a week'], rows: S.BD.mix.map(m => [m.bucket, m.slotsAny, m.slotsOnly, m.hoursAny.toFixed(1), m.keptWk.toFixed(1), Math.round(m.keptShare * 100) + '%', m.needWk.toFixed(1)]) });
  const V = S.EXV || exValidation();
  if (V) out.push({ title: 'Time off & closures', cols: ['Provider', 'Type', 'Dates', 'Time', 'Coverage', 'Status', 'NextGen'], rows: V.rows.map(r => [r.e.closed ? 'Clinic closed' : r.e.provider, r.e.type, TX.datesText(r.e), TX.windowText(r.e), r.e.cov || '', r.e.status, (TX.STATE_PILL[r.state] || [0, r.state])[1]]) });
  if (S.CO) out.push({ title: 'Call-outs', cols: ['LASFIR', 'MRN', 'Visit', 'Provider', 'Because of', 'Status', 'Attempts', 'New visit', 'In NextGen'], rows: S.CO.items.map(i => [i.code, i.mrn, ptoWhen(i.date, i.start), i.prov, `${i.e.type} ${TX.datesText(i.e)}`, i.status, i.attempts, i.newDate != null ? ptoWhen(i.newDate, i.newTime) : '', i.newDate != null ? (i.confirmed ? 'Yes' : 'Not yet') : '']) });
  if (S.WLM && S.WLM.length) out.push({ title: 'Waitlist', cols: ['LASFIR', 'MRN', 'Visit', 'Wants', 'Openings that fit'], rows: S.WLM.map(({ w, hits }) => [w.code, w.mrn, w.visit, `${w.reason} ${w.days.map(d => TO.DAY3[d]).join('/')} ${w.tod}`, hits.map(s => ptoWhen(s.date, s.min)).join('; ')]) });
  const TM = TA.tmsAccess(S.data.ap.rows, S.data.ref, { asOf: R.asOf, region: regionMap() });
  if (TM.recs.length){ const P = TA.tmsPivot(TM.recs, 'loc', {}); out.push({ title: 'TMS access by clinic', cols: ['Clinic', 'Patients', 'Accelerated patients', '% of patients', 'Treatments', 'On accelerated days', '% of treatments'], rows: P.rows.map(r => [r.key, r.patients, r.accelPatients, Math.round((r.accelPtShare || 0) * 100) + '%', r.treatments, r.accelTreatments, Math.round((r.accelTxShare || 0) * 100) + '%']) }); }
  return out;
}
function download(name, blob){ const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000); }
const stamp = () => TE.iso(TE.todaySerial());
async function exportXlsx(){
  if (!(await loadXLSX())) throw new Error('Couldn’t load the Excel writer.');
  const wb = XLSX.utils.book_new();
  for (const s of reportSections()) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([s.cols].concat(s.rows)), s.title.replace(/[\\/?*[\]:]/g, '').slice(0, 31));
  download(`Access report ${stamp()}.xlsx`, new Blob([XLSX.write(wb, { type: 'array', bookType: 'xlsx' })], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  toast('ok', 'Saved the report. It has LASFIR codes and MRNs: keep it in MHS OneDrive or SharePoint.', 8000);
}
function reportHtml(print){
  const secs = reportSections();
  const css = `body{font:14px/1.45 "IBM Plex Sans",Segoe UI,system-ui,sans-serif;background:#F3F4F1;color:#1B211F;margin:0;padding:24px}h1{font-size:24px;margin:0 0 4px}.sub{color:#66706B;margin:0 0 18px}
details{background:#fff;border-radius:14px;box-shadow:0 1px 2px rgba(16,24,20,.05),0 12px 32px -14px rgba(16,24,20,.14);margin:0 0 14px;padding:12px 16px}summary{font-weight:600;cursor:pointer;font-size:15px}
table{border-collapse:collapse;width:100%;margin-top:8px;font-size:13px}th,td{padding:5px 8px;border-bottom:1px solid #E9EBE6;text-align:left;white-space:nowrap}th{color:#66706B;cursor:pointer;user-select:none}th:hover{color:#1E6B59}
input.f{width:100%;box-sizing:border-box;border:1.5px solid #E9EBE6;border-radius:8px;padding:5px 8px;margin-top:8px}.n{text-align:right}@media print{body{background:#fff;padding:0}details{box-shadow:none;break-inside:avoid}input.f{display:none}}`;
  const js = `document.querySelectorAll('table').forEach(t=>{const th=[...t.querySelectorAll('th')];th.forEach((h,i)=>h.onclick=()=>{const b=t.tBodies[0],r=[...b.rows],d=h.dataset.d==='a'?'d':'a';th.forEach(x=>delete x.dataset.d);h.dataset.d=d;r.sort((x,y)=>{const a=x.cells[i].textContent,c=y.cells[i].textContent,na=parseFloat(a),nc=parseFloat(c);const v=!isNaN(na)&&!isNaN(nc)?na-nc:a.localeCompare(c);return d==='a'?v:-v});r.forEach(x=>b.appendChild(x))});});
document.querySelectorAll('input.f').forEach(i=>i.oninput=()=>{const q=i.value.toLowerCase();i.nextElementSibling.querySelectorAll('tbody tr').forEach(r=>r.style.display=r.textContent.toLowerCase().includes(q)?'':'none')});${print ? 'window.onload=()=>setTimeout(()=>window.print(),300);' : ''}`;
  return `<!doctype html><html><head><meta charset="utf-8"><title>Access report ${stamp()}</title><style>${css}</style></head><body><h1>Access report</h1><p class="sub">Clinic Template Tool ${esc(APP_VERSION)} · as of ${TE.mdy(ptoR().asOf)} · ${esc(S.name || '')}. LASFIR codes and MRNs only: MHS OneDrive or SharePoint.</p>
  ${secs.map(s => `<details open><summary>${esc(s.title)} (${s.rows.length})</summary>${print ? '' : '<input class="f" placeholder="Filter this table">'}<table><thead><tr>${s.cols.map(c => `<th>${esc(c)}</th>`).join('')}</tr></thead><tbody>${s.rows.map(r => `<tr>${r.map(v => `<td${typeof v === 'number' ? ' class="n"' : ''}>${esc(v)}</td>`).join('')}</tr>`).join('')}</tbody></table></details>`).join('')}
  <script>${js}<\/script></body></html>`;
}
function exportHtml(print){ download(`Access report ${stamp()}${print ? ' (print)' : ''}.html`, new Blob([reportHtml(print)], { type: 'text/html' })); toast('ok', print ? 'Saved. Open it in a browser; it opens the print box (pick Save as PDF, landscape).' : 'Saved. Open it in any browser: sort, filter and fold each table.', 8000); }
async function exportTimeOff(){
  if (!(await loadXLSX())) throw new Error('Couldn’t load the Excel writer.');
  const R = ptoR(), V = S.EXV || exValidation();
  const hrs = e => R.slots.filter(s => s.ex && s.ex.id === e.id).reduce((n, s) => n + s.len, 0) / 60;
  const rows = (V ? V.rows : []).map(r => [r.e.closed ? 'Clinic closed' : r.e.provider, r.e.type, r.e.from, r.e.to, TX.windowText(r.e), Math.round(hrs(r.e) * 100) / 100, r.e.cov || '', r.e.status, r.e.submitted ?? '', (TX.STATE_PILL[r.state] || [0, r.state])[1], r.e.note || '']);
  const ws = XLSX.utils.aoa_to_sheet([['Provider', 'Type', 'From', 'To', 'Time', 'Template hours', 'Coverage', 'Status', 'Submitted', 'NextGen', 'Note']].concat(rows));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Time off');
  download(`Time off ${stamp()}.xlsx`, new Blob([XLSX.write(wb, { type: 'array', bookType: 'xlsx' })], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  toast('ok', 'Saved Time off (no patient data).');
}

function payerCard(){
  const d = S.data, pr = d.payerRules;
  if (!pr) return '';
  if (pr.error) return `<div class="card"><h2>Esketamine payer rules</h2><div class="msg bad">${esc(pr.error)}</div></div>`;
  if (!d.ap.has.payer) return `<div class="card"><h2>Esketamine payer rules</h2><div class="msg info">Add <b>Payer Name</b> to the NextGen report so each ESK visit can be checked against the Payer Credential Rules tab.</div></div>`;
  const P = S.P; if (!P) return '';
  const t = r => `${TE.mdy(r.date)} ${TE.hhmm(r.start)}`;
  const B = { approved: ['ok', 'Approved'], 'not approved': ['warn', 'Not approved'], pending: ['mute', 'Pending'], unknown: ['mute', '—'] };
  const vis = rows => `<div class="tw" style="max-height:360px"><table><thead><tr><th>Visit</th><th>Patient</th><th>Provider</th><th>Cred</th><th>Event</th><th>Payer</th><th>Problem</th></tr></thead><tbody>${rows.slice(0, 300).map(r => `<tr><td>${t(r)}</td><td>${r.code ? esc(r.code) : ''}</td><td>${esc(r.prov)}</td><td>${esc(r.cred)}</td><td>${esc(r.event)}</td><td>${esc(r.payer)}</td><td class="small">${esc(r.why)}</td></tr>`).join('')}</tbody></table></div>`;
  return `<div class="card"><h2>Esketamine payer rules <span class="chip mute">${num(P.rows.length)} ESK visits checked</span></h2>
    ${P.upcoming.length ? `<h3>Upcoming visits the payer won’t pay this provider for (${num(P.upcoming.length)})</h3>${vis(P.upcoming)}<div class="small muted">Move these to a provider the payer allows, or confirm with billing.</div>` : '<div class="msg ok">Every upcoming ESK visit is booked with a credential the payer allows (or the payer isn’t on the list).</div>'}
    ${P.unclear.length ? `<div class="small muted" style="margin-top:6px">${num(P.unclear.length)} upcoming visits match a payer with different rules by state (for example Anthem CA and WA) and the clinic name doesn’t say which. Add the state to the clinic name, or check those by hand.</div>` : ''}
    ${P.past.length ? `<h3>Past visits in the range outside the payer’s rules (${num(P.past.length)})</h3>${vis(P.past)}` : ''}
    <h3>By payer</h3><div class="tw" style="max-height:360px"><table><thead><tr><th>Payer on the report</th><th>Rule</th><th class="n">ESK visits</th><th class="n">With an MD</th><th class="n">With an NP</th><th>NP may bill</th><th>Besse</th><th class="n">Outside the rules</th></tr></thead><tbody>
    ${P.byPayer.map(g => `<tr><td>${esc(g.payer)}</td><td>${g.rule ? esc(g.ambiguous ? g.rule + ' (state?)' : g.rule) : '<span class="muted">Not on the list</span>'}</td><td class="n">${num(g.visits)}</td><td class="n">${num(g.md)}</td><td class="n">${num(g.np)}</td><td class="small">${esc(g.npSteps || '')}</td><td>${g.rule ? `<span class="chip ${B[g.besse][0]}">${B[g.besse][1]}</span>` : ''}</td><td class="n">${g.blocked ? `<span class="chip bad">${num(g.blocked)}</span>` : '0'}</td></tr>`).join('')}
    </tbody></table></div>
    <div class="small muted" style="margin-top:6px">From the Payer Credential Rules tab (Setup). ESK visits on providers only; chairs carry no credential. The NextGen list can’t tell a first treatment from later dosing, so dosing visits are checked as observation unless the event name says “first”. A blank Besse cell shows as pending.</div></div>`;
}

function rateTable(rows, label, showLead){
  const R = S.R; const max = Math.max(1, ...rows.map(r => r.aAll));
  return `<div class="tw"><table><thead><tr><th>${label}</th><th class="n">Visits</th><th class="n">Kept</th><th class="n">No-show</th><th class="n">Cancel</th><th class="n">Late cx</th>${showLead ? '<th class="n">Median lead</th>' : ''}</tr></thead><tbody>
  ${rows.map(r => `<tr><td>${esc(r.key)}</td>${barCell(r.aAll, max, num(r.aAll))}<td class="n">${num(r.aKept)}</td><td class="n">${pct(r.nsRate, 1)}</td><td class="n">${pct(r.cxRate, 1)}</td><td class="n">${R.hasLate ? pct(r.lcRate, 1) : '—'}</td>${showLead ? `<td class="n">${r.leadMed == null ? '—' : days(Math.round(r.leadMed))}</td>` : ''}</tr>`).join('')}</tbody></table></div>`;
}
function vVisits(){
  const R = S.R, lead = R.hasBooked;
  const srt = a => a.filter(r => r.aAll).sort((x, y) => y.aAll - x.aAll);
  const hrs = R.byHour.filter(h => typeof h.key === 'number' && h.aAll).sort((a, b) => a.key - b.key).map(h => Object.assign({}, h, { key: TE.hourLabel(h.key) }));
  const dws = [1, 2, 3, 4, 5, 6, 0].map(d => R.byDow.find(x => x.key === TE.DAYS[d])).filter(x => x && x.aAll);
  return `<div class="cols"><div class="card"><h2>By service line</h2>${rateTable(srt(R.bySL), 'Service line', lead)}</div><div class="card"><h2>By visit class</h2>${rateTable(srt(R.byClass), 'Event class', lead)}</div></div>
  <div class="card"><h2>By appointment type</h2>${rateTable(srt(R.byEvent), 'Event', lead)}</div>
  <div class="cols"><div class="card"><h2>By day of week</h2>${rateTable(dws, 'Day', lead)}</div><div class="card"><h2>By start time</h2>${rateTable(hrs, 'Hour', lead)}</div></div>
  <div class="small muted">Providers only (chairs and rooms are left out). Rates use past dates in the range. ${lead ? 'Lead time = days from booking to the visit.' : 'Add Created Date to the report to see lead time.'}</div>`;
}
function vImpact(){
  const R = S.R;
  const byP = new Map(); for (const e of R.exceptions){ const k = e.prov; const x = byP.get(k) || { blocked: 0, lunch: 0, off: 0, noday: 0, dbl: 0, min: 0, days: new Set() }; if (/Lunch/.test(e.why)) x.lunch++; if (/^In |Runs into/.test(e.why)) x.blocked++; if (/Outside template hours/.test(e.why)) x.off++; if (/No template that day/.test(e.why)) x.noday++; if (/Double-booked/.test(e.why)) x.dbl++; x.min += e.min || 0; x.days.add(e.date); byP.set(k, x); }
  const provs = [...R.tByProv.keys()].filter(p => !S.f.prov || p === S.f.prov);
  const kept = p => (R.byProv.find(x => x.key === p) || {}).aKept || 0;
  const whys = ['', 'In Lunch', 'In Admin', 'In Meeting', 'Runs into', 'Outside template hours', 'No template that day', 'Double-booked'];
  const ex = R.exceptions.filter(e => !S.impactWhy || e.why.includes(S.impactWhy));
  return `<div class="card"><h2>How much the schedule leans on the provider</h2><div class="tw"><table><thead><tr><th>Provider</th><th class="n">Kept visits</th><th class="n">In admin / lunch / meeting</th><th class="n">…of those in lunch</th><th class="n">Outside template hours</th><th class="n">On a non-template day</th><th class="n">Double-booked</th><th class="n">Extra hours</th><th class="n">Days affected</th></tr></thead><tbody>
    ${provs.map(p => { const x = byP.get(p) || { blocked: 0, lunch: 0, off: 0, noday: 0, dbl: 0, min: 0, days: new Set() }; return `<tr><td>${esc(p)}</td><td class="n">${num(kept(p))}</td><td class="n">${num(x.blocked)}</td><td class="n">${num(x.lunch)}</td><td class="n">${num(x.off)}</td><td class="n">${num(x.noday)}</td><td class="n">${num(x.dbl)}</td><td class="n">${(x.min / 60).toFixed(1)}</td><td class="n">${num(x.days.size)}</td></tr>`; }).join('')}
    </tbody></table></div><div class="small muted" style="margin-top:6px">Kept, expected and no-show visits on past dates. Extra hours = visit minutes that fall in blocked time or outside the template.</div></div>
  <div class="card"><h2>Visits outside the template <span class="sp"></span><select data-act="impactWhy">${whys.map(w => `<option value="${esc(w)}"${w === S.impactWhy ? ' selected' : ''}>${w || 'All reasons'}</option>`).join('')}</select></h2>
    <div class="tw" style="max-height:480px"><table><thead><tr><th>Date</th><th>Time</th><th>Provider</th><th>Event</th><th>Status</th><th>Why</th></tr></thead><tbody>${ex.slice(0, 400).map(e => `<tr><td>${TE.mdy(e.date)}</td><td>${TE.hhmm(e.time)}</td><td>${esc(e.prov)}</td><td>${esc(e.event)}</td><td>${esc(e.status)}</td><td>${esc(e.why)}</td></tr>`).join('') || '<tr><td colspan="6" class="muted">None in this range.</td></tr>'}</tbody></table></div>
    ${ex.length > 400 ? `<div class="small muted">Showing 400 of ${num(ex.length)}. Write report tabs for the full list.</div>` : ''}</div>`;
}
function vTrends(){
  const R = S.R; const wk = R.byWeek.filter(w => w.key >= R.from && w.key + 6 <= R.to && (w.supply || w.aAll));   // whole weeks only; a partial first or last week skews every rate
  const P = f => wk.map(w => ({ x: TE.mdy(w.key), y: f(w), sub: `${num(w.supply)} slots · ${num(w.aAll)} visits` }));
  return `<div class="card"><h2>Weekly trends</h2><div class="charts">
    ${lineChart('c1', 'Filled %', P(w => w.fill), v => pct(v), 1)}
    ${lineChart('c2', 'Template fit %', P(w => w.fit), v => pct(v), 1)}
    ${lineChart('c3', 'No-show rate', P(w => w.nsRate), v => pct(v, 1))}
    ${lineChart('c4', 'Cancel rate', P(w => w.cxRate), v => pct(v, 1))}
    ${R.hasLate ? lineChart('c5', 'Late cancel rate', P(w => w.lcRate), v => pct(v, 1)) : ''}
    ${lineChart('c6', 'Kept visits', P(w => w.aKept), v => num(v))}
    ${lineChart('c7', 'Visits outside template', P(w => w.inBlocked + w.offTemplate), v => num(v))}
  </div><div class="small muted" style="margin-top:6px">Whole weeks only (Sunday to Saturday) inside the From–To range. Hover a chart for the week’s value. Filters above apply.</div></div>`;
}
// ---------- Clinic Eligibility (central Sohar's file for one clinic; patients as LASFIR + MRN only) ----------
const PILL_CHIP = { red: 'bad', amber: 'warn', blue: 'info', grey: 'mute' };
const PILL_BY_LABEL = new Map(SR.PILLS.map(p => [p.label, p]));
const pillChip = l => `<span class="chip ${PILL_CHIP[(PILL_BY_LABEL.get(l) || {}).color] || 'mute'}">${esc(l)}</span>`;
const splitList = (s, sep) => String(s ?? '').split(sep).map(x => x.trim()).filter(Boolean);
const money = v => { const n = parseFloat(String(v ?? '').replace(/[$,]/g, '')); return isNaN(n) ? null : n; };
const usd = v => { const n = money(v); return n == null ? '' : '$' + n.toLocaleString('en-US', { maximumFractionDigits: 0 }); };
const seTag = r => r.LASFIR ? esc(r.LASFIR) : '<span class="muted">(no name)</span>';
const seId = r => esc(SC.idLabel(r) || 'No MRN');
const seWhen = s => { const d = new Date(s); return isNaN(d) ? '' : d.toLocaleString('en-US', { month: 'numeric', day: 'numeric', hour: 'numeric', minute: '2-digit' }); };
const SEV_WORD = { high: 'Action', medium: 'Check' };
// Sohar status codes and the Payer Map's "Choose in NextGen" in words front-desk staff can act on
function plainStatus(s){
  const t = String(s || '').trim();
  if (!t || t === 'Not in Sohar file') return 'Not checked yet';
  if (/^complete\.eligible/i.test(t)) return 'Eligible';
  if (/^complete\.ineligible/i.test(t)) return 'Not eligible';
  if (/^pending/i.test(t)) return 'Pending';
  const e = t.match(/^error\.?([^(\s]*)/i); if (e) return `Error${e[1] ? `: ${e[1].replace(/[._]+/g, ' ')}` : ''}`;
  if (/^coverage found/i.test(t)) return 'Insurance found';
  if (/^no coverage/i.test(t)) return 'No insurance found';
  return t;
}
function plainChoose(c){
  const s = String(c || ''); const m = s.match(/^Not in Payer Map: (.*?)(?: \([^)]*\))?$/);
  if (m) return `Insurance found: ${esc(m[1])}. Ask billing which NextGen plan to pick.`;
  return /^One of: /.test(s) ? `Choose one of: ${esc(s.slice(8))}` : `Choose “${esc(s)}”`;
}
// deductible / OOP meter: share met, then what is left
function meterBar(total, remaining, status){
  if (status === 'None') return '<span class="muted">None</span>';
  const t = money(total), r = money(remaining);
  if (t == null || r == null || t <= 0) return status ? esc(status) : '';
  const f = Math.max(0, Math.min(1, (t - r) / t));
  return `<span class="meter" role="img" aria-label="${pct(f)} met"><i style="width:${Math.round(f * 100)}%"></i></span> ${status === 'Met' ? '<b style="color:var(--ok)">Met</b>' : `${esc(usd(r))} left`} <span class="muted">of ${esc(usd(t))}</span>`;
}
const mcls = s => s === 'Met' ? 'met' : s === 'Approaching' ? 'appr' : '';
function seTaskMap(){ const T = new Map(); for (const t of S.E.tasks){ const k = String(t['Task Key'] || '').split('|')[0]; if (!T.has(k)) T.set(k, []); T.get(k).push(t); } return T; }
const seOpen = (r, T) => (T.get(r.key) || []).filter(t => t.clinic && !t.Done);
// Action / Check lines for a card: flag items (per-visit repeats collapsed, as in Sohar), then the admin's build review
function seItems(r){
  const rv = S.E.review.filter(x => x.MRN === r.key && x.Severity !== 'Low');
  const flags = SR.collapseFlags(rv.filter(x => x.Source === 'Flag').map(x => ({ code: x.Issue, label: x.Pill, severity: String(x.Severity).toLowerCase(), detail: x.Detail, appt: { date: x['Appt Date'], event: x.Event, rendering: x.Rendering } })));
  return flags.concat(rv.filter(x => x.Source === 'Build').map(x => ({ severity: String(x.Severity).toLowerCase(), detail: x.Detail ? `${x.Issue}: ${x.Detail}` : x.Issue })));
}
function seHeadHTML(){
  const m = S.SE.meta, run = SC.parseDate(m['Run Date']); const age = run ? Math.round((SC.parseDate(new Date()) - run) / 864e5) : 0;
  return `<div class="filters"><span class="small"><b>Clinic Eligibility</b> · ${esc(m.Location)} · data from ${esc(m['Run Date'])}</span>${age > 7 ? `<span class="chip warn">${num(age)} days old: ask the admin for a new file</span>` : ''}</div>`;
}
const seErrCard = () => `<div class="card"><h2>Clinic Eligibility</h2><div class="msg bad">Couldn’t work out the list: ${esc(S.Eerr)}</div></div>`;
function vEligibility(){
  if (S.Eerr || !S.E) return seErrCard();
  const rows = S.E.rows, T = seTaskMap();
  const count = new Map(); for (const r of rows) for (const l of splitList(r.Pills, ';')) count.set(l, (count.get(l) || 0) + 1);
  const withTasks = rows.filter(r => seOpen(r, T).length).length;
  if (S.sePill && !(S.sePill === 'tasks' ? withTasks : count.has(S.sePill))) S.sePill = '';
  const chip = (v, label, n, cls) => `<button class="chip ${cls}" data-act="sePill" data-v="${esc(v)}" aria-pressed="${S.sePill === v}">${esc(label)} ${num(n)}</button>`;
  return `<div class="card"><h2>Eligibility <span class="chip mute">${num(rows.length)} patients</span></h2>
    <div class="small muted">Everyone with a visit booked here (patients from other clinics too), soonest first. Do the tasks before the visit. Your ticks, re-verify requests and notes are saved on the Clinic Work tab, and the admin picks them up from your clinic’s folder.</div>
    <div class="chips">${chip('', 'All', rows.length, 'mute')}${withTasks ? chip('tasks', 'Has tasks', withTasks, 'warn') : ''}${SR.PILLS.filter(p => count.has(p.label)).map(p => chip(p.label, p.label, count.get(p.label), PILL_CHIP[p.color] || 'mute')).join('')}</div>
    <input type="search" class="sesearch" data-act="seQ" value="${esc(S.seQ)}" placeholder="Search LASFIR or MRN" aria-label="Search LASFIR or MRN"></div>
  ${lookupCardHTML()}
  <div id="seList">${seListHTML(T)}</div>`;
}
function seListHTML(T = seTaskMap()){
  const q = S.seQ.trim().toLowerCase();
  const rows = S.E.rows.filter(r => (!S.sePill || (S.sePill === 'tasks' ? seOpen(r, T).length : splitList(r.Pills, ';').includes(S.sePill))) && (!q || [r.LASFIR, r.MRN].some(v => String(v || '').toLowerCase().includes(q))));
  if (!rows.length) return `<div class="card small muted">${S.E.rows.length ? 'No one matches this filter.' : 'No upcoming patients in this file. Ask the admin for a new one.'}</div>`;
  const days = new Map(); for (const r of rows){ const d = r['Next Appt'] || 'No date'; if (!days.has(d)) days.set(d, []); days.get(d).push(r); }
  const wd = s => { const d = SC.parseDate(s); return d ? d.toLocaleDateString('en-US', { weekday: 'short', timeZone: 'UTC' }) + ' ' : ''; };
  return `<div class="ptgrid">${[...days].map(([d, rs]) => `<h3 class="day">${esc(wd(d) + d)} <span class="chip mute">${rs.length}</span></h3>${rs.map(r => ptCard(r, T)).join('')}`).join('')}</div>`;
}
function ptCard(r, T){
  const pills = splitList(r.Pills, ';'); const shown = pills.includes('Kaiser/VA MM no auth') ? pills.filter(l => l !== 'Kaiser/VA MM') : pills;   // the filter category only repeats it
  const high = pills.some(l => (PILL_BY_LABEL.get(l) || {}).severity === 'high');
  const items = seItems(r), notes = splitList(r.Notes, '|');
  const tasks = T.get(r.key) || [], mine = tasks.filter(t => t.clinic), adminOpen = tasks.filter(t => !t.clinic && !t.Done).length;
  const note = S.E.notes.get(r.key);
  const ver = r['Verified Date'] ? `Verified ${esc(r['Verified Date'])}${r['Days Since Verified'] !== '' ? ` (${esc(days(+r['Days Since Verified']))} ago)` : ''}` : 'Not verified in Sohar yet';
  const ben = [['Deductible', r.Deductible, r['Deductible Remaining'], r['Deductible Status']], ['OOP max', r['OOP Max'], r['OOP Remaining'], r['OOP Status']]]
    .map(([l, t, rem, s]) => { const b = meterBar(t, rem, s); return b ? `<div class="mrow ${mcls(s)}"><span class="ml">${l}</span>${b}</div>` : ''; }).join('');
  const k = esc(r.key);
  return `<div class="card pt${high ? ' hi' : ''}">
    <div class="pt-h"><span class="muted">${esc(r['Next Time'])}</span><b>${seTag(r)}</b><span class="small muted">${seId(r)}</span></div>
    <div class="small">${esc([r['Next Event'], r['Next Provider']].filter(Boolean).join(' · '))}</div>
    ${shown.length ? `<div class="chips">${shown.map(pillChip).join('')}</div>` : ''}
    <dl><dt>Payer</dt><dd>${esc(r['Primary Payer'] || 'None on file')}${r['Secondary Payer'] ? ` <span class="muted">+ ${esc(r['Secondary Payer'])}</span>` : ''}</dd>
      ${r['Choose in NextGen'] ? `<dt>NextGen</dt><dd>${plainChoose(r['Choose in NextGen'])}</dd>` : ''}
      <dt>Sohar</dt><dd>${esc(plainStatus(r['Sohar Status']))}${r.Plan ? ` · ${esc(r.Plan)}` : ''}<br><span class="small muted">${ver}</span></dd>
      ${r.Copay !== '' || r.Coinsurance !== '' ? `<dt>Copay</dt><dd>${r.Copay !== '' ? esc(usd(r.Copay) || r.Copay) : '—'}${r.Coinsurance !== '' ? ` · coinsurance ${esc(r.Coinsurance)}` : ''}</dd>` : ''}</dl>
    ${ben}
    ${items.length ? `<ul class="items">${items.map(t => `<li class="sev-${esc(t.severity || 'high')}">${SEV_WORD[t.severity] ? `<b>${SEV_WORD[t.severity]}:</b> ` : ''}${esc(t.detail)}</li>`).join('')}</ul>` : ''}
    ${seVisitsHTML(r)}${seMoneyHTML(r)}
    ${mine.map(seTaskHTML).join('')}
    ${adminOpen ? `<div class="small muted">${num(adminOpen)} more task${adminOpen === 1 ? '' : 's'} for the admin.</div>` : ''}
    ${r['Verification Skipped'] || r['Re-verify Anyway'] ? `<div class="msg info small">${r['Verification Skipped'] ? `${esc(r['Verification Skipped'])}, so this patient isn’t on this week’s verification file (next check ${esc(r['Next Check'] || '?')}).` : 'Verified recently.'}
      <label class="ck"><input type="checkbox" data-act="seRv" data-m="${k}"${r['Re-verify Anyway'] ? ' checked' : ''}> Re-verify anyway (new card, or another reason to check)</label></div>` : ''}
    ${note ? `<div class="msg info small"><b>Your note:</b> ${esc(note.Note)} <span class="muted">· ${esc(note.By)}${seWhen(note.When) ? ', ' + esc(seWhen(note.When)) : ''}</span></div>` : ''}
    ${notes.length ? `<details class="more"><summary>Sohar notes (${notes.length})</summary><ul class="items">${notes.map(t => `<li>${esc(t)}</li>`).join('')}</ul></details>` : ''}
    ${seHistoryHTML(r)}
    <div class="pt-act"><button class="btn sm" data-act="seNote" data-m="${k}">${note ? 'Edit note' : 'Add note'}</button>${S.E.appts ? `<button class="btn sm" data-act="seCollect" data-m="${k}">Record a collection</button>` : ''}${lookupReady() ? `<button class="btn sm" data-act="seMore" data-m="${k}">More detail</button>` : ''}</div>
  </div>`;
}
// ---------- 1.2.0: visits here, card on file, OK to collect, desk collections, history ----------
const seWd = s => { const d = SC.parseDate(s); return d ? d.toLocaleDateString('en-US', { weekday: 'short', timeZone: 'UTC' }) : ''; };
function seVisitsHTML(r){
  const list = (S.E.appts || []).filter(a => a.Key === r.key);
  if (!list.length) return '';
  return `<ul class="visits">${list.map(a => { const d = (S.dayByAppt && S.dayByAppt.get(a)) || {};
    const owes = String(d['Est. owes'] || ''), amt = /^\$/.test(owes);
    const line = [owes ? (amt ? `Owes about <b>${esc(owes)}</b>` : esc(owes)) : '', d['Copay activity'] ? esc(d['Copay activity']) : ''].filter(Boolean).join(' · ');
    return `<li><b>${esc(seWd(a.Date))} ${esc(String(a.Date).replace(/\/\d{4}$/, ''))} ${esc(a.Time)}</b> · ${esc(a.Event)}${a.Provider ? ` · ${esc(a.Provider)}` : ''}${line ? `<br><span class="small">${line}</span>` : ''}</li>`; }).join('')}</ul>`;
}
function seMoneyHTML(r){
  if (!S.E.copay) return '';
  const c = S.E.copay.get(r.key) || {}, card = String(c['Card On File'] || ''), ok = String(c['OK to Collect'] || '');
  const k = esc(r.key), on = v => (/^yes$/i.test(ok) ? v === 'Yes' : /^no$/i.test(ok) ? v === 'No' : false);
  const cardChip = /^y/i.test(card) ? '<span class="chip ok">Card on file</span>' : /^n/i.test(card) ? '<span class="chip warn">No card on file</span>' : '<span class="chip mute">Card on file: not checked</span>';
  const who = ok ? `<span class="small muted">${esc(c['Consent By'] || '')}${seWhen(c['Consent When']) ? `, ${esc(seWhen(c['Consent When']))}` : ''}${c.consentFrom === 'admin' && c['Consent Location'] && c['Consent Location'] !== S.SE.meta.Location ? ` at ${esc(c['Consent Location'])}` : ''}</span>` : '';
  return `<div class="money"><div class="chips">${cardChip}</div>
    <div class="row okc" role="group" aria-label="OK to collect the copay for ${esc(r.LASFIR || r.key)}"><span class="small"><b>OK to collect</b> (patient said yes to the copay)</span>
      <button class="chip ${on('Yes') ? 'ok' : 'mute'}" data-act="seOk" data-m="${k}" data-v="Yes" aria-pressed="${on('Yes')}">Yes</button>
      <button class="chip ${on('No') ? 'bad' : 'mute'}" data-act="seOk" data-m="${k}" data-v="No" aria-pressed="${on('No')}">No</button>${who}</div></div>`;
}
function seHistoryHTML(r){
  const h = (S.E.history && S.E.history.get(r.key)) || [];
  if (!h.length) return '';
  const when = v => { const s = String(v || ''); return /T\d/.test(s) ? seWhen(s) : s.replace(/\/\d{4}$/, ''); };
  return `<details class="more"><summary>History (${h.length})</summary><ul class="items hist">${h.map(e => `<li><span class="muted">${esc(when(e.When))}</span> · <b>${esc(e.Kind)}</b>${e.Detail ? ` · ${esc(e.Detail)}` : ''}${e.Amount ? ` · ${esc(SR.money(e.Amount))}` : ''}${e.Location && e.Location !== S.SE.meta.Location ? ` <span class="small muted">(${esc(e.Location)})</span>` : ''}${e.pending ? ` <span class="chip warn">pending</span> <button class="btn sm" data-act="seCollectUndo" data-m="${esc(r.key)}" data-k="${esc(e.workKey)}">Undo</button>` : ''}</li>`).join('')}</ul></details>`;
}
const COLLECT_METHODS = ['Card in LumaPay', 'Card at the desk', 'Cash', 'Check'];
function seCollectDialog(key){
  const r = seRow(key); if (!r.key) return;
  openModal(`<h2>Record a collection · ${seTag(r)} · ${seId(r)}</h2>
    <div class="fld">Amount<input id="seAmt" type="number" min="0.01" step="0.01" inputmode="decimal"></div>
    <div class="fld">How they paid<select id="seMethod">${COLLECT_METHODS.map(m => `<option>${esc(m)}</option>`).join('')}</select></div>
    <div class="fld">Note (optional)<input id="seCollectNote" maxlength="200" placeholder="For example: copay for today"></div>
    <div class="small muted">Saved on the Clinic Work tab and shown as pending until the admin applies it. LASFIR and MRN are enough: don’t type the patient’s name, date of birth or card numbers.</div>
    <div class="row" style="margin-top:12px"><button class="btn primary" data-act="seCollectSave" data-m="${esc(key)}">Save</button><button class="btn" data-act="close">Cancel</button></div>`);
}
async function seCollectSave(key){
  const r = seRow(key), amt = Number(String($('#seAmt').value || '').replace(/[$,\s]/g, ''));
  if (!isFinite(amt) || amt <= 0) throw new Error('Type the amount collected, for example 30 or 30.00.');
  const method = $('#seMethod').value, extra = String($('#seCollectNote').value || '').trim().replace(/\b(?:\d[ -]?){12,19}\b/g, '[card number removed]');
  closeModal();
  await seWrite({ Kind: 'Collected', Key: `${r.key}|${new Date().toISOString()}`, MRN: r.MRN, LASFIR: r.LASFIR, Value: amt.toFixed(2), Note: [method, extra].filter(Boolean).join(' · ') });
}

// ---------- 1.2.0: patient lookup (lookup.js; the only network call, to one flow address) ----------
function lookupCfg(){ try { const v = JSON.parse(LS.get(typeof CTTLookup !== 'undefined' ? CTTLookup.STORE_KEY : 'cttLookup') || 'null'); return v && typeof v === 'object' ? v : null; } catch { return null; } }
function lookupReady(){ return typeof CTTLookup !== 'undefined' && !!CTTLookup.LOOKUP_HOST && !!S.SE && CTTLookup.checkSetup(lookupCfg() || {}).ok; }
function lookupSetupHTML(){
  if (typeof CTTLookup === 'undefined' || !CTTLookup.LOOKUP_HOST) return '';
  const ready = lookupReady();
  return `<h3>Patient lookup</h3><div class="small">${ready ? 'Set up on this computer.' : 'Not set up on this computer.'} The lookup shows a patient who isn’t on this file’s list, or more detail for one who is. The admin sets it up once per computer with the clinic’s own address and key.</div>
    <div class="row" style="margin-top:6px"><button class="btn sm" data-act="lkSetup">${ready ? 'Change' : 'Set up'}</button>${ready ? '<button class="btn sm" data-act="lkForget">Remove from this computer</button>' : ''}</div>`;
}
function lookupSetupDialog(){
  openModal(`<h2>Patient lookup on this computer</h2>
    <div class="fld">Lookup address<input id="lkUrl" type="url" autocomplete="off" spellcheck="false"></div>
    <div class="fld">Clinic key<input id="lkKey" type="password" autocomplete="off" spellcheck="false"></div>
    <div class="small muted">The admin types these. They stay in this browser on this computer only, never in the workbook. Don’t paste them in chat or email.</div>
    <div class="row" style="margin-top:12px"><button class="btn primary" data-act="lkSave">Save</button><button class="btn" data-act="close">Cancel</button></div>`);
}
function lookupSave(){
  const cfg = { url: String($('#lkUrl').value || '').trim(), key: String($('#lkKey').value || '').trim() };
  const ok = CTTLookup.checkSetup(cfg); if (!ok.ok) throw new Error(ok.error);
  LS.set(CTTLookup.STORE_KEY, JSON.stringify(cfg)); closeModal(); toast('ok', 'Patient lookup is set up on this computer.'); render();
}
function lookupCardHTML(){
  if (!lookupReady()) return '';
  return `<div class="card"><h2>Look up a patient</h2><div class="small muted">For a patient who isn’t on this list (walk-in, phone call). Every lookup is logged with your name and reason, and nothing it shows is saved in this file.</div>
    <div class="fld">MRN<input id="lkMrn" inputmode="numeric" autocomplete="off" style="max-width:140px"></div>
    <div class="fld">Why you need it<select id="lkReason"><option value="">Pick one</option>${CTTLookup.REASONS.map(x => `<option>${esc(x)}</option>`).join('')}</select></div>
    <div class="fld">Note (needed for Other, or when the patient is new to this clinic)<input id="lkNote" maxlength="300" autocomplete="off"></div>
    <div class="row" style="margin-top:6px"><button class="btn primary sm" data-act="lkGo">Look up</button></div></div>`;
}
async function lookupRun(q){
  const body = CTTLookup.buildRequest(Object.assign({ staff: seBy() === `Clinic ${S.SE.meta.Location}` ? '' : seBy() }, q));
  busy(true, 'Looking up…');
  let res; try { res = await CTTLookup.call((u, o) => fetch(u, o), lookupCfg(), body); } finally { busy(false); }
  S.lk = { q: Object.assign({}, q), res };   // memory only: dropped when the box closes
  lookupResultDialog();
}
function lookupResultDialog(){
  const { q, res } = S.lk || {}; if (!res) return;
  const p = res.patient, f = (k, l) => (p && p[k] ? `<dt>${l}</dt><dd>${esc(p[k])}</dd>` : '');
  const tierText = { scheduled: 'On this clinic’s list.', 'seen-12mo': 'Seen at this clinic in the last 12 months.', 'no-history': 'No history at this clinic.', 'not-found': 'Not in the eligibility master yet.' }[res.tier] || '';
  const body = !res.ok && res.needNote ? `<div class="msg warn">${esc(res.message || 'This patient has no history at this clinic. Add a note saying why you need the details.')}</div>
      <div class="fld">Note<input id="lkNote2" maxlength="300"></div><div class="row"><button class="btn primary" data-act="lkRetry">Look up</button><button class="btn" data-act="lkClose">Cancel</button></div>`
    : !res.ok ? `<div class="msg bad">${esc(res.message || res.error || 'The lookup didn’t work.')}</div><div class="row"><button class="btn" data-act="lkClose">Close</button></div>`
    : res.tier === 'not-found' ? `<div class="msg info">${esc(res.message || 'This MRN isn’t in the eligibility master.')}</div>
      ${res.queued ? '<div class="msg ok">Added to the next eligibility check.</div>' : '<div class="row"><button class="btn primary" data-act="lkCheck">Request eligibility check</button></div>'}<div class="row"><button class="btn" data-act="lkClose">Close</button></div>`
    : `<div class="small muted">${esc(tierText)} ${p && p['As Of'] ? `Data as of ${esc(p['As Of'])}.` : ''} Shown here only: nothing is saved in this file.</div>
      <dl>${f('Coverage', 'Coverage')}${f('Payer', 'Payer')}${f('Plan', 'Plan')}${f('Copay', 'Copay')}${f('Coinsurance', 'Coinsurance')}${f('Deductible Remaining', 'Deductible left')}${f('OOP Remaining', 'OOP max left')}${f('Card On File', 'Card on file')}${f('OK to Collect', 'OK to collect')}${f('Next Visit Here', 'Next visit here')}</dl>
      ${res.history.length ? `<h3>Recent</h3><ul class="items">${res.history.map(h => `<li>${esc(h.When)} · <b>${esc(h.Kind)}</b>${h.Detail ? ` · ${esc(h.Detail)}` : ''}${h.Amount ? ` · ${esc(SR.money(h.Amount))}` : ''}</li>`).join('')}</ul>` : ''}
      ${res.message ? `<div class="small muted">${esc(res.message)}</div>` : ''}<div class="row"><button class="btn" data-act="lkClose">Close</button></div>`;
  openModal(`<h2>${p && p.LASFIR ? esc(p.LASFIR) + ' · ' : ''}MRN ${esc(q.mrn)}</h2>${body}`);
}
// a clinic task: the Done tick, and next to it the done note (the Note on the task's Clinic Work "Task done" row). Under it, the
// task's Clinic Note on the admin's NextGen Tasks when the file was made (sentNote, from SE Done): what the admin already has.
const seSentHTML = t => (t.sentNote ? `<div class="small tnote"><span class="muted">The admin has this note:</span> ${esc(t.sentNote)}</div>` : '');
function seTaskHTML(t){
  const tk = esc(t['Task Key']), m = esc(String(t['Task Key'] || '').split('|')[0]);
  return `<div class="task"><label class="ck"><input type="checkbox" data-act="seDone" data-k="${tk}" data-m="${m}"${t.Done ? ' checked' : ''}${t.doneBy === 'admin' ? ' disabled' : ''}><span><b>${esc(t.Task)}</b>${t.Details ? ` <span class="small muted">${esc(t.Details)}</span>` : ''}${t.doneBy === 'admin' ? ' <span class="chip ok">Done by the admin</span>' : ''}</span></label>
    <button class="btn sm" data-act="seTaskNote" data-k="${tk}" data-m="${m}" aria-label="${esc((t.clinicNote ? 'Edit the done note for ' : 'Add a done note for ') + t.Task)}">${t.clinicNote ? 'Edit note' : 'Note'}</button></div>
    ${seSentHTML(t)}${t.clinicNote ? `<div class="small tnote"><span class="muted">Your note:</span> ${esc(t.clinicNote)}</div>` : ''}`;
}
function seTaskNoteDialog(key){
  const t = S.E.tasks.find(x => x['Task Key'] === key), r = t && seRow(String(key).split('|')[0]); if (!t || !r.key) return;
  openModal(`<h2>Done note · ${seTag(r)} · ${seId(r)}</h2>
    <div class="small"><b>${esc(t.Task)}</b>${t.Details ? ` <span class="muted">${esc(t.Details)}</span>` : ''}</div>
    ${seSentHTML(t)}
    <div class="fld">What you did<textarea id="seNoteText" maxlength="500" placeholder="${esc('For example: called the patient, new card scanned')}">${esc(t.clinicNote || '')}</textarea></div>
    <div class="small muted">Saved with this task on the Clinic Work tab, and the admin sees it next to the task. You can save a note before you tick the box. LASFIR and MRN are enough: don’t type the patient’s name or date of birth. ${t.sentNote ? 'A new note takes the place of the admin’s note above once it reaches them. ' : ''}Clearing the box takes the note off this file; a note the admin already has stays.</div>
    <div class="row" style="margin-top:12px"><button class="btn primary" data-act="seTaskNoteSave" data-k="${esc(key)}">Save note</button><button class="btn" data-act="close">Cancel</button></div>`);
}
function vBenefits(){
  if (S.Eerr || !S.E) return seErrCard();
  const B = S.E.benefits, sum = SC.benefitsSummary(B), ap = +((S.SE.settings || {}).approachingPct) || 0.2;
  if (S.seBen && !B.rows.some(b => b.Flag === S.seBen)) S.seBen = '';
  const rows = B.rows.filter(b => !S.seBen || b.Flag === S.seBen);
  const k = (l, v, s) => `<div class="kpi"><div class="l">${l}</div><div class="v">${v}</div><div class="s">${s}</div></div>`;
  const chip = (v, label, n, cls) => `<button class="chip ${cls}" data-act="seBen" data-v="${esc(v)}" aria-pressed="${S.seBen === v}">${esc(label)} ${num(n)}</button>`;
  const flagChip = f => f ? `<span class="chip ${/met$/.test(f) ? 'ok' : 'warn'}">${esc(f)}</span>` : '';
  return `<div class="kpis">${k('OOP max met', num(sum.oopMet), 'the plan pays in full')}${k('OOP max approaching', num(sum.oopApproaching), `within ${pct(ap)} of it`)}${k('Deductible met', num(sum.dedMet), 'copay or coinsurance only')}${k('Deductible approaching', num(sum.dedApproaching), `within ${pct(ap)} of it`)}</div>
  <div class="card"><h2>Benefits <span class="chip mute">${num(sum.verified)} verified</span></h2>
    <div class="small muted">Latest Sohar verification for each patient, closest to the out-of-pocket max first. Met means the patient has paid the whole amount for the plan year, so the plan pays more of each visit. Use these to set expectations about what the patient owes.</div>
    <div class="chips">${chip('', 'All', B.rows.length, 'mute')}${[['OOP max met', sum.oopMet, 'ok'], ['OOP max approaching', sum.oopApproaching, 'warn'], ['Deductible met', sum.dedMet, 'ok'], ['Deductible approaching', sum.dedApproaching, 'warn']].filter(x => x[1]).map(x => chip(x[0], x[0], x[1], x[2])).join('')}</div>
    <div class="tw"><table class="ben"><thead><tr><th>Patient</th><th>Payer</th><th>Benefits</th></tr></thead><tbody>
    ${rows.map(b => { const m = (l, t, rem, s) => { const x = meterBar(t, rem, s); return x ? `<div class="mrow ${mcls(s)}"><span class="ml">${l}</span>${x}</div>` : ''; };
      return `<tr><td><b>${seTag(b)}</b> <span class="small muted">${seId(b)}</span><br><span class="small muted">${esc([b['Next Appt'], b['Next Time']].filter(Boolean).join(' '))}</span>${b.Flag ? '<br>' + flagChip(b.Flag) : ''}</td><td>${esc(b['Sohar Payer'])}${b.Plan ? `<br><span class="small muted">${esc(b.Plan)}</span>` : ''}</td>
        <td><div class="small">Copay ${b.Copay !== '' ? esc(usd(b.Copay) || b.Copay) : '—'}${b.Coinsurance !== '' ? ` · coinsurance ${esc(b.Coinsurance)}` : ''}</div>${m('OOP max', b['OOP Max'], b['OOP Remaining'], b['OOP Status'])}${m('Deductible', b.Deductible, b['Deductible Remaining'], b['Deductible Status'])}</td></tr>`; }).join('') || '<tr><td colspan="3" class="muted">No verified benefits in this file.</td></tr>'}
    </tbody></table></div>
    ${sum.pending ? `<div class="small muted" style="margin-top:6px">${num(sum.pending)} more wait on a verification of insurance Sohar found; their benefits come with a later file.</div>` : ''}</div>`;
}
// how far the Payer Map's match can be trusted, in words: [chip class, short label, sentence]
function payerTrust(l){
  if (!l) return ['mute', 'No history yet', 'Sohar hasn’t seen enough of this payer to say. Check the card at check-in.'];
  const c = String(l.Confidence || '').toLowerCase(), to = esc(l['Sohar payerName'] || l['Sohar payerId'] || 'a Sohar payer');
  if (c === 'not in payer map') return ['bad', 'Not mapped', 'Sohar can’t check this payer yet, so these patients get a search for any insurance instead. Check the card and ask billing which NextGen plan to use.'];
  if (c === 'not a payer') return ['mute', 'Not insurance', 'This NextGen payer isn’t an insurance plan (for example self-pay).'];
  if (['exact', 'confirmed', 'probable'].includes(c)) return ['ok', 'Reliable', `A person matched it to ${to}.`];
  if (c === 'learned') return ['ok', 'Reliable', `Sohar agreed with the match to ${to} on ${esc(l['Patients agreed'])} patients.`];
  if (c === 'auto-high') return ['ok', 'Likely right', `Matched by name to ${to}.`];
  if (c === 'auto-medium') return ['warn', 'A guess', `Matched by name to ${to}, but nobody has confirmed it.`];
  return ['warn', 'Not sure', 'The match needs a person to check it.'];
}
function vPayers(){
  if (S.Eerr || !S.E) return seErrCard();
  const P = S.E.payers;
  const found = p => { const l = p.learning || {}, m = p.metrics || {}, out = [];
    if (+l['Patients agreed']) out.push(`Sohar agreed on ${num(+l['Patients agreed'])} patient${+l['Patients agreed'] === 1 ? '' : 's'}`);
    if (+l['Payer errors']) out.push(`${num(+l['Payer errors'])} came back with a payer error`);
    if (+l['Discovery other payer']) out.push(`a search found a different payer for ${num(+l['Discovery other payer'])} of ${num(+l['Discovery checked'])}${l['Most common other payer'] ? ` (most often ${esc(l['Most common other payer'])})` : ''}`);
    if (+m['Failed verification patients']) out.push(`${num(+m['Failed verification patients'])} failed verification${m['Most common failure'] ? ` (most often ${esc(m['Most common failure'])})` : ''}`);
    return out; };
  return `<div class="card"><h2>Payers <span class="chip mute">${num(P.length)}</span></h2><div class="small muted">Each insurance your patients carry in NextGen, and how far the match to Sohar can be trusted. When it isn’t reliable, check the card and ask billing. A payer note goes to the admin; it never changes the mapping by itself.</div></div>
  <div class="ptgrid">${P.map(p => { const [cls, label, why] = payerTrust(p.learning); const f = found(p), m = p.metrics || {}, n = p.note && (p.note.cardSays || p.note.note) ? p.note : null;
    return `<div class="card pt"><div class="pt-h"><b>${esc(p.payer)}</b><span class="small muted">${num(p.patients)} patient${p.patients === 1 ? '' : 's'}</span></div>
      <div class="chips"><span class="chip ${cls}">${esc(label)}</span>${m.Recurring === 'Yes' ? `<span class="chip warn">Keeps coming up (${esc(m['Days with issues'])} days)</span>` : ''}</div>
      <div class="small" style="margin-top:4px">${why}</div>
      ${f.length ? `<div class="small" style="margin-top:4px"><b>What Sohar found:</b> ${f.join('; ')}.</div>` : ''}
      ${p.learning && p.learning.Suggestion ? `<div class="small" style="margin-top:4px"><b>Suggestion:</b> ${esc(p.learning.Suggestion)}</div>` : ''}
      ${cls !== 'ok' ? '<div class="msg warn small">Check the card at check-in, and ask billing if it doesn’t match.</div>' : ''}
      ${n ? `<div class="msg info small"><b>Your note:</b> ${n.cardSays ? `card says “${esc(n.cardSays)}”` : ''}${n.cardSays && n.note ? '. ' : ''}${esc(n.note)} <span class="muted">· ${esc(n.by)}${seWhen(n.when) ? ', ' + esc(seWhen(n.when)) : ''}</span></div>` : ''}
      <div class="pt-act"><button class="btn sm" data-act="sePayerNote" data-p="${esc(p.payer)}">${n ? 'Edit payer note' : 'Add payer note'}</button></div></div>`; }).join('') || '<div class="card small muted">No payers in this file.</div>'}</div>`;
}
function seNoteDialog(key){
  const r = S.E.rows.find(x => x.key === key); if (!r) return; const n = S.E.notes.get(key);
  openModal(`<h2>Note · ${seTag(r)} · ${seId(r)}</h2>
    <div class="fld">Note for the admin<textarea id="seNoteText" maxlength="1000">${esc(n ? n.Note : '')}</textarea></div>
    <div class="small muted">Saved on the Clinic Work tab; the admin picks it up from your clinic’s folder. LASFIR and MRN are enough: don’t type the patient’s name or date of birth. Clear the box to remove the note.</div>
    <div class="row" style="margin-top:12px"><button class="btn primary" data-act="seNoteSave" data-m="${esc(key)}">Save note</button><button class="btn" data-act="close">Cancel</button></div>`);
}
function sePayerNoteDialog(name){
  const p = S.E.payers.find(x => x.payer === name); const n = p && p.note;
  openModal(`<h2>Payer note · ${esc(name)}</h2>
    <div class="fld">What the card says (plan name, group, payer phone)<input id="seCard" maxlength="200" value="${esc(n ? n.cardSays : '')}"></div>
    <div class="fld">Note for the admin<textarea id="seNoteText" maxlength="1000">${esc(n ? n.note : '')}</textarea></div>
    <div class="small muted">The admin reads this and decides what to change. No member IDs or patient names here. Clear both boxes to remove the note.</div>
    <div class="row" style="margin-top:12px"><button class="btn primary" data-act="sePayerNoteSave" data-p="${esc(name)}">Save note</button><button class="btn" data-act="close">Cancel</button></div>`);
}
// a tick or chip re-draws all of #app: put keyboard focus back on the same control (matched by its data-act/k/m/v/p) so a
// keyboard or screen-reader user keeps their place in the list
function renderKeepFocus(){
  const sel = actSel(document.activeElement);
  render();
  const el = sel && $('#app').querySelector(sel); if (el) el.focus();
}
// Clinic Work: the whole small sheet is rewritten on each change (last row per Kind + Key wins); writes run one at a time.
// The list updates at once from this pane's copy; writeSheet applies the same change to the rows on the sheet at write time
// (someone else may have saved since) and hands them back.
let workQ = Promise.resolve();
// By on Clinic Work: the name picked at "Enter your name" (older versions kept a typed name in ctWho on this computer)
function seBy(){ return S.name || LS.get('ctWho').trim() || `Clinic ${S.SE.meta.Location}`; }
function seWrite(change){
  // When stamped once here, so this copy and the rows written at the sheet match (writeSheet restamps it only when the sheet
  // already has a later When for the same Kind + Key; the rows then differ and come back below)
  const ch = Object.assign({ By: seBy(), When: new Date().toISOString() }, change);
  const rows = SR.workRows(S.data.work, ch);
  S.data.work = rows; runSE(); renderKeepFocus();
  S.saving = (S.saving || 0) + 1;   // Close full screen says so while a change is on its way
  const p = workQ.then(() => S.store.writeSheet(SR.SE_SHEETS.work, null, { keepFormat: true, inPlace: true, text: true, table: SE_WORK_TABLE, change: ch })); workQ = p.catch(() => {});
  p.then(() => { S.saving--; }, () => { S.saving--; });
  return p.then(r => {
    // the sheet had rows this pane hadn't seen: show them. Skipped while a later change is on its way (its write hands back newer rows).
    if (r && Array.isArray(r.rows) && S.data.work === rows && JSON.stringify(r.rows) !== JSON.stringify(rows)){ S.data.work = r.rows; runSE(); renderKeepFocus(); }
    // saved, but outside the table the admin's flow reads: say so once a session
    if (r && r.table && r.table !== 'ok' && !S.seTableWarned){ S.seTableWarned = true; toast('warn', `Saved on the Clinic Work tab. The admin’s inbox reads only the rows inside the Clinic Work table, and ${r.table === 'missing' ? 'this file doesn’t have one' : 'it couldn’t be made bigger'}, so send the saved file to the admin in OneDrive or Teams.`, 12000); }
  }, e => { console.error(e); toast('bad', `Couldn’t save that on the Clinic Work tab: ${esc(e.message || String(e))}. Try again after the refresh.`, 9000); return reload(); });
}
const seRow = key => S.E.rows.find(x => x.key === key) || {};
function seSetupCard(){
  const d = S.data, se = S.SE;
  if (!se) return d.seErr ? `<div class="card"><h2>Clinic Eligibility file</h2><div class="msg bad">${esc(d.seErr)}</div></div>` : '';
  return `<div class="card"><h2>Clinic Eligibility file</h2>
    <div class="small">${esc(se.meta.Location)} · data from ${esc(se.meta['Run Date'])}${S.E ? ` · ${num(S.E.counts.patients)} patients · ${num(S.E.counts.clinicTasks)} open tasks for you` : ''} · ${num(d.work.length)} change${d.work.length === 1 ? '' : 's'} on Clinic Work</div>
    <div class="row small" style="margin:8px 0">Your changes on Clinic Work say they’re by <b>${esc(seBy())}</b>.${S.askWho ? '<button class="btn sm" data-act="switchUser">Switch user</button>' : ''}</div>
    <div class="small muted">Central Sohar made this file for your clinic. It holds PHI (MRNs, insurance, visits): keep it in your clinic’s folder in the Clinic Eligibility library (MHS OneDrive or Teams only). Excel on the web saves your changes on its own and the admin picks them up from there, so you don’t need to send the file back. If the file isn’t in the library, or the admin asks for it, save it and send it to the admin through OneDrive or Teams. Don’t edit the hidden tabs.</div>
    ${lookupSetupHTML()}
    <label class="ck" style="margin-top:8px"><input type="checkbox" data-act="seTemplates"${S.opts.templates === 'On' ? ' checked' : ''}> Show template tools <span class="small muted">(templates, cadence, recall and access; they need a NextGen appointment list)</span></label>
    <div class="small muted" style="margin-top:6px">Clinic Template Tool ${esc(APP_VERSION)} · Sohar file ${esc(se.meta['Sohar Version'])}</div></div>`;
}
function vSetup(){
  if (S.SE && S.opts.templates !== 'On') return seSetupCard();
  const d = S.data, ap = d.ap, R = S.R;
  const has = ap && !ap.error ? ap.has : {};
  const flag = (ok, t) => `<span class="chip ${ok ? 'ok' : 'warn'}">${ok ? '✓' : '—'} ${t}</span>`;
  const linkRows = d.templates.map(t => { const tt = R && R.templates.find(x => x.sheet === t.sheet && x.anchor[0] === t.anchor[0] && x.anchor[1] === t.anchor[1]); return { t, prov: tt && tt.provider }; });
  const hidden = S.SE ? d.hidden.filter(n => !/^se /i.test(n) && n !== SHEETS.pcr) : d.hidden;   // a clinic file’s own data tabs are read
  return seSetupCard() + `<div class="card"><h2>Appointment list</h2>
    ${!ap ? `<div class="msg warn">No Appointment List tab yet. Import the NextGen appointment report below.</div>` : ap.error ? `<div class="msg bad">${esc(ap.error)} (tab “${esc(ap.sheet)}”)</div>` :
    `<div class="small">Tab <b>${esc(ap.sheet)}</b>: ${num(ap.rows.length)} visits, ${TE.mdy(ap.min)} – ${TE.mdy(ap.max)}${ap.runAt != null ? `, report run ${TE.mdy(ap.runAt)} ${TE.hhmm(Math.round((ap.runAt % 1) * 1440))}` : ''}.</div>
     <div class="row" style="margin:6px 0">${flag(true, 'Date, time, provider, event, status')}${flag(has.dur, 'Duration / end time')}${flag(has.loc, 'Location')}${flag(has.cancel, has.modified ? 'Cancel time (Last Modified)' : 'Cancel date/time')}${flag(has.booked, 'Created date')}${flag(has.pt || has.mrn, 'Patient (Pat Name, Md Rc)')}${flag(has.payer, 'Payer Name')}</div>
     ${has.cancel && has.booked ? '' : `<div class="msg info">Add <b>${[!has.cancel && 'Last Modified date and time', !has.booked && 'Created Date (when the visit was booked)'].filter(Boolean).join('</b> and <b>')}</b> to the NextGen report. ${!has.cancel ? 'A cancelled visit’s last modified time is when it was cancelled, which separates late cancels from early ones. ' : ''}${!has.booked ? 'Created date gives lead time and lets the tool rebuild 3NA for past weeks.' : ''}</div>`}`}
    <div class="row"><label class="btn primary">Import NextGen report…<input type="file" accept=".xls,.xlsx,.csv" data-act="importAppts" hidden></label><span class="small muted">Replaces the Appointment List tab. Use the full date range you want to study plus the weeks ahead.</span></div></div>
  <div class="card"><h2>Provider templates<span class="sp"></span><button class="btn sm primary" data-act="newTemplate">New template tab</button></h2>
    <div class="small muted">Every visible tab is scanned for a weekly grid: a Monday–Friday header row, times down the left, slot types in the cells, and Provider:/Location:/Effective From: labels above. The New template tab button makes one in the standard layout; you can also paste a copy of an existing template.</div>
    <table style="margin-top:6px"><thead><tr><th>Tab</th><th>Label</th><th>Linked to</th><th>Slots</th><th>Hours</th></tr></thead><tbody>${linkRows.map(({ t, prov }) => `<tr><td>${esc(t.sheet)}</td><td>${esc(t.label || '(no label)')}</td><td>${prov ? esc(prov) : '<span class="chip bad">Not linked</span> <span class="small muted">set it on the Providers tab</span>'}</td><td>${t.slots.length} × ${t.step} min</td><td>${TE.hhmm(t.start)}–${TE.hhmm(t.end)}</td></tr>`).join('') || '<tr><td colspan="5" class="muted">None found.</td></tr>'}</tbody></table>
    ${hidden.length ? `<div class="small muted" style="margin-top:6px">Hidden tabs aren’t read: ${hidden.map(esc).join(', ')}.</div>` : ''}</div>
  <div class="card"><h2>Lookup tabs</h2>
    <table><tbody>
      <tr><td><b>${SHEETS.st}</b></td><td class="small">Slot type → Clinical or Blocked, and which visits it accepts (event class, service line or event; comma = any of, + = all of, * = anything).</td><td>${d.stExists ? flag(true, `${d.st.length} rows`) : flag(false, 'Using built-in defaults')}</td><td><button class="btn sm" data-act="cfgSt">${d.stExists ? 'Add missing types' : 'Create'}</button></td></tr>
      <tr><td><b>${SHEETS.ref}</b></td><td class="small">NextGen event → event class, service line, whether it counts (holds and reference rows don’t), and Role (Consult, Start, Treatment, Follow-up) for cadence and the funnel.</td><td>${d.refExists ? flag(!(R && R.unmapped.length), R && R.unmapped.length ? `${R.unmapped.length} events not listed` : `${d.ref.length} rows`) : flag(false, 'Missing')}</td><td><button class="btn sm" data-act="cfgRef">${d.refExists ? 'Add missing events' : 'Create'}</button></td></tr>
      <tr><td><b>${SHEETS.pcr}</b></td><td class="small">Which payers let an MD or an NP bill each esketamine visit, and Besse approval. Import the shared Payer Credential Rules file from OneDrive (Add-In Manifests); edit the tab when a payer changes.</td><td>${d.payerRules ? (d.payerRules.error ? flag(false, 'Can’t read it') : flag(true, `${d.payerRules.rules.length} rows`)) : flag(false, 'Not imported')}</td><td><label class="btn sm">Import…<input type="file" accept=".csv,.xlsx,.xls" data-act="importPayerRules" hidden></label></td></tr>
      <tr><td><b>${SHEETS.prov}</b></td><td class="small">NextGen provider → template label, credential, include. Leave Include blank to let the tool decide (people yes, chairs and rooms no).</td><td>${d.provExists ? flag(true, `${d.prov.length} rows`) : flag(false, 'Missing')}</td><td><button class="btn sm" data-act="cfgProv">${d.provExists ? 'Add missing providers' : 'Create'}</button></td></tr>
    </tbody></table>
    ${R && R.unknownTypes.length ? `<div class="msg warn">Slot types in templates but not on ${SHEETS.st}: ${R.unknownTypes.map(x => esc(x.type)).join(', ')}.</div>` : ''}</div>
  <div class="cols"><div class="card"><h2>Settings</h2>
    <div class="fld">Late cancel window (hours before the visit)<input type="number" min="1" max="168" data-o="lateHours" value="${esc(S.opts.lateHours)}"></div>
    <div class="fld">3NA target (days)<input type="number" min="1" max="120" data-o="target" value="${esc(S.opts.target)}"></div>
    <div class="fld">As-of date (blank = report run time)<input type="date" data-o="asOf" value="${esc(S.opts.asOf)}"></div>
    <h3>Cadence and recall</h3>
    <div class="row"><div class="fld" style="flex:1">Release window (business hours)<input type="number" min="1" max="120" data-o="releaseHours" value="${esc(S.opts.releaseHours)}"></div><div class="fld" style="flex:1">Business day starts<input type="time" data-o="dayStart" value="${esc(S.opts.dayStart)}"></div><div class="fld" style="flex:1">Business day ends<input type="time" data-o="dayEnd" value="${esc(S.opts.dayEnd)}"></div></div>
    <div class="row"><div class="fld" style="flex:1">Overdue after (× usual interval)<input type="number" min="1" max="5" step="0.1" data-o="overdueMult" value="${esc(S.opts.overdueMult)}"></div><div class="fld" style="flex:1">Lapsed after (days)<input type="number" min="7" max="730" data-o="lapsedDays" value="${esc(S.opts.lapsedDays)}"></div><div class="fld" style="flex:1">Match horizon (business days)<input type="number" min="1" max="60" data-o="matchDays" value="${esc(S.opts.matchDays)}"></div></div>
    <div class="row"><div class="fld" style="flex:1">Consult converts within (days)<input type="number" min="7" max="365" data-o="convDays" value="${esc(S.opts.convDays)}"></div><div class="fld" style="flex:1">TMS course (treatments)<input type="number" min="1" max="60" data-o="tmsCount" value="${esc(S.opts.tmsCount)}"></div><div class="fld" style="flex:1">Maintenance after (days)<input type="number" min="30" max="730" data-o="maintDays" value="${esc(S.opts.maintDays)}"></div></div></div>
  <div class="card"><h2>Share results</h2><div class="small muted">Writes summary tabs (prefixed “TA ”) with the current filters. Counts only, no patient fields. Safe to share with anyone who can open this workbook. Recall → Write patient tabs writes the “PT ” tabs, which list patients by LASFIR code.</div>
    <div class="row" style="margin-top:8px"><button class="btn primary" data-act="writeReports">Write report tabs</button><button class="btn" data-act="snapshot">Save 3NA snapshot</button></div>
    <h3>ESK access model</h3><div class="small muted">Import the export from the ESK Tracker’s Access tab (Export for template tool). Only the summary tabs are read; patient tabs in that file are ignored.</div>
    <div class="row" style="margin-top:6px"><label class="btn">Import access model…<input type="file" accept=".xlsx" data-act="importEsk" hidden></label>${S.esk ? `<span class="small muted">Loaded: ${esc(S.esk.modality)} · ${esc(S.esk.clinic)} · ${esc(String(S.esk.generated).slice(0, 10))}</span>` : ''}</div></div></div>`;
}

// ---------- navigation ----------
// A Clinic Eligibility file shows only the Sohar views unless Setup → Show template tools is on. Other workbooks: as before.
function shownViews(st = S){
  const tools = !st.SE || (st.opts && st.opts.templates) === 'On';
  return VIEWS.map(v => v[0]).filter(k => SE_VIEWS.includes(k) ? !!st.SE : k === 'setup' || tools);
}
const viewOff = (k, st = S) => !SE_VIEWS.includes(k) && k !== 'setup' && !st.R;   // template views need the appointment list
function navGroups(st = S){
  const vis = shownViews(st);
  return NAV.map(([k, l, vs]) => ({ k, l, views: vs.filter(v => vis.includes(v)) })).filter(g => g.views.length);
}
// the view to draw: the chosen one if it is shown and has its data, else Eligibility (clinic file) or Setup
function currentView(st = S){
  const ready = !!st.R || !!st.SE; const v = ready ? st.view : 'setup';
  return shownViews(st).includes(v) && !viewOff(v, st) ? v : st.SE ? 'eligibility' : 'setup';
}
function navHTML(view){
  const groups = navGroups(); const cur = groups.find(g => g.views.includes(view));
  const go = g => { const on = g.views.filter(v => !viewOff(v)); return g === cur ? view : on.includes(S.sub[g.k]) ? S.sub[g.k] : on[0] || g.views[0]; };
  const top = `<nav class="tabs">${groups.map(g => `<button data-view="${go(g)}"${g === cur ? ' aria-current="page"' : ''}${g.views.every(v => viewOff(v)) ? ' disabled' : ''}>${esc(g.views.length === 1 ? VIEW_LABEL[g.views[0]] : g.l)}</button>`).join('')}</nav>`;
  const sub = cur && cur.views.length > 1 ? `<nav class="tabs sub" aria-label="${esc(cur.l)}">${cur.views.map(k => `<button data-view="${k}"${k === view ? ' aria-current="page"' : ''}${viewOff(k) ? ' disabled' : ''}>${esc(VIEW_LABEL[k])}</button>`).join('')}</nav>` : '';
  if (cur) S.sub[cur.k] = view;
  return top + sub;
}

// top right, flush: refresh, full screen (or exit), light / dark (the IVK Tracker's). data-tip is the hover label: what a press
// does; the theme's is the mode a press switches to. The sun and moon swap places on a change: the one on the right is the
// one to press. The Dev Update bell is not in the toolbar: in full screen it sits inside .du-home, right of the name, and stays put.
const ICON = {
  refresh: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M20 12a8 8 0 1 1-2.34-5.66"/><path d="M20 4v5h-5"/></svg>',
  full: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5"/></svg>',
  moon: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M20 14.5A8 8 0 0 1 9.5 4a8 8 0 1 0 10.5 10.5z"/></svg>',
  sun: '<svg viewBox="0 0 24 24" width="18" height="18" aria-hidden="true" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/></svg>',
};
function toolsHTML(){
  const full = S.mode === 'dialog' ? `<button class="iconbtn" data-act="closeFull" data-tip="Exit full screen" aria-label="Exit full screen">${ICON.full}</button>`
    : S.canFull ? `<button class="iconbtn" data-act="full" data-tip="Full screen" aria-label="Full screen">${ICON.full}</button>` : '';
  const dark = S.theme === 'dark', tl = dark ? 'Light mode' : 'Dark mode';
  const theme = `<button class="iconbtn theme${dark ? ' is-dark' : ''}${S.themeSwap ? ' swap' : ''}" data-act="theme" data-tip="${tl}" aria-label="Switch to ${tl.toLowerCase()}" aria-pressed="${dark}">${dark ? `<span class="tcur">${ICON.moon}</span><span class="tsl">/</span><span class="tgo">${ICON.sun}</span>` : `<span class="tcur">${ICON.sun}</span><span class="tsl">/</span><span class="tgo">${ICON.moon}</span>`}</button>`;
  return `<div class="tools"><button class="iconbtn" data-act="refresh" data-tip="Refresh" aria-label="Refresh">${ICON.refresh}</button>${full}${theme}</div>`;
}
function render(){
  for (const k in CHARTS) delete CHARTS[k];
  if (S.err) { $('#app').innerHTML = `<main><div class="card"><h2>Can’t read the workbook</h2><div class="msg bad">${esc(S.err)}</div><button class="btn primary" data-act="refresh">Try again</button></div></main>`; return; }
  if (!S.data) { $('#app').innerHTML = bootHTML(); return; }
  if (mustPick()) { $('#app').innerHTML = pickHTML(); const f = $('#whoNew'); if (f && !S.users.length) f.focus(); return; }
  const view = currentView(); const se = SE_VIEWS.includes(view);
  const body = { overview: vOverview, templates: vTemplates, access: vAccess, cadence: vCadence, funnel: vFunnel, recall: vRecall, visits: vVisits, impact: vImpact, pto: vPto, exceptions: vExceptions, callouts: vCallouts, builder: vBuilder, contract: vContract, demand: vDemand, tmsday: vTmsDay, trends: vTrends, eligibility: vEligibility, benefits: vBenefits, payers: vPayers, setup: vSetup }[view]();
  const tplInfo = S.R && !se ? `${S.R.tByProv.size} templates · ${num(S.data.ap.rows.length)} visits` : '';
  $('#app').innerHTML = `<div class="app"><nav class="rail" aria-label="Clinic Template Tool">
      <div class="brand"><span class="dot" title="Clinic Template Tool ${esc(APP_VERSION)}">CT</span><span class="bn"><span class="bname">Clinic Template Tool</span>${S.mode === 'dialog' ? '<span class="du-home"></span>' : ''}<small>${tplInfo}</small></span></div>
      ${railHTML(view)}
      <div class="spacer"></div>
    </nav>
    <div class="page"><div class="top"><h1>${esc(VIEW_LABEL[view] || '')}</h1><div class="right">${S.name ? `<button class="whoami" data-act="switchUser" title="Switch user"><b>${esc(S.name)}</b><small>Switch user</small></button>` : ''}${toolsHTML()}</div></div>
    ${navHTML(view)}
    ${se ? seHeadHTML() : S.R && !NO_FILTERS.includes(view) ? filtersHTML() : ''}<main>${body}</main></div></div>`;
}
// views with their own inputs: the page filters (dates, location, provider, service line) don't apply
const NO_FILTERS = ['setup', 'pto', 'exceptions', 'builder', 'callouts', 'contract', 'tmsday'];
// the rail: every view under its group (wide), or one button per group (the narrow pane, with the group's views as pills below)
function railHTML(view){
  const groups = navGroups(); const cur = groups.find(g => g.views.includes(view));
  const badge = k => { const n = railCount(k); return n ? `<span class="count${n.bad ? ' bad' : ''}">${num(n.n)}</span>` : ''; };
  return groups.map(g => {
    const on = g.views.filter(v => !viewOff(v)); const go = g === cur ? view : on.includes(S.sub[g.k]) ? S.sub[g.k] : on[0] || g.views[0];
    const btn = `<button class="item grp-btn" data-view="${go}"${g === cur ? ' aria-current="page"' : ''}${g.views.every(v => viewOff(v)) ? ' disabled' : ''}>${esc(g.views.length === 1 ? VIEW_LABEL[g.views[0]] : g.l)}</button>`;
    const items = g.views.map(k => `<button class="item view" data-view="${k}"${k === view ? ' aria-current="page"' : ''}${viewOff(k) ? ' disabled' : ''}>${esc(VIEW_LABEL[k])}${badge(k)}</button>`).join('');
    return btn + (g.views.length > 1 ? `<div class="rgrp">${esc(g.l)}</div>` : '') + items;
  }).join('');
}
// a count beside a view in the rail: what needs doing there
function railCount(k){
  try {
    if (k === 'callouts' && S.CO) { const n = S.CO.open; return n ? { n, bad: S.CO.failed > 0 } : null; }
    if (k === 'contract' && S.CK) { const n = S.CK.flags.length; return n ? { n, bad: S.CK.flags.some(f => f.bad) } : null; }
    if (k === 'exceptions' && S.EXV) { const n = S.EXV.pending; return n ? { n } : null; }
  } catch {}
  return null;
}

// ---------- actions ----------
document.addEventListener('click', async e => {
  const v = e.target.closest('[data-view]'); if (v && !v.disabled){ S.view = v.dataset.view; render(); window.scrollTo(0, 0); return; }
  const a = e.target.closest('[data-act]'); if (!a || a.tagName === 'SELECT' || a.tagName === 'INPUT') return;
  const act = a.dataset.act;
  try {
    if (act === 'refresh') await reload();
    else if (act === 'full') openFull();
    else if (act === 'closeFull') await askCloseFull();
    else if (act === 'theme'){
      applyTheme(S.theme === 'dark' ? 'light' : 'dark', true); render(); S.themeSwap = false;
      if (S.mode === 'dialog'){ if (S.store && S.store.send) S.store.send({ ev: 'theme', theme: S.theme }); } else if (toChild) toChild({ ev: 'theme', theme: S.theme });
    }
    else if (act === 'pickUser') pickUser(a.dataset.v);
    else if (act === 'addUser') await addUser();
    else if (act === 'switchUser'){ S.picking = true; if (!$('#modal').hidden) closeModal(); render(); window.scrollTo(0, 0); }
    else if (act === 'pickCancel'){ S.picking = false; render(); }
    else if (act === 'newTemplate') newTemplateDialog();
    else if (act === 'makeTemplate') await makeTemplate();
    else if (act === 'close' || act === 'askNo') closeModal();
    else if (act === 'askYes'){ const r = askRes; askRes = null; closeModal(); if (r) r(true); }
    else if (act === 'cfgSt') await writeSlotTypes();
    else if (act === 'cfgRef') await writeRef();
    else if (act === 'cfgProv') await writeProviders();
    else if (act === 'writeReports') await writeReports();
    else if (act === 'snapshot') await saveSnapshot();
    else if (act === 'dlManifest') downloadManifest();
    else if (act === 'copyOutreach') await copyOutreach();
    else if (act === 'writePatients') await writePatientTabs();
    else if (act === 'copyPto') await copyPto();
    else if (act === 'ptoSaveEx'){ const X = S.PT; if (X && !X.error){ const t = TX.typeOf(S.pto.exType || (X.q.start != null ? 'Half day PTO' : 'PTO')); const e = { id: TX.newId(), provider: X.q.prov, closed: false, type: t.type, kind: t.kind, from: X.q.from, to: X.q.to, start: X.q.start, end: X.q.end, cov: '', useTpl: false, status: 'Pending', submitted: null, source: 'Manual', note: 'From PTO impact', by: S.name || '', updated: new Date().toISOString() }; S.pto.exId = e.id; await exWrite(S.data.exAll.concat([e]), `Saved ${t.type.toLowerCase()} for ${X.q.prov.split(',')[0]}. It stays Pending until it’s submitted.`); } }
    else if (act === 'ptoAdminEx'){ const X = S.PT; if (X && X.adminBlocks.length && await ask(`Add ${X.adminBlocks.length} admin-time block${X.adminBlocks.length === 1 ? '' : 's'} for ${esc(X.q.prov)}? Those slots become admin on the template (the grid itself doesn’t change).`, 'Add admin time')){ const now = new Date().toISOString(); const add = X.adminBlocks.map(b => ({ id: TX.newId() + b.date + b.start, provider: X.q.prov, closed: false, type: 'Admin time', kind: 'admin', from: b.date, to: b.date, start: b.start, end: b.end, cov: '', useTpl: false, status: 'Approved', submitted: TE.todaySerial(), source: 'Manual', note: `Admin moved for time off ${TE.mdy(X.q.from)}`, by: S.name || '', updated: now })); await exWrite(S.data.exAll.concat(add), `Added ${add.length} admin-time block${add.length === 1 ? '' : 's'}.`); } }
    else if (act === 'expXlsx') await exportXlsx();
    else if (act === 'expHtml') exportHtml(false);
    else if (act === 'expPrint') exportHtml(true);
    else if (act === 'expTimeOff') await exportTimeOff();
    else if (act === 'bdProposal') await bdProposal();
    else if (act === 'ckSave') await ckSave();
    else if (act === 'coShow'){ S.coShow = a.dataset.v; render(); }
    else if (act === 'coOpen'){ S.coShow = 'To reschedule'; render(); }
    else if (act === 'coTry'){ const i = S.CO.items.find(x => x.key === a.dataset.k); if (i) await coSet(i.key, { attempts: (i.attempts || 0) + 1, last: TE.todaySerial() + (new Date().getHours() * 60 + new Date().getMinutes()) / 1440, status: i.status === 'To reschedule' ? 'Unsuccessful' : i.status }, `Logged attempt ${(i.attempts || 0) + 1} for ${i.code}.`); }
    else if (act === 'coUse'){ const i = S.CO.items.find(x => x.key === a.dataset.k); if (i && i.rebook) await coSet(i.key, { status: 'Rescheduled', newDate: i.rebook.date, newTime: i.rebook.start, newProv: i.rebook.prov }, `${i.code} marked rescheduled to ${TE.mdy(i.rebook.date)}.`); }
    else if (act === 'coNote') coNoteDialog(a.dataset.k);
    else if (act === 'coNoteSave'){ const note = $('#coNoteText').value.trim(); closeModal(); await coSet(a.dataset.k, { note }, 'Note saved.'); }
    else if (act === 'coWl') coWlFrom(a.dataset.k);
    else if (act === 'copyCo'){ const X = S.CO; const list = X.items.filter(i => i.status === 'To reschedule' || i.status === 'Unsuccessful'); await copyTable('Call-outs: visits to reschedule', [['Pat Name', i => i.code], ['MRN', i => i.mrn], ['Visit', i => ptoWhen(i.date, i.start)], ['Provider', i => i.prov], ['Visit type', i => i.event], ['Because of', i => `${i.e.type} ${TX.datesText(i.e)}`], ['Status', i => i.status], ['Attempts', i => i.attempts]], list, `Copied ${list.length} visits.`); }
    else if (act === 'tmDrill'){ const t = tmsState(); t.drill.push({ by: a.dataset.by, key: a.dataset.v }); render(); window.scrollTo(0, 0); }
    else if (act === 'tmCrumb'){ const t = tmsState(); t.drill = t.drill.slice(0, +a.dataset.i); render(); }
    else if (act === 'tmExport'){ download(`TMS access ${stamp()}.html`, new Blob([tmsReportHtml()], { type: 'text/html' })); toast('ok', 'Saved. Open it in any browser to group, drill in and filter. It has LASFIR codes and MRNs: keep it in MHS OneDrive or SharePoint.', 9000); }
    else if (act === 'tmCopy'){ const pts = TA.tmsPatients(tmsData().recs, tmFilt()); await copyTable('TMS patients', [['Pat Name', p => p.code], ['MRN', p => p.mrn], ['Payer', p => p.payers], ['Clinic', p => p.locs], ['Device', p => p.devices], ['Treatments', p => p.treatments], ['Accelerated days', p => p.accelDays]], pts, `Copied ${pts.length} patients.`); }
    else if (act === 'rgSave') await rgSave();
    else if (act === 'wlDay'){ const d = +a.dataset.v, f = S.wlf; f.days = f.days.includes(d) ? f.days.filter(x => x !== d) : f.days.concat([d]); render(); }
    else if (act === 'wlAdd') await wlAdd();
    else if (act === 'wlSet'){ const list = S.WL.map(w => w.id === a.dataset.id ? Object.assign({}, w, { status: a.dataset.v }) : w); await wlWrite(list, a.dataset.v === 'Removed' ? 'Removed from the waitlist.' : `Marked ${a.dataset.v.toLowerCase()}.`); }
    else if (act === 'exSave') await exSave();
    else if (act === 'exClear'){ S.exf = EX_BLANK(); render(); }
    else if (act === 'exEdit'){ const e = S.data.exAll.find(x => x.id === a.dataset.id); if (e){ S.exf = exFormFrom(e); render(); window.scrollTo(0, 0); } }
    else if (act === 'exRemove'){ const e = S.data.exAll.find(x => x.id === a.dataset.id); if (e && await ask(`Remove ${esc(e.type.toLowerCase())} for ${esc(e.closed ? 'the clinic' : e.provider)}, ${esc(TX.datesText(e))}? The slots open again everywhere. The row stays on the tab, marked Removed.`, 'Remove')) await exSet(e.id, { status: 'Removed' }, 'Removed.'); }
    else if (act === 'exSubmitted'){ const e = S.data.exAll.find(x => x.id === a.dataset.id); if (e) await exSet(e.id, { status: 'Submitted', submitted: TE.todaySerial() }, 'Marked submitted. It shows as validated once NextGen has the PTO.'); }
    else if (act === 'exImpact'){ const e = a.dataset.id ? S.data.exAll.find(x => x.id === a.dataset.id) : (() => { const f = S.exf; return { id: '', closed: f.type === 'Clinic closed', provider: f.provider, from: TE.parseDate(f.from), to: TE.parseDate(f.to || f.from), start: f.start ? TE.parseTime(f.start) : null, end: f.end ? TE.parseTime(f.end) : null }; })(); if (e) exToImpact(e); }
    else if (act === 'exAdopt'){ const g = S.EXV && S.EXV.orphans[+a.dataset.i]; if (g){ S.exf = Object.assign(EX_BLANK(), { provider: g.prov, from: TE.iso(g.from), to: TE.iso(g.to), start: g.start != null ? hm24(g.start) : '', end: g.end != null ? hm24(g.end) : '', status: 'Submitted', note: 'From NextGen PTO' }); render(); window.scrollTo(0, 0); } }
    else if (act === 'writePto') await writePto();
    else if (act === 'sePill'){ S.sePill = S.sePill === a.dataset.v ? '' : a.dataset.v; renderKeepFocus(); }
    else if (act === 'seBen'){ S.seBen = S.seBen === a.dataset.v ? '' : a.dataset.v; renderKeepFocus(); }
    else if (act === 'seNote') seNoteDialog(a.dataset.m);
    else if (act === 'sePayerNote') sePayerNoteDialog(a.dataset.p);
    else if (act === 'seNoteSave'){ const r = seRow(a.dataset.m), note = $('#seNoteText').value.trim(); closeModal(); await seWrite({ Kind: 'Note', Key: a.dataset.m, MRN: r.MRN, LASFIR: r.LASFIR, Note: note }); }
    else if (act === 'seTaskNote') seTaskNoteDialog(a.dataset.k);
    // no Value: workRows keeps the tick as it is (a note-only row leaves Done alone)
    else if (act === 'seTaskNoteSave'){ const k = a.dataset.k, r = seRow(k.split('|')[0]), note = $('#seNoteText').value.trim(); closeModal(); await seWrite({ Kind: 'Task done', Key: k, MRN: r.MRN, LASFIR: r.LASFIR, Note: note }); }
    else if (act === 'sePayerNoteSave'){ const card = $('#seCard').value.trim(), note = $('#seNoteText').value.trim(); closeModal(); await seWrite({ Kind: 'Payer note', Key: a.dataset.p, Value: card, Note: note }); }
    // 1.2.0: OK to collect (Yes / No, with who and when), desk collections, and the patient lookup
    else if (act === 'seOk'){ const r = seRow(a.dataset.m); await seWrite({ Kind: 'OK to collect', Key: a.dataset.m, MRN: r.MRN, LASFIR: r.LASFIR, Value: a.dataset.v }); }
    else if (act === 'seCollect') seCollectDialog(a.dataset.m);
    else if (act === 'seCollectSave') await seCollectSave(a.dataset.m);
    else if (act === 'seCollectUndo'){ const r = seRow(a.dataset.m); if (await ask('Take this collection off? It hasn’t reached the admin yet.')) await seWrite({ Kind: 'Collected', Key: a.dataset.k, MRN: r.MRN, LASFIR: r.LASFIR, Value: '', Note: '' }); }
    else if (act === 'lkSetup') lookupSetupDialog();
    else if (act === 'lkSave') lookupSave();
    else if (act === 'lkForget'){ LS.set(CTTLookup.STORE_KEY, ''); render(); }
    else if (act === 'lkGo') await lookupRun({ mrn: $('#lkMrn').value, purpose: 'unscheduled', reason: $('#lkReason').value, note: $('#lkNote').value });
    else if (act === 'seMore'){ const r = seRow(a.dataset.m); await lookupRun({ mrn: r.MRN || r.key, purpose: 'scheduled' }); }
    else if (act === 'lkRetry'){ const q = Object.assign({}, S.lk.q, { note: $('#lkNote2').value }); closeModal(); await lookupRun(q); }
    else if (act === 'lkCheck'){ const q = Object.assign({}, S.lk.q, { purpose: 'request-check' }); closeModal(); await lookupRun(q); }
    else if (act === 'lkClose'){ S.lk = null; closeModal(); }
  } catch (err){ console.error(err); busy(false); toast('bad', esc(err.message || String(err)), 9000); }
});
// Enter in the add-name field adds it
document.addEventListener('keydown', e => { if (e.key === 'Enter' && e.target && e.target.id === 'whoNew'){ e.preventDefault(); addUser().catch(err => { console.error(err); toast('bad', esc(err.message || String(err)), 9000); }); } });
// search re-draws the list only, so the box keeps focus while typing
document.addEventListener('input', e => { const t = e.target; if (t.dataset && t.dataset.act === 'seQ' && S.E){ S.seQ = t.value; const box = $('#seList'); if (box) box.innerHTML = seListHTML(); } });
document.addEventListener('change', async e => {
  const t = e.target;
  if (t.dataset.f){ S.f[t.dataset.f] = t.value; run(); render(); return; }
  if (t.dataset.tm){ const st = tmsState(); st[t.dataset.tm] = t.value; if (t.dataset.tm !== 'by' && t.dataset.tm !== 'trend') S.TMA = null; render(); return; }
  if (t.dataset.rg != null){ S.rgEdit[t.dataset.rg] = t.value; return; }
  if (t.dataset.dm){ S.dm[t.dataset.dm] = t.value; render(); return; }
  if (t.dataset.bd){ S.bd[t.dataset.bd] = t.value; render(); return; }
  if (t.dataset.ck){ S.ck[t.dataset.ck] = t.value; render(); return; }
  if (t.dataset.wlf){ S.wlf[t.dataset.wlf] = t.value; return; }
  if (t.dataset.co){ const i = S.CO.items.find(x => x.key === t.dataset.co); const ch = { status: t.value }; if (t.value === 'Rescheduled' && i && i.newDate == null && i.rebook) Object.assign(ch, { newDate: i.rebook.date, newTime: i.rebook.start, newProv: i.rebook.prov }); await coSet(t.dataset.co, ch, `${i ? i.code : 'Visit'}: ${t.value}.`); if (t.value === 'Waitlisted') coWlFrom(t.dataset.co); return; }
  if (t.dataset.exf){ const k = t.dataset.exf; S.exf[k] = t.type === 'checkbox' ? t.checked : t.value; if (k === 'from' && (!S.exf.to || S.exf.to < t.value)) S.exf.to = t.value; if (k === 'type' && t.value === 'Clinic closed'){ S.exf.provider = ''; S.exf.cov = ''; } render(); return; }
  if (t.dataset.act === 'exPast'){ S.exPast = t.checked; render(); return; }
  if (t.dataset.pto){ const k = t.dataset.pto; S.pto[k] = t.type === 'checkbox' ? t.checked : t.value; if (k !== 'exType') S.pto.exId = ''; if (k === 'from' && (!S.pto.to || S.pto.to < t.value)) S.pto.to = t.value; ptoRun(); render(); return; }
  if (t.dataset.o){ S.opts[t.dataset.o] = t.type === 'number' ? +t.value : t.value; await S.store.setDoc('ctOpts', S.opts); run(); render(); return; }
  const act = t.dataset.act;
  try {
    if (act === 'heatMetric'){ S.heatMetric = t.value; render(); }
    else if (act === 'trendType'){ S.trendType = t.value; render(); }
    else if (act === 'impactWhy'){ S.impactWhy = t.value; render(); }
    else if (act === 'recallState'){ S.recallState = t.value; render(); }
    else if (act === 'importEskStatus' && t.files[0]) await importEskStatus(t.files[0]);
    else if (act === 'importPayerRules' && t.files[0]) await importPayerRules(t.files[0]);
    else if (act === 'importAppts' && t.files[0]) await importAppts(t.files[0]);
    else if (act === 'importEsk' && t.files[0]) await importEsk(t.files[0]);
    else if (act === 'tplCopy') fillTemplateDefaults();
    else if (act === 'seDone'){ const r = seRow(t.dataset.m); await seWrite({ Kind: 'Task done', Key: t.dataset.k, MRN: r.MRN, LASFIR: r.LASFIR, Value: t.checked ? 'Yes' : 'No' }); }
    else if (act === 'seRv'){ const r = seRow(t.dataset.m); await seWrite({ Kind: 'Re-verify anyway', Key: t.dataset.m, MRN: r.MRN, LASFIR: r.LASFIR, Value: t.checked ? 'On' : 'Off' }); }
    else if (act === 'seTemplates'){ S.opts.templates = t.checked ? 'On' : ''; await S.store.setDoc('ctOpts', S.opts); render(); }
  } catch (err){ console.error(err); busy(false); toast('bad', esc(err.message || String(err)), 9000); }
});

let xlsxP = null;
function loadXLSX(){ return xlsxP || (xlsxP = new Promise(res => { if (window.XLSX) return res(true); const s = document.createElement('script'); s.src = 'assets/xlsx.full.min.js?v=' + APP_VERSION; s.onload = () => res(!!window.XLSX); s.onerror = () => { xlsxP = null; res(false); }; document.head.appendChild(s); })); }
async function readFileAoa(file){
  if (!(await loadXLSX())) throw new Error('Couldn’t load the spreadsheet reader. Check the connection and try again.');
  const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: false, raw: false });
  return wb;
}
async function importAppts(file){
  busy(true, 'Reading the report…');
  const wb = await readFileAoa(file);
  let best = null;
  for (const n of wb.SheetNames){ const aoa = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' }); const h = TE.findHeader(aoa); if (h){ best = { aoa, h }; break; } }
  busy(false);
  if (!best) throw new Error('That file has no Appt Date / Provider / Event / Status header row. Use the NextGen Appointments Listing report.');
  // keep only columns that have something in them
  const W = Math.max(...best.aoa.map(r => r.length)); const keepC = []; for (let c = 0; c < W; c++) if (best.aoa.some(r => String(r[c] ?? '').trim())) keepC.push(c);
  const aoa = best.aoa.map(r => keepC.map(c => r[c] ?? ''));
  const parsed = TE.parseAppts(aoa);
  if (!(await ask(`Replace the <b>${esc(S.data.ap ? S.data.ap.sheet : SHEETS.appt)}</b> tab with ${parsed.rows.length.toLocaleString()} visits (${TE.mdy(parsed.min)} – ${TE.mdy(parsed.max)})?`, 'Replace'))) return;
  busy(true, `Writing ${parsed.rows.length.toLocaleString()} visits…`);
  await S.store.replaceAppts(S.data.ap ? S.data.ap.sheet : SHEETS.appt, aoa, keepC.indexOf(best.h.cols.date) >= 0 ? keepC.indexOf(best.h.cols.date) : null);
  busy(false); toast('ok', 'Appointment list updated.'); await reload();
}
async function importEsk(file){
  const wb = await readFileAoa(file);
  const sheets = {}; for (const n of ['About', 'Providers', 'DayPart', 'Frequencies', 'Weekly']) if (wb.Sheets[n]) sheets[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' });
  const m = TE.readAccessModel(sheets); if (m.error) throw new Error(m.error);
  delete m.weekly;   // keep the stored copy small
  S.esk = m; await S.store.setDoc('ctEsk', m); toast('ok', `Loaded the ${esc(m.modality)} access model (${m.providers.length} providers).`); S.view = 'access'; render();
}

// lookup tabs: create or top up, never overwrite what a PM typed
async function writeSlotTypes(){
  const have = new Set(S.data.st.map(r => String(r.type).toLowerCase()));
  const base = S.data.stExists ? S.data.st.map(r => [r.type, r.kind, r.accepts, r.notes || '']) : TE.DEFAULT_SLOT_TYPES.map(r => r.slice());
  const inBase = new Set(base.map(r => String(r[0]).toLowerCase()));
  for (const t of S.data.templates) for (const s of t.slots){ const k = s.type.toLowerCase(); if (!inBase.has(k)){ inBase.add(k); const g = TE.slotTypeOf(new Map(), s.type); base.push([s.type, g.kind === 'blocked' ? 'Blocked' : 'Clinical', g.any ? '*' : '', 'Added from a template; fill in Accepts']); } }
  busy(true, 'Writing Slot Types…'); await S.store.writeSheet(SHEETS.st, [['Slot type', 'Kind', 'Accepts', 'Notes']].concat(base), { keepFormat: true }); busy(false);
  toast('ok', `${SHEETS.st} tab has ${base.length} slot types.`); await reload();
}
async function writeRef(){
  const R = S.R; const roleGuess = r => { const c = TE.classify(TE.buildRef([r]), r.event); return c.kind === 'pt' ? ROLE_LABEL[c.role] : ''; };
  const rows = S.data.ref.map(r => [r.event, r.resType, r.sched, r.cls, r.sl, r.elig, r.role || roleGuess(r)]);
  const seen = new Set(rows.map(r => String(r[0]).toLowerCase()));
  const events = S.data.ap && !S.data.ap.error ? [...new Set(S.data.ap.rows.map(a => a.event).filter(Boolean))] : [];
  let added = 0;
  for (const ev of events.sort()) if (!seen.has(ev.toLowerCase())){ const g = TE.classify(new Map(), ev); rows.push([ev, 'Provider', g.kind === 'ignore' ? 'Reference/Hold Only' : g.kind === 'nonpt' ? 'Admin' : 'Clinical', g.cls, g.sl, g.kind === 'ignore' ? 'No' : 'Always', g.kind === 'pt' ? ROLE_LABEL[g.role] : '']); added++; }
  busy(true, 'Writing Ref…'); await S.store.writeSheet(SHEETS.ref, [['Event', 'Resource Type', 'Schedule Classification', 'Event Class', 'Service Line', 'Template Eligible', 'Role']].concat(rows), { keepFormat: true }); busy(false);
  toast('ok', added ? `Added ${added} events to ${SHEETS.ref}. Check their Event Class, Service Line and Role.` : `${SHEETS.ref} already lists every event.`); await reload();
}
async function writeProviders(){
  const R = S.R; const rows = S.data.prov.map(p => [p.name, p.label, p.cred, p.include ?? '']);
  const seen = new Set(rows.map(r => r[0]));
  const names = S.data.ap && !S.data.ap.error ? [...new Set(S.data.ap.rows.map(a => a.prov).filter(Boolean))].sort() : [];
  for (const n of names) if (!seen.has(n)){ const t = R && R.templates.find(x => x.provider === n); rows.push([n, t ? t.label : '', TE.credentialOf(n), TE.isPersonResource(n) ? '' : 'No']); }
  busy(true, 'Writing Providers…'); await S.store.writeSheet(SHEETS.prov, [['NextGen provider', 'Template label', 'Credential', 'Include']].concat(rows), { keepFormat: true }); busy(false);
  toast('ok', `${SHEETS.prov} tab has ${rows.length} rows.`); await reload();
}

// new template tab in the standard (provider configurable) layout
function newTemplateDialog(){
  const R = S.R; const people = R ? R.people.slice().sort() : [];
  openModal(`<h2>New template tab</h2>
    <div class="fld">Provider (as in NextGen)<select id="tpProv">${people.map(p => `<option>${esc(p)}</option>`).join('')}<option value="">Someone not on the report…</option></select></div>
    <div class="fld">Label on the template (usually last name)<input id="tpLabel"></div>
    <div class="fld">Location<input id="tpLoc"></div>
    <div class="fld">Effective from<input id="tpFrom" type="date" value="${TE.iso(TE.todaySerial())}"></div>
    <div class="row"><div class="fld" style="flex:1">Day starts<input id="tpStart" type="time" value="08:00"></div><div class="fld" style="flex:1">Day ends<input id="tpEnd" type="time" value="18:00"></div><div class="fld" style="flex:1">Slot length (min)<input id="tpStep" type="number" value="30" min="5" max="120"></div></div>
    <div class="fld">Start from<select id="tpCopy" data-act="tplCopy"><option value="">A blank grid</option>${S.data.templates.map((t, i) => `<option value="${i}">Copy ${esc(t.sheet)} · ${esc(t.label)}</option><option value="${i}:e">${esc(t.sheet)} · ${esc(t.label)} layout, empty grid</option>`).join('')}</select></div>
    <div class="small muted">Copying an existing template is how you record a revision: give the copy a new Effective From date and edit it. The old tab keeps measuring the weeks before. A copy keeps that tab’s colors, dropdowns and formulas, and its times; the start, end and slot length above only apply to a blank grid.</div>
    <div class="row" style="margin-top:12px"><button class="btn primary" data-act="makeTemplate">Create tab</button><button class="btn" data-act="close">Cancel</button></div>`);
  const sync = () => { const p = $('#tpProv').value; $('#tpLabel').value = p ? (TE.lastName(p).replace(/^./, c => c.toUpperCase())) : ''; const locs = {}; (S.data.ap.rows || []).filter(a => a.prov === p && a.loc).forEach(a => { locs[a.loc] = (locs[a.loc] || 0) + 1; }); $('#tpLoc').value = Object.entries(locs).sort((a, b) => b[1] - a[1]).map(x => x[0])[0] || ''; };
  $('#tpProv').addEventListener('change', sync); sync();
}
function fillTemplateDefaults(){ const i = $('#tpCopy').value; if (i === '') return; const t = S.data.templates[parseInt(i, 10)]; $('#tpStart').value = hm(t.start); $('#tpEnd').value = hm(t.end); $('#tpStep').value = t.step; if (t.location) $('#tpLoc').value = t.location; }
const hm = m => String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');
async function makeTemplate(){
  const prov = $('#tpProv').value, label = $('#tpLabel').value.trim(), loc = $('#tpLoc').value.trim(), from = TE.parseDate($('#tpFrom').value);
  const start = TE.parseTime($('#tpStart').value), end = TE.parseTime($('#tpEnd').value), step = +$('#tpStep').value || 30;
  if (!label) throw new Error('Give the template a label.'); if (start == null || end == null || end <= start) throw new Error('Check the start and end times.');
  const pick = $('#tpCopy').value; const src = pick === '' ? null : S.data.templates[parseInt(pick, 10)];
  const sheetName = base => { let name = base, n = 2; while (S.data.names.some(x => x.toLowerCase() === name.toLowerCase())) name = (base.slice(0, 28) + ' ' + n++); return name; };
  if (src && S.data.grids[src.sheet]){
    // copy the PM's own tab so its colors, dropdowns and formulas come along
    const sibs = S.data.templates.filter(t => t.sheet === src.sheet);
    const plan = TE.copyPlan(src, sibs, S.data.grids[src.sheet], { label, title: src.title && src.at.title ? (prov || label) : '', location: loc, from, today: TE.todaySerial(), empty: pick.endsWith(':e') });
    if (plan.error) throw new Error(plan.error);
    const name = sheetName(`TPL ${label} ${from != null ? TE.iso(from) : ''}`.replace(/[\\/?*\[\]:]/g, '').slice(0, 31).trim());
    closeModal(); busy(true, 'Copying the template tab…');
    await S.store.copyTemplate(Object.assign(plan, { src: src.sheet, sheet: name, dvSource: `='${SHEETS.st}'!$A$2:$A$300` }));
    busy(false); toast('ok', `Created “${esc(name)}” from “${esc(src.sheet)}” with its formatting. ${plan.clearSlots ? 'Fill the grid' : 'Edit the slots'}, then Refresh.`); await reload();
    return;
  }
  const times = []; for (let m = start; m < end; m += step) times.push(m);
  const cells = [[], [prov || label], ['Effective From:', from ?? '', '', 'Effective To:', ''], ['Location:', loc, 'Weekly Clinic Template', '', 'Last Modified:', TE.todaySerial()], ['Provider:', label, label, label, label, label], ['Time', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']];
  for (const m of times){ const row = [m / 1440]; for (let d = 1; d <= 5; d++){ const s = src && src.slots.find(x => x.dow === d && x.min === m); row.push(s ? s.type : ''); } cells.push(row); }
  cells[3][8] = 'Event Types'; cells[3][9] = 'Slots'; cells[3][10] = 'Hours'; ['M', 'T', 'W', 'TH', 'F'].forEach((x, i) => { cells[3][11 + i] = x; });
  const base = `TPL ${label} ${from != null ? TE.iso(from) : ''}`.replace(/[\\/?*\[\]:]/g, '').slice(0, 31).trim();
  const name = sheetName(base);
  closeModal(); busy(true, 'Creating the template tab…');
  await S.store.createTemplate({ sheet: name, cells, times, step });
  busy(false); toast('ok', `Created “${esc(name)}”. Fill the grid from the dropdowns, then Refresh.`); await reload();
}

// report tabs: counts only
async function writeReports(){
  const R = S.R; if (!R) return;
  const P = x => x == null ? '' : Math.round(x * 1000) / 1000;
  const scope = `${TE.mdy(R.from)} – ${TE.mdy(R.to)}; as of ${TE.mdy(R.asOf)}${S.f.loc ? '; ' + S.f.loc : ''}${S.f.prov ? '; ' + S.f.prov : ''}${S.f.sl ? '; ' + S.f.sl : ''}`;
  busy(true, 'Writing report tabs…');
  const pf = { numFmt: {} };
  const provH = ['Provider', 'Credential', 'Has template', 'Clinical slots', 'Filled %', 'Kept use %', 'Template fit %', 'Open slots', 'Slots to admin', 'PTO slots', 'Visits', 'Kept', 'No-show %', 'Cancel %', 'Late cancel %', 'Visits in blocked time', 'Visits outside template hours', 'Double-booked', 'Booked ahead %', 'Scope'];
  const pr = [...R.byProv].sort((a, b) => b.supply - a.supply).map(p => [p.key, credOf(p.key), R.tByProv.has(p.key) ? 'Yes' : 'No', p.supply, P(p.fill), P(p.util), P(p.fit), p.open, p.admin, p.pto, p.aAll, p.aKept, P(p.nsRate), P(p.cxRate), R.hasLate ? P(p.lcRate) : '', p.inBlocked, p.offTemplate, p.dbl, P(p.futFill), scope]);
  const t = R.total; pr.push(['All', '', '', t.supply, P(t.fill), P(t.util), P(t.fit), t.open, t.admin, t.pto, t.aAll, t.aKept, P(t.nsRate), P(t.cxRate), R.hasLate ? P(t.lcRate) : '', t.inBlocked, t.offTemplate, t.dbl, P(t.futFill), scope]);
  const pc = c => Object.fromEntries(c.map(i => [i, '0.0%']));
  await S.store.writeSheet('TA Summary', [provH].concat(pr), { numFmt: pc([4, 5, 6, 12, 13, 14, 18]) });
  await S.store.writeSheet('TA Slot Types', [['Slot type', 'Slots', 'Filled %', 'Template fit %', 'Kept as intended', 'Kept, other visit', 'No-show', 'Open', 'To admin', 'PTO', 'Booked ahead %', 'Most common other visits', 'Kept, release booking']].concat(R.byType.filter(r => r.supply || r.futSupply).sort((a, b) => b.supply - a.supply).map(r => [r.key, r.supply, P(r.fill), P(r.fit), r.keptFit, r.keptOff, r.ns, r.open, r.admin, r.pto, P(r.futFill), Object.entries(R.offMix[r.key] || {}).sort((a, b) => b[1] - a[1]).slice(0, 3).map(x => `${x[0]} (${x[1]})`).join(', '), r.keptRel])), { numFmt: pc([2, 3, 10]) });
  const vr = (dim, rows) => rows.filter(r => r.aAll).sort((a, b) => b.aAll - a.aAll).map(r => [dim, r.key, r.aAll, r.aKept, r.aNS, r.aCx, P(r.nsRate), P(r.cxRate), R.hasLate ? P(r.lcRate) : '', r.leadMed == null ? '' : r.leadMed]);
  await S.store.writeSheet('TA Visit Types', [['Group', 'Value', 'Visits', 'Kept', 'No-show', 'Cancelled', 'No-show %', 'Cancel %', 'Late cancel %', 'Median lead days']].concat(vr('Service line', R.bySL), vr('Event class', R.byClass), vr('Event', R.byEvent), vr('Day', R.byDow), vr('Hour', R.byHour.filter(h => typeof h.key === 'number').map(h => Object.assign({}, h, { key: TE.hourLabel(h.key) })))), { numFmt: pc([6, 7, 8]) });
  await S.store.writeSheet('TA Weekly', [['Week of (Sun)', 'Clinical slots', 'Filled %', 'Template fit %', 'Visits', 'Kept', 'No-show %', 'Cancel %', 'Late cancel %', 'Visits outside template', 'Future template slots', 'Booked ahead %']].concat(R.byWeek.map(w => [w.key, w.supply, P(w.fill), P(w.fit), w.aAll, w.aKept, P(w.nsRate), P(w.cxRate), R.hasLate ? P(w.lcRate) : '', w.inBlocked + w.offTemplate, w.futSupply, P(w.futFill)])), { numFmt: Object.assign({ 0: 'm/d/yyyy' }, pc([2, 3, 6, 7, 8, 11])) });
  const hours = [...new Set(R.heat.map(h => +String(h.key).split('|')[1]))].sort((a, b) => a - b); const H = new Map(R.heat.map(h => [h.key, h]));
  await S.store.writeSheet('TA Heatmap', [['Filled % by day and hour'].concat(hours.map(TE.hourLabel))].concat([1, 2, 3, 4, 5].map(d => [TE.DAYS[d]].concat(hours.map(h => { const c = H.get(d + '|' + h); return c && c.supply ? P(c.fill) : ''; })))), { numFmt: Object.fromEntries(hours.map((h, i) => [i + 1, '0%'])) });
  await S.store.writeSheet('TA 3NA', [['As of', 'Provider', 'Slot type', 'Next available (days)', '3NA (days)', 'Open slots ahead', 'Third open slot']].concat(R.threeNa.map(x => [R.asOf, x.prov, x.type, x.next ?? '', x.third ?? '', x.open, x.thirdDate ?? ''])), { numFmt: { 0: 'm/d/yyyy', 6: 'm/d/yyyy' } });
  await S.store.writeSheet('TA Exceptions', [['Date', 'Time', 'Provider', 'Event', 'Status', 'Why', 'Minutes outside template']].concat(R.exceptions.map(e => [e.date, TE.hhmm(e.time), e.prov, e.event, e.status, e.why, e.min])), { numFmt: { 0: 'm/d/yyyy' } });
  const C = S.C; let extra = '';
  if (C){
    await S.store.writeSheet('TA Cadence', [['Provider', 'Service line', 'Patients', 'Kept visits', 'Visits per patient', 'Returning patients', 'Mean gap (days)', 'Median gap (days)', 'Mode (wks)', 'Mode share', 'No-shows', 'Cancels', 'No-show %'].concat(C.cad.hist, ['Scope'])].concat(C.cad.rows.map(r => [r.prov, r.bucket, r.patients, r.kept, P(r.perPt), r.returning, P(r.mean), r.median ?? '', r.modeWk ?? '', P(r.modeShare), r.ns, r.cx, P(r.nsRate)].concat(r.hist, [scope]))), { numFmt: pc([9, 12]) });
    await S.store.writeSheet('TA Funnel', [['Provider', 'Service line', 'Consult slots', 'Consult hours', 'Consults kept', 'Consult fill %', 'Started', 'Pending', 'Conversion %', 'Median days to start', 'Start visit (min)', 'Start hours offered', 'Start hours used', 'Start hours needed', 'Offered vs needed', 'Scope']].concat(C.fun.map(r => [r.prov, r.sl, r.consultSlots, P(r.consultHours), r.consults, P(r.consultFill), r.converted, r.pending, P(r.rate), r.medDays ?? '', r.startLen, P(r.startHoursOffered), P(r.startHoursUsed), P(r.startHoursNeeded), r.flag, scope])), { numFmt: pc([5, 8]) });
    await S.store.writeSheet('TA Flex Usage', [['Provider', 'Slot type', 'Accepts', 'Offered', 'Used', 'Use %', 'Consult', 'Start', 'Treatment', 'Follow-up', 'Release bookings', 'Release share', 'Scope']].concat(C.flex.map(r => [r.prov, r.type, r.accepts.map(x => ROLE_LABEL[x]).join(', ') || 'Anything', r.offered, r.used, P(r.useRate), r.roles.consult || 0, r.roles.start || 0, r.roles.treatment || 0, r.roles.followup || 0, r.release, P(r.releaseShare), scope])), { numFmt: pc([5, 11]) });
    extra = ', TA Cadence, TA Funnel, TA Flex Usage';
  }
  if (S.P){
    await S.store.writeSheet('TA ESK Payer Rules', [['Payer on the report', 'Rule', 'ESK visits', 'With an MD', 'With an NP', 'NP may bill', 'Besse', 'Outside the rules', 'Upcoming outside the rules', 'Scope']].concat(S.P.byPayer.map(g => [g.payer, g.rule, g.visits, g.md, g.np, g.npSteps || '', g.rule ? g.besse : '', g.blocked, g.upcomingBlocked, scope])));
    extra += ', TA ESK Payer Rules';
  }
  busy(false); toast('ok', `Wrote TA Summary, TA Slot Types, TA Visit Types, TA Weekly, TA Heatmap, TA 3NA, TA Exceptions${extra}.`);
}
// patient-level tabs: LASFIR codes only, never names or record numbers
async function writePatientTabs(){
  const C = S.C; if (!C) return;
  if (!(await ask('Write PT Recall, PT Slot Matches and PT Cadence Patients? They list patients by LASFIR code (no names or record numbers), so share this workbook only with people who may see patient-level schedules.', 'Write tabs'))) return;
  busy(true, 'Writing patient tabs…');
  await S.store.writeSheet('PT Recall', [['As of', 'LASFIR', 'Provider', 'Service line', 'Clinic', 'Last seen', 'Days since', 'Usual interval (days)', 'State', 'Since last visit', 'Next booked', 'ESK Tracker', 'Return date', 'Pause reason']].concat(C.rc.map(r => [S.R.asOf, r.code || '(check name)', r.prov, r.bucket, r.loc, r.last, r.daysSince, r.exp ?? '', (STATE[r.state] || [0, r.state])[1], r.post, r.next ?? '', r.tracker, r.ret ?? '', r.reason])), { numFmt: { 0: 'm/d/yyyy', 5: 'm/d/yyyy', 10: 'm/d/yyyy', 12: 'm/d/yyyy' } });
  await S.store.writeSheet('PT Slot Matches', [['LASFIR', 'Service line', 'State', 'Usual provider', 'Slot provider', 'Slot date', 'Slot time', 'Slot type', 'Why it fits']].concat(C.matches.map(x => [x.code || '(check name)', x.bucket, (STATE[x.state] || [0, x.state])[1], x.patientProv, x.prov, x.date, TE.hhmm(x.min), x.type, x.why])), { numFmt: { 5: 'm/d/yyyy' } });
  await S.store.writeSheet('PT Cadence Patients', [['LASFIR', 'Provider', 'Service line', 'Kept visits', 'First seen', 'Last seen', 'Mean gap (days)', 'Last gap (days)', 'Tele %']].concat(C.cad.patients.map(p => [p.code || '(check name)', p.prov, p.bucket, p.kept, p.first, p.last, p.meanGap == null ? '' : Math.round(p.meanGap * 10) / 10, p.lastGap ?? '', p.telePct == null ? '' : Math.round(p.telePct * 1000) / 1000])), { numFmt: { 4: 'm/d/yyyy', 5: 'm/d/yyyy', 8: '0%' } });
  busy(false); toast('ok', 'Wrote PT Recall, PT Slot Matches and PT Cadence Patients.');
}
// the call list grouped by clinic, as a table to paste into an email or Teams (LASFIR only, like the Confirmations tool)
async function copyOutreach(){
  const C = S.C; if (!C) return;
  const list = (S.recallState === 'call' ? C.rc.filter(r => TC.CALL.has(r.state)) : S.recallState ? C.rc.filter(r => r.state === S.recallState) : C.rc);
  if (!list.length){ toast('warn', 'Nobody on this list.'); return; }
  const first = new Map(); for (const x of C.matches){ const k = x.code + '|' + x.bucket; if (!first.has(k)) first.set(k, x); }
  const cols = [['Pat Name', r => r.code || '(check name)'], ['Service line', r => r.bucket], ['Provider', r => r.prov], ['Last seen', r => TE.mdy(r.last)], ['Days since', r => r.daysSince], ['Usual interval', r => r.exp == null ? '' : r.exp + ' d'], ['State', r => (STATE[r.state] || [0, r.state])[1]], ['Since last visit', r => r.post], ['ESK Tracker', r => r.tracker], ['First open slot', r => { const m = first.get(r.code + '|' + r.bucket); return m ? `${TE.mdy(m.date)} ${TE.hhmm(m.min)} ${m.type} (${m.prov.split(',')[0]})` : ''; }]];
  const groups = new Map(); for (const r of list){ const k = r.loc || 'No location'; if (!groups.has(k)) groups.set(k, []); groups.get(k).push(r); }
  const th = 'style="background:#1f4e79;color:#fff;text-align:left;padding:6px 8px;font-family:Aptos Display,Aptos,Calibri,Arial,sans-serif;border:1px solid #ccc;font-size:12px"';
  const td = 'style="padding:6px 8px;font-family:Aptos Display,Aptos,Calibri,Arial,sans-serif;border:1px solid #ccc;font-size:12px;vertical-align:top"';
  let html = '', text = '';
  for (const [loc, rows] of [...groups.entries()].sort((a, b) => a[0].localeCompare(b[0]))){
    html += `<p style="margin:14px 0 6px;font-family:Aptos,Calibri,Arial,sans-serif"><b>${esc(loc)}</b> (${rows.length})</p><table style="border-collapse:collapse"><tr>${cols.map(c => `<th ${th}>${esc(c[0])}</th>`).join('')}</tr>${rows.map(r => `<tr>${cols.map(c => `<td ${td}>${esc(c[1](r))}</td>`).join('')}</tr>`).join('')}</table>`;
    text += `${loc} (${rows.length})\n${cols.map(c => c[0]).join('\t')}\n${rows.map(r => cols.map(c => c[1](r)).join('\t')).join('\n')}\n\n`;
  }
  const done = () => toast('ok', `Copied ${list.length} patients in ${groups.size} clinic${groups.size === 1 ? '' : 's'}.`);
  try { if (navigator.clipboard && window.ClipboardItem){ await navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob([text], { type: 'text/plain' }) })]); done(); return; } } catch {}
  // the clipboard API is often blocked inside Office: select a hidden copy of the table and use the copy command
  const box = document.createElement('div'); box.contentEditable = 'true'; box.style.cssText = 'position:fixed;left:-9999px;top:0'; box.innerHTML = html; document.body.appendChild(box);
  const rg = document.createRange(); rg.selectNodeContents(box); const sel = window.getSelection(); sel.removeAllRanges(); sel.addRange(rg);
  let ok = false; try { ok = document.execCommand('copy'); } catch {}
  sel.removeAllRanges(); box.remove();
  if (ok) done(); else toast('bad', 'Couldn’t copy here. Use Write patient tabs and copy from PT Recall instead.', 9000);
}
async function importEskStatus(file){
  const wb = await readFileAoa(file);
  const aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: '' });
  const r = TC.readEskStatus(aoa); if (r.error) throw new Error(r.error);
  busy(true, 'Saving ESK Tracker status…');
  await S.store.writeSheet(SHEETS.eskst, [['LASFIR', 'Clinic', 'Status', 'Last Dose Date', 'Pause Reason', 'Expected Return Date']].concat(r.rows.map(x => [x.code, x.clinic, x.status, x.lastDose ?? '', x.reason, x.ret ?? ''])), { numFmt: { 3: 'm/d/yyyy', 5: 'm/d/yyyy' } });
  await S.store.setDoc('ctEskAt', TE.todaySerial());
  busy(false); toast('ok', `Loaded ESK Tracker status for ${r.rows.length} patients${r.skipped ? ` (${r.skipped} rows without a LASFIR code skipped)` : ''}.`); await reload();
}
async function importPayerRules(file){
  const wb = await readFileAoa(file);
  const aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: false, defval: '' });
  const r = PayerRules.read(aoa); if (r.error) throw new Error(r.error);
  if (S.data.payerRules && !S.data.payerRules.error && !(await ask(`Replace the <b>${esc(SHEETS.pcr)}</b> tab (${S.data.payerRules.rules.length} rows) with this file (${r.rules.length} rows)? Edits made on the tab will be lost.`, 'Replace'))) return;
  busy(true, 'Saving payer rules…');
  await S.store.writeSheet(SHEETS.pcr, PayerRules.toRows(r.rules));
  busy(false); toast('ok', `Loaded ${r.rules.length} payer rules${r.skipped ? ` (${r.skipped} rows without MD or NP skipped)` : ''}.`); await reload();
}
async function saveSnapshot(){
  const R = S.R; if (!R) return;
  const keep = (S.data.hist || []).filter(h => h.date !== R.asOf);
  const rows = keep.map(h => [h.date, h.prov, h.type, h.next ?? '', h.third ?? '', h.open]).concat(R.threeNa.map(x => [R.asOf, x.prov, x.type, x.next ?? '', x.third ?? '', x.open]));
  rows.sort((a, b) => a[0] - b[0] || String(a[1]).localeCompare(String(b[1])) || String(a[2]).localeCompare(String(b[2])));
  busy(true, 'Saving the 3NA snapshot…');
  await S.store.writeSheet(SHEETS.hist, [['Snapshot date', 'Provider', 'Slot type', 'Next available (days)', '3NA (days)', 'Open slots ahead']].concat(rows), { numFmt: { 0: 'm/d/yyyy' } });
  busy(false); toast('ok', `Saved 3NA as of ${TE.mdy(R.asOf)}${S.f.prov || S.f.loc ? ' (with the current filters)' : ''}.`); await reload();
}

// ---------- install page outside Excel ----------
function notInExcelHTML(){
  return `<main style="max-width:640px"><div class="card"><h2><span class="brand"><span class="dot">CT</span></span> Clinic Template Tool</h2>
    <p>This page is an Excel add-in. It measures provider templates against the NextGen appointment list inside a template workbook.</p>
    <ol><li>Click <b>Download manifest</b>.</li><li>Open the workbook in Excel on the web → <b>Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in</b>, and choose the file.</li><li>A <b>Template Tool</b> button appears on the Home tab.</li></ol>
    <button class="btn primary" data-act="dlManifest">Download manifest</button>
    <div class="small muted" style="margin-top:10px">Data stays in the workbook. This site only serves the app’s code.</div></div></main>`;
}
async function downloadManifest(){
  const base = location.href.replace(/[?#].*$/, '').replace(/[^/]*$/, '').replace(/\/$/, ''); const host = new URL(base).origin;
  const x = (await (await fetch('manifest.xml', { cache: 'no-store' })).text()).replaceAll('__BASE__', base).replaceAll('__HOST__', host);
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([x], { type: 'application/xml' })); a.download = 'clinic-template-tool-manifest.xml'; a.click();
}

(function boot(){
  S.mode = /[?&]mode=dialog\b/.test(location.search) ? 'dialog' : 'pane';
  applyTheme(startTheme(), false); S.themeSwap = false;
  // Dev Update bell: the pane passes seen ids to full screen (openFull sets its send); full screen sends them back up
  const bell = send => { if (window.DevUpdates) DevUpdates.init({ app: 'ctt', send }); };
  if (window.__TEST_STORE__){ S.store = window.__TEST_STORE__; S.canFull = true; S.askWho = true; bell(null); reload(); return; }   // headless tests
  if (typeof Office === 'undefined'){ $('#app').innerHTML = notInExcelHTML(); return; }
  let settled = false;
  Office.onReady(info => {
    settled = true;
    if (S.mode === 'dialog'){ S.store = RemoteStore(); S.askWho = true; bell(m => S.store.send(m)); reload(); return; }   // the dialog has no Excel host of its own
    if (info.host !== Office.HostType.Excel){ $('#app').innerHTML = notInExcelHTML(); return; }
    try { S.canFull = Office.context.requirements.isSetSupported('DialogApi', '1.2'); } catch { S.canFull = false; }
    S.store = OfficeStore(); S.askWho = true; bell(null); reload();
  });
  setTimeout(() => { if (!settled) $('#app').innerHTML = notInExcelHTML(); }, 4000);
})();
