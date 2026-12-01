// TMS pivot: a configurable pivot of TMS treatments (one record per patient per day, from TA.tmsAccess). Rows nest by any fields
// (default Region › Clinic › Type), every field can be filtered, a chart shows the level below whatever is open, a detail panel shows
// the selected row with its payer mix, and every patient count opens the patients behind it (LASFIR + MRN).
// Built the way pivot tables are best read: expanding a row keeps its parent's totals in view (like an Excel pivot), the hierarchy
// stays shallow by default, and drill-to-detail goes from a count to the records behind it.
// The whole module is one self-contained factory (no TE, no outer variables): the exported HTML report embeds factory.toString(),
// so the pane and the export run the same code. Patients are LASFIR and MRN only.
(function (root, wrap) {
  if (typeof module === 'object' && module.exports) module.exports = wrap();
  else root.TV = wrap();
})(typeof self !== 'undefined' ? self : this, function () {
  function factory(){
    'use strict';
    const DIMS = [['region', 'Region'], ['loc', 'Clinic'], ['device', 'Type'], ['payer', 'Payer'], ['ptype', 'Patient type'], ['month', 'Month'], ['week', 'Week']];
    const dimName = k => (DIMS.find(d => d[0] === k) || [k, k])[1];
    const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
    const num = x => x == null ? '—' : Number(x).toLocaleString('en-US');
    const pct = x => x == null || isNaN(x) ? '—' : Math.round(x * 100) + '%';
    const label = (dim, key) => {
      if (dim === 'month' && /^\d{4}-\d{2}$/.test(key)) return new Date(+key.slice(0, 4), +key.slice(5) - 1, 1).toLocaleString('en-US', { month: 'short', year: 'numeric' });
      if (dim === 'week' && /^\d{4}-\d{2}-\d{2}$/.test(key)) return 'Week of ' + (+key.slice(5, 7)) + '/' + (+key.slice(8)) + '/' + key.slice(0, 4);
      return key;
    };
    const valOf = (r, dim) => { const v = r[dim]; return v == null || v === '' ? '(blank)' : String(v); };

    // Filter, mark each patient's type, then nest by levels. filters: { field: [values] } (any field, Patient type included).
    // A patient is Accelerated when they have a day with 2+ treatments anywhere in the filtered data (Patient type filter);
    // inside each row, accelerated patients and treatments are counted from that row's own days.
    function prepare(recs, filters){
      const f = filters || {}, keys = Object.keys(f).filter(k => k !== 'ptype' && f[k] && f[k].length);
      const base = recs.filter(r => keys.every(k => f[k].includes(valOf(r, k))));
      const acc = new Set(base.filter(r => r.accel).map(r => r.k));
      const typed = base.map(r => Object.assign({}, r, { ptype: acc.has(r.k) ? 'Accelerated' : 'Standard' }));
      return f.ptype && f.ptype.length ? typed.filter(r => f.ptype.includes(r.ptype)) : typed;
    }
    function metrics(list){
      const pts = new Set(), acc = new Set(); let tx = 0, atx = 0, days = 0;
      for (const r of list){ pts.add(r.k); tx += r.n; days++; if (r.accel){ acc.add(r.k); atx += r.n; } }
      let volAcc = 0; for (const r of list) if (acc.has(r.k)) volAcc += r.n;
      return { patients: pts.size, accelPatients: acc.size, accelPtPct: pts.size ? acc.size / pts.size : null, tx, accelTx: atx, accelTxPct: tx ? atx / tx : null,
        volAcc, volStd: tx - volAcc, volAccPct: tx ? volAcc / tx : null, volStdPct: tx ? (tx - volAcc) / tx : null, days, accSet: acc };
    }
    function group(list, dim){
      const m = new Map(); for (const r of list){ const k = valOf(r, dim); if (!m.has(k)) m.set(k, []); m.get(k).push(r); }
      const keys = [...m.keys()];
      if (dim === 'month' || dim === 'week') keys.sort(); else keys.sort((a, b) => m.get(b).reduce((n, r) => n + r.n, 0) - m.get(a).reduce((n, r) => n + r.n, 0) || (a < b ? -1 : 1));
      return keys.map(k => [k, m.get(k)]);
    }
    // the tree: each node has its metrics, its share of its parent's treatments, and its children (one level per field in levels)
    function tree(recs, levels, filters){
      const list = prepare(recs, filters);
      const build = (rows, depth, path, parentTx) => {
        const m = metrics(rows);
        const node = Object.assign({ path, id: path.map(p => p.dim + '=' + p.key).join('|') || 'all', dim: path.length ? path[path.length - 1].dim : '', key: path.length ? path[path.length - 1].key : 'All TMS',
          share: parentTx ? m.tx / parentTx : null, recs: rows, depth }, m);
        node.children = depth < levels.length ? group(rows, levels[depth]).map(([k, rs]) => build(rs, depth + 1, path.concat([{ dim: levels[depth], key: k }]), m.tx)) : [];
        return node;
      };
      return build(list, 0, [], null);
    }
    const find = (node, id) => { if (node.id === id) return node; for (const c of node.children){ const x = find(c, id); if (x) return x; } return null; };
    // the patients in a set of records (optionally only some), one row each
    function patients(list, only){
      const m = new Map();
      for (const r of list){ if (only && !only.has(r.k)) continue;
        let p = m.get(r.k); if (!p){ p = { k: r.k, code: r.code, mrn: r.mrn, payers: new Set(), locs: new Set(), devices: new Set(), tx: 0, days: 0, accelDays: 0, first: r.date, last: r.date }; m.set(r.k, p); }
        p.payers.add(r.payer); p.locs.add(r.loc); p.devices.add(r.device); p.tx += r.n; p.days++; p.accelDays += r.accel ? 1 : 0; if (r.date < p.first) p.first = r.date; if (r.date > p.last) p.last = r.date; }
      return [...m.values()].sort((a, b) => b.accelDays - a.accelDays || b.tx - a.tx || (a.code < b.code ? -1 : 1));
    }

    // ---------- the widget ----------
    // st (kept by the caller between draws): { levels, filters, open: { id: true }, focus: id, chart: 'tx' | 'pts', pick: { title, ids } | null }
    function mount(root, recs, st, opts){
      opts = opts || {};
      st.levels = st.levels && st.levels.length ? st.levels : ['region', 'loc', 'device'];
      st.filters = st.filters || {}; st.open = st.open || {}; st.focus = st.focus || 'all'; st.chart = st.chart || 'tx';
      const picks = new Map(); let pickN = 0;
      const pickId = (title, list, only) => { const id = 'p' + (pickN++); picks.set(id, { title, list, only }); return id; };
      const countBtn = (n, title, list, only) => n ? `<button class="tpv-n" data-pick="${pickId(title, list, only)}" title="Show the patients">${num(n)}</button>` : '0';
      function draw(){
        picks.clear(); pickN = 0;
        const T = tree(recs, st.levels, st.filters);
        let F = find(T, st.focus); if (!F){ st.focus = 'all'; F = T; }
        const crumbs = [{ id: 'all', name: 'All TMS' }].concat(F.path.map((p, i) => ({ id: F.path.slice(0, i + 1).map(q => q.dim + '=' + q.key).join('|'), name: `${dimName(p.dim)}: ${label(p.dim, p.key)}` })));
        root.innerHTML = config() + `<div class="tpv-crumbs">${crumbs.map((c, i) => `<button class="tpv-chip${i === crumbs.length - 1 ? ' on' : ''}" data-focus="${esc(c.id)}">${esc(c.name)}</button>`).join('<span class="tpv-sep">›</span>')}</div>`
          + kpis(F) + `<div class="tpv-cols">${chart(F)}${detail(F)}</div>` + table(T) + pickList();
        if (opts.onChange) opts.onChange(st);
      }
      // rows and filters
      function config(){
        const base = prepare(recs, {});
        const lv = st.levels.map((d, i) => `<span class="tpv-level"><b>${esc(dimName(d))}</b>${i ? `<button data-lv-up="${i}" title="Move up" aria-label="Move ${esc(dimName(d))} up">▲</button>` : ''}${i < st.levels.length - 1 ? `<button data-lv-down="${i}" title="Move down" aria-label="Move ${esc(dimName(d))} down">▼</button>` : ''}${st.levels.length > 1 ? `<button data-lv-del="${i}" title="Remove" aria-label="Remove ${esc(dimName(d))}">✕</button>` : ''}</span>`).join('<span class="tpv-sep">›</span>');
        const free = DIMS.filter(d => !st.levels.includes(d[0]));
        const filt = DIMS.map(([d, name]) => {
          const vals = group(base, d).map(([k, rs]) => [k, rs.reduce((n, r) => n + r.n, 0)]);
          const on = st.filters[d] || [];
          return `<details class="tpv-filter${on.length ? ' on' : ''}"><summary>${esc(name)}${on.length ? ` (${on.length})` : ''}</summary><div class="tpv-menu">
            ${vals.map(([k, n]) => `<label><input type="checkbox" data-filt="${d}" value="${esc(k)}"${on.includes(k) ? ' checked' : ''}> ${esc(label(d, k))} <span class="tpv-mu">${num(n)}</span></label>`).join('')}
            ${on.length ? `<button class="tpv-link" data-filt-clear="${d}">Clear ${esc(name.toLowerCase())}</button>` : ''}</div></details>`;
        }).join('');
        const chips = Object.entries(st.filters).filter(([, v]) => v && v.length).map(([d, v]) => `<button class="tpv-chip on" data-filt-clear="${d}" title="Clear">${esc(dimName(d))}: ${esc(v.map(x => label(d, x)).join(', '))} ✕</button>`).join(' ');
        return `<div class="tpv-card tpv-config"><div class="tpv-row"><span class="tpv-mu">Rows</span>${lv}${free.length && st.levels.length < 4 ? `<select data-lv-add><option value="">+ add a level</option>${free.map(d => `<option value="${d[0]}">${esc(d[1])}</option>`).join('')}</select>` : ''}
          <span style="flex:1"></span><button class="tpv-link" data-expand="all">Expand all</button><button class="tpv-link" data-expand="none">Collapse</button></div>
          <div class="tpv-row"><span class="tpv-mu">Filter</span>${filt}${chips ? `<span class="tpv-chips">${chips}</span><button class="tpv-link" data-filt-clear="*">Clear all</button>` : ''}</div></div>`;
      }
      function kpis(F){
        const k = (l, v, s) => `<div class="tpv-kpi"><div class="l">${l}</div><div class="v">${v}</div><div class="s">${s}</div></div>`;
        return `<div class="tpv-kpis">${k('Unique patients', countBtn(F.patients, `${F.key}: all patients`, F.recs), `${num(F.days)} patient-days`)}
          ${k('Booked treatments', num(F.tx), F.share != null ? `${pct(F.share)} of ${esc(F.path.length > 1 ? label(F.path[F.path.length - 2].dim, F.path[F.path.length - 2].key) : 'all TMS')}` : `${(F.patients ? F.tx / F.patients : 0).toFixed(1)} a patient`)}
          ${k('Accelerated treatments', num(F.accelTx), `${pct(F.accelTxPct)} of treatments, on 2+ a day`)}
          ${k('Accelerated patients', countBtn(F.accelPatients, `${F.key}: accelerated patients`, F.recs, F.accSet), `${pct(F.accelPtPct)} of unique patients`)}
          ${k('Volume by patient type', pct(F.volAccPct), `of treatments are accelerated patients’ · ${pct(F.volStdPct)} standard`)}</div>`;
      }
      // the level below the selected row, as stacked bars: accelerated patients' share against standard
      function chart(F){
        const kids = F.children.length ? F.children : [F]; const isTx = st.chart === 'tx';
        const v = n => isTx ? n.tx : n.patients, a = n => isTx ? n.volAcc : n.accelPatients; const max = Math.max(1, ...kids.map(v));
        const below = F.children.length ? dimName(F.children[0].dim) : 'this row';
        return `<div class="tpv-card"><div class="tpv-row"><h3>${esc(isTx ? 'Treatments' : 'Patients')} by ${esc(below.toLowerCase())}</h3><span style="flex:1"></span>
          <span class="tpv-seg"><button data-chart="tx" class="${isTx ? 'on' : ''}">Treatments</button><button data-chart="pts" class="${isTx ? '' : 'on'}">Patients</button></span></div>
          <div class="tpv-bars">${kids.map(n => `<button class="tpv-bar" data-focus="${esc(n.id)}" title="Open ${esc(label(n.dim, n.key))}"><span class="tpv-bl">${esc(label(n.dim, n.key))}</span>
            <span class="tpv-track"><span class="tpv-fill" style="width:${(v(n) / max * 100).toFixed(1)}%"><span class="tpv-acc" style="width:${v(n) ? (a(n) / v(n) * 100).toFixed(1) : 0}%"></span></span></span>
            <span class="tpv-bv">${num(v(n))} <span class="tpv-mu">· ${pct(v(n) ? a(n) / v(n) : null)} acc.${n.share != null && F.children.length ? ` · ${pct(n.share)} of ${esc(F.key === 'All TMS' ? 'all' : label(F.dim, F.key))}` : ''}</span></span></button>`).join('')}</div>
          <div class="tpv-legend"><span><i class="tpv-acc"></i> Accelerated patients</span><span><i class="tpv-std"></i> Standard</span><span class="tpv-mu">Click a bar to open it.</span></div></div>`;
      }
      // the selected row: its payer mix, and which payers the accelerated patients carry (each count opens the MRNs)
      function detail(F){
        const P = group(F.recs, 'payer').map(([k, rs]) => Object.assign({ key: k, recs: rs }, metrics(rs)));
        const accP = new Map(); for (const r of F.recs) if (F.accSet.has(r.k)){ const s = accP.get(r.payer) || new Set(); s.add(r.k); accP.set(r.payer, s); }
        return `<div class="tpv-card"><h3>Payer mix · ${esc(label(F.dim, F.key))}</h3><div class="tpv-tw"><table><thead><tr><th>Payer</th><th class="n">Patients</th><th class="n">Accelerated</th><th class="n">% acc. patients</th><th class="n">Treatments</th><th class="n">Share</th><th class="n">Acc. treatments</th></tr></thead><tbody>
          ${P.map(p => `<tr><td>${esc(p.key)}</td><td class="n">${countBtn(p.patients, `${F.key} · ${p.key}: patients`, p.recs)}</td><td class="n">${countBtn(p.accelPatients, `${F.key} · ${p.key}: accelerated patients`, p.recs, p.accSet)}</td><td class="n">${pct(p.accelPtPct)}</td><td class="n">${num(p.tx)}</td><td class="n">${pct(F.tx ? p.tx / F.tx : null)}</td><td class="n">${num(p.accelTx)}</td></tr>`).join('') || '<tr><td colspan="7" class="tpv-mu">No treatments.</td></tr>'}
          </tbody></table></div>
          <h4>Accelerated patients by payer</h4><div class="tpv-chips">${[...accP.entries()].sort((a, b) => b[1].size - a[1].size).map(([pay, set]) => `<button class="tpv-chip" data-pick="${pickId(`${F.key} · ${pay}: accelerated patients`, F.recs, set)}">${esc(pay)} <b>${set.size}</b></button>`).join('') || '<span class="tpv-mu">None accelerated here.</span>'}</div></div>`;
      }
      // every row, nested; the caret opens a row in place (its totals stay), the name selects it for the chart and payer mix
      function table(T){
        const rows = [];
        const walk = n => { for (const c of n.children){ rows.push(c); if (st.open[c.id] && c.children.length) walk(c); } };
        walk(T);
        const tr = n => `<tr class="${n.id === st.focus ? 'sel' : ''}"><td style="padding-left:${8 + (n.depth - 1) * 20}px">${n.children.length ? `<button class="tpv-caret" data-toggle="${esc(n.id)}" aria-expanded="${!!st.open[n.id]}" aria-label="${st.open[n.id] ? 'Collapse' : 'Expand'} ${esc(label(n.dim, n.key))}">${st.open[n.id] ? '▾' : '▸'}</button>` : '<span class="tpv-caret"></span>'}<button class="tpv-name" data-focus="${esc(n.id)}">${esc(label(n.dim, n.key))}</button> <span class="tpv-mu">${esc(dimName(n.dim))}</span></td>
          <td class="n">${countBtn(n.patients, `${n.key}: patients`, n.recs)}</td><td class="n">${countBtn(n.accelPatients, `${n.key}: accelerated patients`, n.recs, n.accSet)}</td><td class="n">${pct(n.accelPtPct)}</td>
          <td class="n tpv-barc"><i style="width:${n.share != null ? (n.share * 100).toFixed(1) : 0}%"></i><span>${num(n.tx)}</span></td><td class="n">${pct(n.share)}</td><td class="n">${num(n.accelTx)}</td><td class="n">${pct(n.accelTxPct)}</td><td class="n">${pct(n.volAccPct)}</td><td class="n">${pct(n.volStdPct)}</td></tr>`;
        return `<div class="tpv-card"><h3>Pivot · ${esc(st.levels.map(dimName).join(' › '))}</h3><div class="tpv-tw"><table class="tpv-tree"><thead><tr><th>Row</th><th class="n">Unique patients</th><th class="n">Accelerated patients</th><th class="n">% accelerated</th><th class="n">Booked treatments</th><th class="n">% of parent</th><th class="n">Accelerated treatments</th><th class="n">% of treatments</th><th class="n">Vol. accelerated pts</th><th class="n">Vol. standard pts</th></tr></thead><tbody>
          ${rows.map(tr).join('') || '<tr><td colspan="10" class="tpv-mu">No TMS treatments match.</td></tr>'}
          <tr class="tot"><td><b>Total</b></td><td class="n">${countBtn(T.patients, 'All TMS: patients', T.recs)}</td><td class="n">${countBtn(T.accelPatients, 'All TMS: accelerated patients', T.recs, T.accSet)}</td><td class="n">${pct(T.accelPtPct)}</td><td class="n"><b>${num(T.tx)}</b></td><td></td><td class="n">${num(T.accelTx)}</td><td class="n">${pct(T.accelTxPct)}</td><td class="n">${pct(T.volAccPct)}</td><td class="n">${pct(T.volStdPct)}</td></tr></tbody></table></div>
          <p class="tpv-mu">“% of parent” is the row’s share of the booked treatments in the row above it (a clinic’s share of its region, a type’s share of its clinic). Accelerated: 2 or more treatments for one patient on one day; accelerated treatments are the ones on those days. Volume by patient type splits treatments between patients who were accelerated in that row and those who weren’t. Click any count to see the patients.</p></div>`;
      }
      function pickList(){
        if (!st.pick) return '';
        const ps = patients(st.pick.list, st.pick.only);
        return `<div class="tpv-card" id="tpv-pick"><div class="tpv-row"><h3>${esc(st.pick.title)} <span class="tpv-mu">(${ps.length})</span></h3><span style="flex:1"></span><input class="tpv-q" placeholder="Filter" data-q value="${esc(st.q || '')}"><button class="tpv-link" data-pick-close>Close</button></div>
          <div class="tpv-tw" style="max-height:420px"><table><thead><tr><th>Patient</th><th>MRN</th><th>Payer</th><th>Clinic</th><th>Type</th><th class="n">Treatments</th><th class="n">Days</th><th class="n">Accelerated days</th><th>First</th><th>Last</th></tr></thead><tbody>
          ${ps.filter(p => !st.q || [p.code, p.mrn, ...p.payers, ...p.locs, ...p.devices].join(' ').toLowerCase().includes(String(st.q).toLowerCase())).map(p => `<tr><td>${esc(p.code)}${p.accelDays ? ' <span class="tpv-pill">Accelerated</span>' : ''}</td><td>${esc(p.mrn)}</td><td>${esc([...p.payers].join(', '))}</td><td>${esc([...p.locs].join(', '))}</td><td>${esc([...p.devices].join(', '))}</td><td class="n">${p.tx}</td><td class="n">${p.days}</td><td class="n">${p.accelDays || ''}</td><td>${esc(p.first)}</td><td>${esc(p.last)}</td></tr>`).join('')}
          </tbody></table></div></div>`;
      }
      // one listener per root, replaced on every mount
      if (root._tpv){ root.removeEventListener('click', root._tpv.click); root.removeEventListener('change', root._tpv.change); root.removeEventListener('input', root._tpv.input); }
      const click = e => {
        const t = e.target.closest('button'); if (!t || !root.contains(t)) return;
        const d = t.dataset;
        if (d.toggle){ st.open[d.toggle] = !st.open[d.toggle]; }
        else if (d.focus){ st.focus = d.focus; const parts = d.focus.split('|'); for (let i = 1; i < parts.length; i++) st.open[parts.slice(0, i).join('|')] = true; }
        else if (d.pick){ const p = picks.get(d.pick); if (!p) return; st.pick = p; st.q = ''; draw(); const el = root.querySelector('#tpv-pick'); if (el && el.scrollIntoView) el.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); return; }
        else if ('pickClose' in d){ st.pick = null; }
        else if (d.chart){ st.chart = d.chart; }
        else if (d.lvUp){ const i = +d.lvUp; [st.levels[i - 1], st.levels[i]] = [st.levels[i], st.levels[i - 1]]; st.open = {}; st.focus = 'all'; }
        else if (d.lvDown){ const i = +d.lvDown; [st.levels[i + 1], st.levels[i]] = [st.levels[i], st.levels[i + 1]]; st.open = {}; st.focus = 'all'; }
        else if (d.lvDel){ st.levels.splice(+d.lvDel, 1); st.open = {}; st.focus = 'all'; }
        else if (d.filtClear){ if (d.filtClear === '*') st.filters = {}; else delete st.filters[d.filtClear]; st.pick = null; }
        else if (d.expand){ st.open = {}; if (d.expand === 'all'){ const T = tree(recs, st.levels, st.filters); const w = n => { for (const c of n.children){ if (c.children.length){ st.open[c.id] = true; w(c); } } }; w(T); } }
        else return;
        draw();
      };
      const change = e => {
        const t = e.target;
        if (t.dataset.filt){ const d = t.dataset.filt; const cur = new Set(st.filters[d] || []); if (t.checked) cur.add(t.value); else cur.delete(t.value); if (cur.size) st.filters[d] = [...cur]; else delete st.filters[d]; st.pick = null; st.focus = 'all'; draw(); const det = root.querySelector(`details.tpv-filter [data-filt="${d}"]`); if (det) det.closest('details').open = true; }
        else if ('lvAdd' in t.dataset && t.value){ st.levels.push(t.value); draw(); }
      };
      const input = e => { if ('q' in e.target.dataset){ st.q = e.target.value; const pos = e.target.selectionStart; draw(); const q = root.querySelector('[data-q]'); if (q){ q.focus(); try { q.setSelectionRange(pos, pos); } catch {} } } };
      root.addEventListener('click', click); root.addEventListener('change', change); root.addEventListener('input', input);
      root._tpv = { click, change, input };
      draw();
      return { draw };
    }
    const CSS = `.tpv-card{background:var(--surface,#fff);border-radius:16px;box-shadow:var(--shadow,0 1px 2px rgba(16,24,20,.05),0 12px 32px -14px rgba(16,24,20,.14));padding:14px 16px;margin:0 0 14px}
.tpv-card h3{font-size:15px;font-weight:600;margin:0 0 10px}.tpv-card h4{font-size:13px;font-weight:600;margin:12px 0 6px;color:var(--muted,#66706B)}
.tpv-row{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:0 0 6px}.tpv-mu{color:var(--muted,#66706B);font-size:12.5px;font-weight:400}
.tpv-level{display:inline-flex;align-items:center;gap:2px;background:var(--accent-soft,#DDEDE6);color:var(--accent,#1E6B59);border-radius:12px;padding:2px 4px 2px 10px;font-size:13px}
.tpv-level button{border:0;background:none;color:inherit;cursor:pointer;font-size:11px;padding:2px 4px;border-radius:6px}.tpv-level button:hover{background:rgba(0,0,0,.06)}
.tpv-sep{color:var(--faint,#A3ABA6);padding:0 2px}.tpv-config select{border:1.5px solid var(--surface-2,#E9EBE6);border-radius:10px;padding:3px 8px;background:var(--surface,#fff);font:inherit;font-size:13px}
.tpv-filter{position:relative}.tpv-filter summary{list-style:none;cursor:pointer;border-radius:12px;padding:3px 10px;background:var(--surface-3,#F7F8F5);box-shadow:inset 0 0 0 1.5px var(--surface-2,#E9EBE6);font-size:13px;font-weight:500}
.tpv-filter summary::-webkit-details-marker{display:none}.tpv-filter.on summary{background:var(--accent-soft,#DDEDE6);color:var(--accent,#1E6B59);box-shadow:none}
.tpv-menu{position:absolute;z-index:20;top:calc(100% + 4px);left:0;min-width:200px;max-height:300px;overflow:auto;background:var(--surface,#fff);border-radius:12px;box-shadow:0 12px 32px -8px rgba(16,24,20,.3);padding:8px}
.tpv-menu label{display:flex;gap:6px;align-items:center;padding:3px 4px;font-size:13px;white-space:nowrap;cursor:pointer}.tpv-menu label:hover{background:var(--surface-3,#F7F8F5);border-radius:6px}
.tpv-link{border:0;background:none;color:var(--accent,#1E6B59);font:inherit;font-size:13px;font-weight:600;cursor:pointer;padding:2px 4px}
.tpv-chips{display:inline-flex;flex-wrap:wrap;gap:6px}.tpv-chip{border:0;border-radius:12px;padding:3px 10px;font:inherit;font-size:13px;font-weight:600;background:var(--surface-2,#E9EBE6);color:var(--ink,#1B211F);cursor:pointer}
.tpv-chip.on{background:var(--accent-soft,#DDEDE6);color:var(--accent,#1E6B59)}.tpv-crumbs{display:flex;flex-wrap:wrap;gap:4px;align-items:center;margin:0 0 12px}
.tpv-kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,150px),1fr));gap:10px;margin:0 0 14px}.tpv-kpi{background:var(--surface,#fff);border-radius:14px;box-shadow:var(--shadow,0 1px 2px rgba(16,24,20,.05),0 12px 32px -14px rgba(16,24,20,.14));padding:12px 14px}
.tpv-kpi .l{color:var(--muted,#66706B);font-size:13px}.tpv-kpi .v{font-size:24px;font-weight:600;line-height:1.25}.tpv-kpi .v .tpv-n{font-size:24px}.tpv-kpi .s{color:var(--muted,#66706B);font-size:12.5px}
.tpv-cols{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,340px),1fr));gap:0 14px}
.tpv-tw{overflow:auto}.tpv-card table{border-collapse:collapse;width:100%;font-size:13px}.tpv-card th,.tpv-card td{padding:6px 8px;border-bottom:1px solid var(--surface-2,#E9EBE6);text-align:left;white-space:nowrap}
.tpv-card th{color:var(--muted,#66706B);font-weight:600;font-size:12.5px}.tpv-card td.n,.tpv-card th.n{text-align:right}.tpv-card tr.tot td{border-top:2px solid var(--surface-2,#E9EBE6);font-weight:600}
.tpv-tree tr.sel td{background:var(--accent-soft,#DDEDE6)}.tpv-caret{display:inline-block;width:20px;border:0;background:none;cursor:pointer;color:var(--muted,#66706B);font-size:12px;padding:0}
.tpv-name{border:0;background:none;font:inherit;font-weight:600;color:var(--ink,#1B211F);cursor:pointer;padding:0}.tpv-name:hover{color:var(--accent,#1E6B59);text-decoration:underline}
.tpv-n{border:0;background:none;font:inherit;color:var(--accent,#1E6B59);font-weight:600;cursor:pointer;padding:0;text-decoration:underline dotted;text-underline-offset:3px}
.tpv-barc{position:relative}.tpv-barc i{position:absolute;left:0;top:5px;bottom:5px;background:var(--accent-soft,#DDEDE6);border-radius:4px}.tpv-barc span{position:relative}
.tpv-bars{display:flex;flex-direction:column;gap:6px}.tpv-bar{display:grid;grid-template-columns:minmax(80px,30%) 1fr auto;gap:8px;align-items:center;border:0;background:none;font:inherit;text-align:left;cursor:pointer;padding:2px 4px;border-radius:8px}
.tpv-bar:hover{background:var(--surface-3,#F7F8F5)}.tpv-bl{font-size:13px;font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.tpv-bv{font-size:13px;white-space:nowrap}
.tpv-track{height:16px;background:var(--surface-3,#F7F8F5);border-radius:5px;overflow:hidden}.tpv-fill{display:block;height:100%;background:color-mix(in srgb,var(--accent,#1E6B59) 28%,transparent);border-radius:5px;position:relative}
.tpv-fill .tpv-acc{display:block;height:100%;background:var(--accent,#1E6B59);border-radius:5px 0 0 5px}
.tpv-legend{display:flex;gap:14px;flex-wrap:wrap;margin-top:10px;font-size:12.5px}.tpv-legend i{display:inline-block;width:10px;height:10px;border-radius:3px;vertical-align:-1px;margin-right:4px}
.tpv-legend i.tpv-acc{background:var(--accent,#1E6B59)}.tpv-legend i.tpv-std{background:color-mix(in srgb,var(--accent,#1E6B59) 28%,transparent)}
.tpv-seg{display:inline-flex;background:var(--surface-3,#F7F8F5);border-radius:10px;padding:2px}.tpv-seg button{border:0;background:none;font:inherit;font-size:12.5px;font-weight:600;padding:3px 10px;border-radius:8px;cursor:pointer;color:var(--muted,#66706B)}
.tpv-seg button.on{background:var(--surface,#fff);color:var(--ink,#1B211F);box-shadow:0 1px 2px rgba(0,0,0,.08)}
.tpv-q{border:1.5px solid var(--surface-2,#E9EBE6);border-radius:10px;padding:4px 10px;font:inherit;font-size:13px;background:var(--surface,#fff);color:inherit}
.tpv-pill{display:inline-block;background:var(--warn-soft,#FAE9CF);color:var(--warn,#8F5400);border-radius:10px;padding:0 7px;font-size:11.5px;font-weight:600}`;
    return { DIMS, prepare, metrics, tree, find, patients, mount, CSS, label };
  }
  const api = factory(); api.factory = factory; return api;
});
