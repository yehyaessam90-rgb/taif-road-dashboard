/* Ch 0.00 – 3.50 — daily progress of the main carriage (first 3.5 km), from the daily
   "Production Tracking Progress Report" workbooks. One entry per report day; the cumulative
   progress is the weighted actual % of each day's report, and the work / equipment log is the
   "Production Tracking Log" sheet. Published copy: data/ch035.json. New days are imported from
   the Import tab (kept in this browser until published with the publish bar). */
(function () {
  'use strict';

  // ---------------- workbook → day (shared with the build script, runs in Node too) ----------------
  const DAY = 864e5, X0 = Date.UTC(1899, 11, 30);
  const isNum = v => typeof v === 'number' && isFinite(v);
  const dstr = v => isNum(v) && v > 20000 ? new Date(X0 + Math.round(v) * DAY).toISOString().slice(0, 10) : (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v) ? v.slice(0, 10) : null);
  const tstr = v => { if (!isNum(v)) return typeof v === 'string' ? v.trim() : null; const m = Math.round((v % 1) * 1440); return String(Math.floor(m / 60) % 24).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0'); };
  const num = (v, d = 5) => isNum(v) ? +v.toFixed(d) : null;
  const txt = v => v === null || v === undefined ? null : String(v).replace(/\s+/g, ' ').trim() || null;
  // always from A1, so the column numbers below are the sheet's own columns
  const sheet = (XL, wb, re) => { const n = wb.SheetNames.find(s => re.test(s.trim())); if (!n || !wb.Sheets[n]['!ref']) return null; const rg = XL.utils.decode_range(wb.Sheets[n]['!ref']); rg.s.r = 0; rg.s.c = 0; return XL.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null, blankrows: true, range: rg }); };
  const cell = (R, r, c) => (R[r] || [])[c] ?? null;

  function parseWorkbook(XL, wb, fileName) {
    const R = sheet(XL, wb, /^report$/i);
    if (!R) throw new Error('No "Report" sheet — is this a Production Tracking Progress Report?');
    // header block
    let date = null, no = null, rem = null;
    for (let r = 0; r < 14; r++) for (let c = 0; c < 20; c++) {
      const v = txt(cell(R, r, c)); if (!v) continue;
      if (/^report date/i.test(v)) for (let k = c + 1; k < c + 4 && !date; k++) date = dstr(cell(R, r, k));
      if (/^report no/i.test(v)) for (let k = c + 1; k < c + 4 && !no; k++) no = txt(cell(R, r, k));
      if (/^remaining day/i.test(v)) for (let k = c + 1; k < c + 4 && rem === null; k++) if (isNum(cell(R, r, k))) rem = cell(R, r, k);
    }
    if (!date) { const m = /(\d{2})[.\-](\d{2})[.\-](\d{4})|(\d{2})(\d{2})(\d{2})/.exec(fileName || ''); if (m) date = m[3] ? `${m[3]}-${m[2]}-${m[1]}` : `20${m[4]}-${m[5]}-${m[6]}`; }
    if (!date) throw new Error('Report date not found');
    // summary by system (rows above the activity table)
    const hdr = R.findIndex(row => row && /^wbs\s*\/\s*activity/i.test(txt(row[3]) || ''));
    const sum = [];
    let grp = '';
    for (let r = 14; r < (hdr > 0 ? hdr - 2 : 60); r++) {
      const item = txt(cell(R, r, 5)); if (!item || /^planned$/i.test(item)) continue;
      if (txt(cell(R, r, 0))) grp = txt(cell(R, r, 0));
      sum.push([grp, item, /\/\//.test(item) ? 1 : 0, num(cell(R, r, 6)), num(cell(R, r, 7)), num(cell(R, r, 8)), num(cell(R, r, 10), 2), num(cell(R, r, 11), 2), dstr(cell(R, r, 12)), dstr(cell(R, r, 13)), num(cell(R, r, 14))]);
    }
    // activity table: section → group (has its own progress) → activity
    const acts = [];
    if (hdr > 0) for (let r = hdr + 1; r < R.length; r++) {
      const id = txt(cell(R, r, 3)), nm = txt(cell(R, r, 5));
      if (!id && !nm) continue;
      const pp = num(cell(R, r, 8)), ap = num(cell(R, r, 11));
      const k = nm ? 'a' : (pp === null && ap === null ? 's' : 'g');
      acts.push([k, id, nm, dstr(cell(R, r, 6)), dstr(cell(R, r, 7)), pp, dstr(cell(R, r, 9)), dstr(cell(R, r, 10)), ap, num(cell(R, r, 12), 0), num(cell(R, r, 13), 0), dstr(cell(R, r, 14)), dstr(cell(R, r, 15)), txt(cell(R, r, 16))]);
    }
    // weighted progress by system
    const P = sheet(XL, wb, /^plan\s*&\s*actual/i) || [];
    const sys = []; let overall = null;
    const h = P.findIndex(row => row && /^items$/i.test(txt(row[0]) || ''));
    for (let r = h + 1; h >= 0 && r < P.length; r++) {
      const row = P[r] || [];
      if (/^sum$/i.test(txt(row[3]) || '')) { overall = { plan: num(row[4]), act: num(row[5]) }; break; }
      if (txt(row[0])) sys.push([txt(row[0]), num(row[3]), num(row[1]), num(row[2])]);
    }
    if (!overall && sys.length) overall = { plan: num(sys.reduce((s, x) => s + (x[1] || 0) * (x[2] || 0), 0)), act: num(sys.reduce((s, x) => s + (x[1] || 0) * (x[3] || 0), 0)) };
    // work log: labour teams (left block) and machinery (right block)
    const L = sheet(XL, wb, /^production tracking log$/i) || [];
    const lh = L.findIndex(row => row && /nos of labou?r/i.test(txt(row[3]) || ''));
    const lab = [], mac = [];
    for (let r = lh + 1; lh >= 0 && r < L.length; r++) {
      const row = L[r] || [];
      const d1 = dstr(row[2]);
      if (d1 && (row[3] !== null || txt(row[7]))) lab.push([d1, num(row[3], 0), txt(row[4]), txt(row[5]), txt(row[6]), txt(row[7]), txt(row[8]), num(row[9], 2), txt(row[10]), tstr(row[11]), tstr(row[12])]);
      const d2 = dstr(row[18]);
      if (d2 && (row[19] !== null || txt(row[20]))) mac.push([d2, num(row[19], 0), txt(row[20]), txt(row[21]), txt(row[22]), txt(row[23]), txt(row[24]), num(row[25], 2), txt(row[26]), tstr(row[27]), tstr(row[28])]);
    }
    const day = { date, file: fileName || null, no, rem, overall, sys, sum, acts,
      lab: lab.filter(x => x[0] === date).map(x => x.slice(1)), mac: mac.filter(x => x[0] === date).map(x => x.slice(1)), wsrc: 'log', wnote: null };
    // the day is not in the log: use the daily sheet, but only when it carries this report's date
    if (!day.lab.length || !day.mac.length) {
      const S = sheet(XL, wb, /^production tracking$/i) || [];
      let sd = null; for (let r = 0; r < 8 && !sd; r++) for (let c = 0; c < 8 && !sd; c++) if (/^date/i.test(txt(cell(S, r, c)) || '')) sd = dstr(cell(S, r, c + 1));
      const none = !day.lab.length && !day.mac.length;
      if (sd === date) {
        const got = { lab: [], mac: [] };
        let mode = null;
        S.forEach(row => {
          const a = txt(row && row[2]) || '';
          if (/nos of labou?r/i.test(a)) { mode = 'lab'; return; }
          if (/nos of equipment|machinery/i.test(a)) { mode = /nos of/i.test(a) ? 'mac' : 'wait'; return; }
          if (mode === 'wait' && /nos of/i.test(a)) { mode = 'mac'; return; }
          if (!mode || mode === 'wait' || !row || (!isNum(row[2]) && !txt(row[6]))) return;
          got[mode].push([num(row[2], 0), txt(row[3]), txt(row[4]), txt(row[5]), txt(row[6]), txt(row[7]), num(row[8], 2), txt(row[9]), tstr(row[10]), tstr(row[11])]);
        });
        if (none) { day.lab = got.lab; day.mac = got.mac; day.wsrc = 'sheet'; day.wnote = 'Not in the Production Tracking Log — taken from the daily "Production Tracking" sheet.'; }
        else if (!day.mac.length && got.mac.length) { day.mac = got.mac; day.wnote = 'Equipment is not in the Production Tracking Log for this day — taken from the daily "Production Tracking" sheet.'; }
        else if (!day.lab.length && got.lab.length) { day.lab = got.lab; day.wnote = 'Teams are not in the Production Tracking Log for this day — taken from the daily "Production Tracking" sheet.'; }
      } else if (none) { day.wsrc = null; day.wnote = sd ? `No works entered for this day: the log has no ${date} rows and the daily sheet still shows ${sd}.` : 'No works entered for this day.'; }
    }
    return { day };
  }
  // add / replace one day in the data set
  function merge(D, res) {
    D = D || { v: 1, days: [] };
    delete D.log;
    D.days = D.days.filter(d => d.date !== res.day.date).concat(res.day).sort((a, b) => a.date.localeCompare(b.date));
    // a daily sheet that repeats the previous report's works line for line was copied, not filled in
    const key = d => d.lab.map(x => x.slice(1, 7).join('|')).join('\n');
    D.days.forEach((d, i) => {
      if (d.wsrc !== 'sheet' && d.wsrc !== 'copy') return;
      const p = D.days[i - 1], same = p && d.lab.length && key(d) === key(p);
      d.wsrc = same ? 'copy' : 'sheet';
      d.wnote = same ? `Not in the Production Tracking Log. The daily sheet lists exactly the same works as ${p.date} (copied), so they are shown but not counted in the period totals.` : 'Not in the Production Tracking Log — taken from the daily "Production Tracking" sheet.';
    });
    return D;
  }
  const PARSER = { parseWorkbook, merge };
  if (typeof window === 'undefined') { module.exports = PARSER; return; }

  // ---------------- page ----------------
  const A = window.APP;
  const $ = s => document.querySelector(s);
  const $$ = s => [...document.querySelectorAll(s)];
  const esc = A.esc, fmt = A.fmt;
  const IDB = 'trd_ch035';
  let D = null, SRC = '', SEL = null, VIEW = 'day', LOADED = false;
  const pc = (v, d = 2) => v === null || v === undefined ? '—' : (v * 100).toFixed(d) + '%';
  const pcd = (v, d = 2) => v === null || v === undefined || !isFinite(v) ? '—' : (v > 0 ? '+' : '') + (v * 100).toFixed(d) + '%';
  const fd = s => s ? new Date(s + 'T00:00:00Z').toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: '2-digit', timeZone: 'UTC' }) : '—';
  const fdw = s => s ? new Date(s + 'T00:00:00Z').toLocaleDateString('en-GB', { weekday: 'short', day: '2-digit', month: 'short', timeZone: 'UTC' }) : '—';
  const nf = (v, d = 0) => v === null || v === undefined ? '—' : Number(v).toLocaleString('en-US', { maximumFractionDigits: d });
  const dcls = v => v > 0.00005 ? 'pos' : v < -0.00005 ? 'neg' : 'muted';
  const sysKey = s => s.toLowerCase().replace(/[^a-z]/g, '');

  // IndexedDB (a day's import is ~100 kB; many days do not fit in localStorage)
  const idb = (mode, fn) => new Promise((res, rej) => { const o = indexedDB.open(IDB, 1); o.onupgradeneeded = () => o.result.createObjectStore('kv'); o.onsuccess = () => { const t = o.result.transaction('kv', mode), q = fn(t.objectStore('kv')); t.oncomplete = () => res(q && q.result); t.onerror = () => rej(t.error); }; o.onerror = () => rej(o.error); });
  const kvGet = k => idb('readonly', s => s.get(k)).catch(() => null);
  const kvSet = (k, v) => idb('readwrite', s => s.put(v, k));
  const kvDel = k => idb('readwrite', s => s.delete(k));

  async function load() {
    const local = await kvGet('data');
    if (local) { D = local; SRC = 'local import (not published yet)'; }
    else {
      try { const r = await fetch('data/ch035.json', { cache: 'no-store' }); if (r.ok) { D = await r.json(); SRC = 'published'; } } catch (e) { }
    }
    LOADED = true;
    if (D && D.days.length && (!SEL || !D.days.some(d => d.date === SEL))) SEL = D.days[D.days.length - 1].date;
    render(); renderImport();
  }
  const prevOf = date => { const i = D.days.findIndex(d => d.date === date); return i > 0 ? D.days[i - 1] : null; };

  function render() {
    const host = $('#chBody'); if (!host) return;
    if (!LOADED) { host.innerHTML = '<div class="card empty">Loading…</div>'; return; }
    if (!D || !D.days.length) { host.innerHTML = `<div class="card empty"><h3>No daily reports yet</h3><p class="muted">Import a "Production Tracking Progress Report" workbook from the Import tab.</p></div>`; return; }
    const days = D.days, sel = days.find(d => d.date === SEL) || days[days.length - 1];
    host.innerHTML = `
      <div class="card ch-top">
        <div class="ch-head"><div><h3>Ch 0+000 → 3+500 · Main Carriage — daily progress</h3>
          <div class="muted small">${days.length} daily reports · ${fd(days[0].date)} → ${fd(days[days.length - 1].date)} · source: ${esc(SRC)}</div></div>
          <div class="seg" id="chView"><button data-v="day" class="${VIEW === 'day' ? 'on' : ''}">Day by day</button><button data-v="cum" class="${VIEW === 'cum' ? 'on' : ''}">Cumulative — all days</button></div></div>
        <div class="ch-days">${VIEW === 'day' ? `<button class="btn ghost" id="chPrev" title="Previous day">◀</button>` : ''}${days.map(d => `<button class="ch-day ${VIEW === 'day' && d.date === sel.date ? 'on' : ''}" data-ch-day="${d.date}"><b>${fdw(d.date)}</b><span>${pc(d.overall && d.overall.act)}</span></button>`).join('')}${VIEW === 'day' ? `<button class="btn ghost" id="chNext" title="Next day">▶</button>` : ''}</div>
      </div>
      ${VIEW === 'day' ? dayHtml(sel) : cumHtml()}`;
    $$('#chView button').forEach(b => b.onclick = () => { VIEW = b.dataset.v; render(); });
    $$('[data-ch-day]').forEach(b => b.onclick = () => { SEL = b.dataset.chDay; VIEW = 'day'; render(); });
    const i = days.indexOf(sel);
    if ($('#chPrev')) { $('#chPrev').disabled = i <= 0; $('#chPrev').onclick = () => { SEL = days[i - 1].date; render(); }; }
    if ($('#chNext')) { $('#chNext').disabled = i >= days.length - 1; $('#chNext').onclick = () => { SEL = days[i + 1].date; render(); }; }
    $$('.ch-acts .ch-sec').forEach(r => r.onclick = () => { r.classList.toggle('closed'); let n = r.nextElementSibling; while (n && !n.classList.contains('ch-sec')) { n.classList.toggle('hid', r.classList.contains('closed')); n = n.nextElementSibling; } });
    if ($('#chActQ')) $('#chActQ').oninput = e => { const q = e.target.value.trim().toLowerCase(); $$('.ch-acts tbody tr').forEach(tr => { tr.style.display = !q || tr.classList.contains('ch-sec') || tr.textContent.toLowerCase().includes(q) ? '' : 'none'; }); };
    if ($('#chXlsx')) $('#chXlsx').onclick = exportXlsx;
    drawCharts(sel);
  }

  // ---------------- one day ----------------
  function dayHtml(d) {
    const p = prevOf(d.date), o = d.overall || {}, po = p && p.overall;
    const inc = po ? o.act - po.act : null;
    const labN = d.lab.reduce((s, x) => s + (x[0] || 0), 0), macN = d.mac.reduce((s, x) => s + (x[0] || 0), 0);
    const spi = o.plan ? o.act / o.plan : null;
    const prevSys = {}; (p ? p.sys : []).forEach(s => { prevSys[sysKey(s[0])] = s; });
    const prevAct = {}; (p ? p.acts : []).forEach(a => { if (a[1]) prevAct[a[1] + '|' + a[2]] = a[8]; });
    const sysRows = d.sys.map(s => { const q = prevSys[sysKey(s[0])], dv = q ? (s[3] - q[3]) : null; return `<tr><td><b>${esc(s[0])}</b></td><td class="n">${pc(s[1], 0)}</td><td class="n">${pc(s[2], 1)}</td><td class="n">${pc(s[3], 1)}</td><td>${bar(s[3], s[2])}</td><td class="n">${pc(s[1] * s[3], 2)}</td><td class="n ${dcls(dv)}">${q ? pcd(dv, 2) : '—'}</td></tr>`; }).join('');
    const sumRows = d.sum.map(s => `<tr class="${s[2] ? 'ch-grp' : ''}"><td>${s[2] ? `<b>${esc(s[1].replace(/\s*\/\/.*$/, ''))}</b>` : '&nbsp;&nbsp;' + esc(s[1])}</td><td class="n">${pc(s[4], 0)}</td><td class="n">${pc(s[5], 1)}</td><td>${bar(s[5], s[4])}</td><td class="n">${pc(s[3], 1)}</td><td class="n">${nf(s[6])}</td><td class="n">${nf(s[7])}</td><td>${fd(s[8])}</td><td class="${s[9] && s[8] && s[9] > s[8] ? 'neg' : ''}">${fd(s[9])}</td><td class="n">${s[10] === null ? '' : s[10].toFixed(2)}</td></tr>`).join('');
    let sec = 0;
    const actRows = d.acts.map(a => {
      if (a[0] === 's') { sec++; return `<tr class="ch-sec click"><td colspan="13"><span class="tg">▾</span> ${esc(a[1])}</td></tr>`; }
      const dv = a[1] && prevAct[a[1] + '|' + a[2]] !== undefined && a[8] !== null ? a[8] - prevAct[a[1] + '|' + a[2]] : null;
      if (a[0] === 'g') return `<tr class="ch-g"><td colspan="2"><b>${esc(a[1])}</b></td><td></td><td></td><td class="n">${pc(a[5], 0)}</td><td></td><td></td><td class="n"><b>${pc(a[8], 1)}</b></td><td>${bar(a[8], a[5])}</td><td class="n ${dcls(dv)}">${dv ? pcd(dv, 1) : ''}</td><td></td><td></td><td></td></tr>`;
      const late = a[10] !== null && a[10] < 0;
      return `<tr><td class="mono">${esc(a[1])}</td><td>${esc(a[2])}</td><td>${fd(a[3])}</td><td>${fd(a[4])}</td><td class="n">${pc(a[5], 0)}</td><td>${fd(a[6])}</td><td>${fd(a[7])}</td><td class="n">${pc(a[8], 1)}</td><td>${bar(a[8], a[5])}</td><td class="n ${dcls(dv)}">${dv ? pcd(dv, 1) : ''}</td><td class="n ${a[9] < 0 ? 'neg' : ''}">${a[9] ?? ''}</td><td class="n ${late ? 'neg' : ''}">${a[10] ?? ''}</td><td>${fd(a[12])}${a[13] ? ` <span class="muted small" title="${esc(a[13])}">ⓘ</span>` : ''}</td></tr>`;
    }).join('');
    const work = (rows, isMac) => (d.wnote ? `<p class="ch-note ${d.wsrc === 'sheet' ? '' : 'warn'}">${esc(d.wnote)}</p>` : '') + (rows.length ? `<div class="table-wrap"><table class="tbl small"><thead><tr><th class="n">Nos</th><th>${isMac ? 'Equipment' : 'Team'}</th><th>Group</th><th>Activity</th><th>Work description</th><th>Chainage</th><th class="n">Qty</th><th>Unit</th><th>Time</th></tr></thead><tbody>${rows.map(x => `<tr><td class="n">${nf(x[0])}</td><td>${esc(x[1] || '')}</td><td><span class="chip">${esc(x[2] || '')}</span></td><td>${esc(x[3] || '')}</td><td class="desc">${esc(x[4] || '')}</td><td>${esc(x[5] || '')}</td><td class="n">${nf(x[6], 2)}</td><td>${esc(x[7] || '')}</td><td class="muted">${x[8] ? esc(x[8]) + '–' + esc(x[9] || '') : ''}</td></tr>`).join('')}</tbody></table></div>` : '');
    return `
      <div class="kpis ch-kpis">
        <div class="kpi"><div class="lbl">Cumulative actual</div><div class="val">${pc(o.act)}</div><div class="muted small">weighted, all systems</div></div>
        <div class="kpi"><div class="lbl">Planned</div><div class="val">${pc(o.plan)}</div><div class="muted small">variance <b class="neg">${pcd(o.act - o.plan)}</b></div></div>
        <div class="kpi"><div class="lbl">Progress this report</div><div class="val ${dcls(inc)}">${inc === null ? '—' : pcd(inc, 2)}</div><div class="muted small">${p ? 'since ' + fdw(p.date) : 'first report'}</div></div>
        <div class="kpi"><div class="lbl">SPI</div><div class="val">${spi === null ? '—' : spi.toFixed(2)}</div><div class="muted small">actual ÷ planned</div></div>
        <div class="kpi"><div class="lbl">Manpower · equipment</div><div class="val">${nf(labN)} · ${nf(macN)}</div><div class="muted small">${d.lab.length} teams · ${d.mac.length} equipment lines</div></div>
        <div class="kpi"><div class="lbl">Days to contract completion</div><div class="val">${d.rem ?? '—'}</div><div class="muted small">as of ${fdw(d.date)}</div></div>
      </div>
      <div class="grid g-1-1">
        <div class="card"><div class="card-h"><h3>Cumulative progress up to ${fd(d.date)}</h3></div><div class="chart-box"><canvas id="chCum"></canvas></div></div>
        <div class="card"><div class="card-h"><h3>Progress by system · ${fd(d.date)}</h3></div>
          <div class="table-wrap"><table class="tbl"><thead><tr><th>System</th><th class="n">Weight</th><th class="n">Planned</th><th class="n">Actual</th><th style="width:110px"></th><th class="n" title="weight × actual">Earned</th><th class="n">Δ day</th></tr></thead>
          <tbody>${sysRows}<tr class="tot"><td><b>Total</b></td><td class="n">100%</td><td class="n">${pc(o.plan, 1)}</td><td class="n"><b>${pc(o.act)}</b></td><td>${bar(o.act, o.plan)}</td><td class="n"><b>${pc(o.act)}</b></td><td class="n ${dcls(inc)}">${inc === null ? '—' : pcd(inc, 2)}</td></tr></tbody></table></div></div>
      </div>
      <div class="card"><div class="card-h"><h3>Status by work item · ${fd(d.date)}</h3><span class="muted small">Target / current performance = quantity per day needed / achieved</span></div>
        <div class="table-wrap"><table class="tbl"><thead><tr><th>Item</th><th class="n">Planned</th><th class="n">Actual</th><th style="width:110px"></th><th class="n">Remaining</th><th class="n">Target / day</th><th class="n">Current / day</th><th>Planned finish</th><th>Estimate finish</th><th class="n">SPI</th></tr></thead><tbody>${sumRows}</tbody></table></div></div>
      <div class="card"><div class="card-h"><h3>Works done on ${fdw(d.date)} — teams (${d.lab.length})</h3><span class="muted small">${nf(labN)} labour</span></div>${work(d.lab)}</div>
      <div class="card"><div class="card-h"><h3>Equipment on ${fdw(d.date)} (${d.mac.length})</h3><span class="muted small">${nf(macN)} units</span></div>${work(d.mac, true)}</div>
      <div class="card ch-acts"><div class="card-h"><h3>Activities · ${fd(d.date)}</h3><input type="search" id="chActQ" placeholder="Search ID or activity…"></div>
        <div class="table-wrap"><table class="tbl small"><thead><tr><th>WBS / Activity ID</th><th>Activity</th><th>Planned start</th><th>Planned finish</th><th class="n">Planned</th><th>Actual start</th><th>Actual finish</th><th class="n">Actual</th><th style="width:90px"></th><th class="n" title="Actual % change since the previous report">Δ day</th><th class="n" title="Start variance (days)">S.Var</th><th class="n" title="Finish variance (days)">F.Var</th><th>Estimate finish</th></tr></thead><tbody>${actRows}</tbody></table></div></div>`;
  }
  const bar = (a, p) => a === null || a === undefined ? '' : `<div class="pbar"><div class="t"><i style="width:${Math.min(100, a * 100)}%"></i>${p !== null && p !== undefined ? `<span class="pl" style="left:${Math.min(100, p * 100)}%"></span>` : ''}</div></div>`;

  // ---------------- all days (cumulative) ----------------
  function cumHtml() {
    const days = D.days, names = [];
    days.forEach(d => d.sys.forEach(s => { if (!names.some(n => sysKey(n) === sysKey(s[0]))) names.push(s[0]); }));
    const val = (d, n) => { const s = d.sys.find(x => sysKey(x[0]) === sysKey(n)); return s ? s[3] : null; };
    const rows = days.map((d, i) => {
      const p = i ? days[i - 1] : null, inc = p ? d.overall.act - p.overall.act : null;
      const labN = d.lab.reduce((s, x) => s + (x[0] || 0), 0), macN = d.mac.reduce((s, x) => s + (x[0] || 0), 0);
      return `<tr class="click" data-ch-day="${d.date}"><td><b>${fdw(d.date)}</b></td>${names.map(n => { const v = val(d, n), q = p ? val(p, n) : null; return `<td class="n">${pc(v, 1)}${q !== null && v !== null && Math.abs(v - q) > 0.00005 ? ` <span class="${dcls(v - q)} small">${pcd(v - q, 1)}</span>` : ''}</td>`; }).join('')}<td class="n">${pc(d.overall.plan, 0)}</td><td class="n"><b>${pc(d.overall.act)}</b></td><td class="n ${dcls(inc)}">${inc === null ? '—' : pcd(inc, 2)}</td>${d.wsrc === null ? '<td class="n muted" colspan="2" title="No works entered for this day">not entered</td>' : `<td class="n">${nf(labN)}${d.wsrc === 'copy' ? ' <span class="muted small" title="Daily sheet copied from the previous report">(copy)</span>' : ''}</td><td class="n">${nf(macN)}</td>`}</tr>`;
    }).join('');
    const first = days[0], last = days[days.length - 1], gain = last.overall.act - first.overall.act;
    const span = Math.max(1, Math.round((Date.parse(last.date) - Date.parse(first.date)) / DAY));
    const need = (last.overall.plan - last.overall.act), rate = gain / span;
    // works logged in the period: quantity by activity and unit
    const agg = {};
    days.filter(d => d.wsrc !== 'copy').forEach(d => d.lab.forEach(x => { const nm = (x[3] || x[1] || '—').replace(/\s+/g, ' ').trim(), k = nm.toLowerCase() + '|' + (x[7] || '').toUpperCase(); const g = agg[k] || (agg[k] = { act: nm, unit: x[7] || '', q: 0, days: new Set(), men: 0 }); g.q += x[6] || 0; g.days.add(d.date); g.men += x[0] || 0; }));
    const aggRows = Object.values(agg).sort((a, b) => b.days.size - a.days.size || b.q - a.q).map(g => `<tr><td>${esc(g.act)}</td><td class="n">${nf(g.q, 1)}</td><td>${esc(g.unit)}</td><td class="n">${g.days.size}</td><td class="n">${nf(g.men)}</td></tr>`).join('');
    return `
      <div class="kpis ch-kpis">
        <div class="kpi"><div class="lbl">Cumulative actual · ${fd(last.date)}</div><div class="val">${pc(last.overall.act)}</div><div class="muted small">planned ${pc(last.overall.plan, 0)}</div></div>
        <div class="kpi"><div class="lbl">Gained in the period</div><div class="val pos">${pcd(gain)}</div><div class="muted small">${fd(first.date)} (${pc(first.overall.act)}) → ${fd(last.date)}</div></div>
        <div class="kpi"><div class="lbl">Average per calendar day</div><div class="val">${pcd(rate, 3)}</div><div class="muted small">${days.length} reports over ${span} days</div></div>
        <div class="kpi"><div class="lbl">At this rate, 100% in</div><div class="val">${rate > 0 ? nf(need / rate) + ' d' : '—'}</div><div class="muted small">${rate > 0 ? '≈ ' + fd(new Date(Date.parse(last.date) + Math.ceil(need / rate) * DAY).toISOString().slice(0, 10)) : ''}</div></div>
      </div>
      <div class="card"><div class="card-h"><h3>Cumulative progress — all days</h3><button class="btn ghost" id="chXlsx">⬇ Excel (all days)</button></div><div class="chart-box tall"><canvas id="chCum"></canvas></div></div>
      <div class="grid g-1-1">
        <div class="card"><div class="card-h"><h3>Progress gained per report</h3></div><div class="chart-box"><canvas id="chInc"></canvas></div></div>
        <div class="card"><div class="card-h"><h3>Manpower &amp; equipment per day</h3></div><div class="chart-box"><canvas id="chRes"></canvas></div></div>
      </div>
      <div class="card"><div class="card-h"><h3>Cumulative actual by system, day by day</h3><span class="muted small">Click a day to open it</span></div>
        <div class="table-wrap"><table class="tbl"><thead><tr><th>Day</th>${names.map(n => `<th class="n">${esc(n)}</th>`).join('')}<th class="n">Planned</th><th class="n">Overall actual</th><th class="n">Δ</th><th class="n">Labour</th><th class="n">Equipment</th></tr></thead><tbody>${rows}</tbody></table></div></div>
      <div class="card"><div class="card-h"><h3>Works logged ${fd(first.date)} → ${fd(last.date)}</h3><span class="muted small">Sum of the daily log quantities by activity</span></div>
        <div class="table-wrap"><table class="tbl"><thead><tr><th>Activity</th><th class="n">Quantity</th><th>Unit</th><th class="n">Days worked</th><th class="n">Labour (man-days)</th></tr></thead><tbody>${aggRows || '<tr><td colspan="5" class="muted">No log</td></tr>'}</tbody></table></div></div>`;
  }

  // ---------------- charts ----------------
  const css = v => getComputedStyle(document.documentElement).getPropertyValue(v).trim();
  const CH = {};
  function chart(id, cfg) { if (CH[id]) CH[id].destroy(); const el = document.getElementById(id); if (el) CH[id] = new Chart(el, cfg); }
  function drawCharts(sel) {
    const days = VIEW === 'day' ? D.days.filter(d => d.date <= sel.date) : D.days;
    const labels = days.map(d => fd(d.date));
    const names = []; days.forEach(d => d.sys.forEach(s => { if (!names.some(n => sysKey(n) === sysKey(s[0]))) names.push(s[0]); }));
    const pal = [css('--s3'), css('--s4') || '#c98500', '#8a63d2', '#1f9bb5', css('--s2')];
    const pct = v => v + '%';
    chart('chCum', {
      type: 'line',
      data: { labels, datasets: [{ label: 'Overall actual (left axis)', data: days.map(d => +(d.overall.act * 100).toFixed(3)), borderColor: css('--s1'), backgroundColor: css('--s1'), borderWidth: 3, tension: .25, pointRadius: 3, yAxisID: 'y' }]
        .concat(names.map((n, i) => ({ label: n, data: days.map(d => { const s = d.sys.find(x => sysKey(x[0]) === sysKey(n)); return s ? +(s[3] * 100).toFixed(2) : null; }), borderColor: pal[i % pal.length], backgroundColor: pal[i % pal.length], borderWidth: 1.5, borderDash: [4, 3], pointRadius: 0, tension: .25, yAxisID: 'y1' }))) },
      options: A.baseOpts({ scales: { y: { beginAtZero: false, ticks: { callback: pct }, title: { display: true, text: 'Overall actual', color: css('--text-2') } }, y1: { position: 'right', min: 0, max: 100, grid: { display: false }, ticks: { callback: pct, color: css('--text-2') }, border: { display: false }, title: { display: true, text: 'Systems', color: css('--text-2') } } }, plugins: { tooltip: { callbacks: { label: c => `${c.dataset.label}: ${c.parsed.y.toFixed(2)}%` } } } })
    });
    if (VIEW !== 'cum') return;
    chart('chInc', { type: 'bar', data: { labels, datasets: [{ label: 'Progress gained (%)', data: days.map((d, i) => i ? +((d.overall.act - days[i - 1].overall.act) * 100).toFixed(3) : null), backgroundColor: css('--s1') }] },
      options: A.baseOpts({ scales: { y: { ticks: { callback: v => v + '%' } } } }) });
    chart('chRes', { type: 'bar', data: { labels, datasets: [{ label: 'Labour', data: days.map(d => d.wsrc === null ? null : d.lab.reduce((s, x) => s + (x[0] || 0), 0)), backgroundColor: css('--s3') }, { label: 'Equipment', data: days.map(d => d.wsrc === null ? null : d.mac.reduce((s, x) => s + (x[0] || 0), 0)), backgroundColor: css('--s2') }] }, options: A.baseOpts({}) });
  }

  function exportXlsx() {
    const wb = XLSX.utils.book_new();
    const names = []; D.days.forEach(d => d.sys.forEach(s => { if (!names.includes(s[0])) names.push(s[0]); }));
    const cum = [['Date', ...names, 'Planned', 'Overall actual', 'Gained', 'Labour', 'Equipment']].concat(D.days.map((d, i) => [d.date, ...names.map(n => { const s = d.sys.find(x => x[0] === n); return s ? s[3] : null; }), d.overall.plan, d.overall.act, i ? d.overall.act - D.days[i - 1].overall.act : null, d.lab.reduce((s, x) => s + (x[0] || 0), 0), d.mac.reduce((s, x) => s + (x[0] || 0), 0)]));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(cum), 'Cumulative');
    const acts = [['Date', 'Kind', 'WBS / Activity ID', 'Activity', 'Planned start', 'Planned finish', 'Planned %', 'Actual start', 'Actual finish', 'Actual %', 'S.Var', 'F.Var', 'Estimate start', 'Estimate finish', 'Note']];
    D.days.forEach(d => d.acts.forEach(a => acts.push([d.date, { s: 'Section', g: 'Group', a: 'Activity' }[a[0]], ...a.slice(1)])));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(acts), 'Activities by day');
    const work = [['Date', 'Kind', 'Nos', 'Team / equipment', 'Group', 'Activity', 'Work description', 'Chainage', 'Qty', 'Unit', 'Start', 'Finish']];
    D.days.forEach(d => { d.lab.forEach(x => work.push([d.date, 'Labour', ...x])); d.mac.forEach(x => work.push([d.date, 'Equipment', ...x])); });
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(work), 'Works by day');
    XLSX.writeFile(wb, `Ch-0-3.5-progress-${D.days[D.days.length - 1].date}.xlsx`);
  }

  // ---------------- import (owner) ----------------
  function renderImport() {
    const host = $('#chImport'); if (!host) return;
    host.innerHTML = `<label class="drop" id="chDrop"><input type="file" id="chFile" accept=".xlsx,.xlsm" multiple><span class="drop-ic">🛣</span><span><b>Drop the daily "Production Tracking Progress Report" (.xlsx) here</b> — one or several days</span><span class="muted small">Sheets used: Report · Plan &amp; Actual % · Production Tracking Log. A day already loaded is replaced.</span></label>
      <div id="chStatus" class="muted small xer-status">${D ? `${D.days.length} days loaded (${esc(SRC)})${D.days.length ? ' · last ' + fd(D.days[D.days.length - 1].date) : ''}` : ''}</div>
      <div class="row-btns"><button class="btn danger" id="chClear">↺ Clear local imports</button></div>`;
    $('#chFile').onchange = e => importFiles([...e.target.files]);
    const dr = $('#chDrop');
    dr.ondragover = e => { e.preventDefault(); dr.classList.add('over'); }; dr.ondragleave = () => dr.classList.remove('over');
    dr.ondrop = e => { e.preventDefault(); dr.classList.remove('over'); importFiles([...e.dataTransfer.files]); };
    $('#chClear').onclick = async () => { await kvDel('data'); if (window.PUBLISHER) PUBLISHER.changed(); D = null; await load(); $('#chStatus').textContent = 'Local imports cleared — showing the published days.'; };
  }
  async function importFiles(files) {
    const st = $('#chStatus'), msgs = [];
    let base = D ? JSON.parse(JSON.stringify(D)) : null;
    for (const f of files) {
      try {
        const wb = XLSX.read(new Uint8Array(await f.arrayBuffer()), { type: 'array' });
        const res = parseWorkbook(XLSX, wb, f.name);
        base = merge(base, res);
        msgs.push(`✓ ${f.name} → ${fd(res.day.date)}: actual ${pc(res.day.overall && res.day.overall.act)}, ${res.day.acts.length} rows, ${res.day.lab.length} teams, ${res.day.mac.length} equipment`);
      } catch (e) { msgs.push(`✗ ${f.name}: ${e.message}`); }
      st.innerHTML = msgs.map(esc).join('<br>');
    }
    if (base) { base.updated = new Date().toISOString().slice(0, 10); D = base; SRC = 'local import (not published yet)'; await kvSet('data', D); SEL = D.days[D.days.length - 1].date; render(); if (window.PUBLISHER) PUBLISHER.changed(); }
    st.innerHTML = msgs.map(esc).join('<br>') + '<br>' + (window.PUBLISHER ? 'Publish with the bar at the top to update the public link.' : '');
  }

  // for the publish bar
  async function localData() { const v = await kvGet('data'); return v ? JSON.stringify(v) : null; }

  window.CH035 = { load, render, localData, parseWorkbook, merge, get data() { return D; } };
  const prev = A.onTab;
  A.onTab = n => { if (prev) prev(n); if (n === 'ch035') render(); };
  load();
})();
